"""Tests for the VBA button command queue mechanism.

Tests cover:
    1. excel_bridge.write_command: writes valid JSON to __mmg_cmds/.
    2. ExcelTerminal._execute_vba_command: dispatches each command type to the
       correct do_*() method (using a mock terminal, no real Excel needed).
    3. ExcelTerminal._poll_cmd_queue: reads files from the queue directory,
       executes commands, and deletes the files.
    4. UIManager._generate_vba_code: VBA source contains required macro names.

All tests run without launching Excel (no xlwings/COM dependency).
"""

from __future__ import annotations

import json
import pathlib
import tempfile
import time
import unittest
from unittest.mock import MagicMock, patch, call

import sys
import os

# Ensure the project root is on the path so relative imports work
_PROJECT_ROOT = pathlib.Path(__file__).resolve().parent.parent
if str(_PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(_PROJECT_ROOT))

from scripts.excel_bridge import write_command
from excel_ui.ui_manager import _generate_vba_code, CMD_SUBDIR, VBA_MODULE_NAME

# Absolute path used in tests — points to a recognisable subdirectory name.
_TEST_CMD_DIR = r"C:\mmg_test\__mmg_cmds_test"


# ---------------------------------------------------------------------------
# Helper: build a minimal ExcelTerminal-like object for testing _execute_vba_command
# without launching Excel.
# ---------------------------------------------------------------------------

def _make_terminal(cmd_queue_dir: pathlib.Path):
    """Return a patched ExcelTerminal with mocked do_*() and _notice() methods."""
    # Import here to avoid triggering xlwings at module level
    from excel_ui.terminal import ExcelTerminal

    terminal = ExcelTerminal.__new__(ExcelTerminal)
    # Minimal state initialisation (skip __init__ to avoid xlwings)
    terminal.app = None
    terminal.wb = None
    terminal.connector = None
    terminal.api = MagicMock()
    terminal.bot_runner = MagicMock()
    terminal.ui_manager = MagicMock()
    terminal.game_state = "WAITING"
    terminal.remaining_seconds = 0.0
    terminal.order_books = {}
    terminal.my_orders = []
    terminal.portfolio = {}
    terminal.recent_trades = []
    terminal.game_events = []
    terminal.cmd_queue_dir = cmd_queue_dir
    terminal._stop_event = MagicMock()

    # Patch do_* methods so we can assert they are called
    terminal.do_connect = MagicMock()
    terminal.do_submit_order = MagicMock()
    terminal.do_cancel_order = MagicMock()
    terminal.do_cancel_all = MagicMock()
    terminal.do_start_bot = MagicMock()
    terminal.do_stop_bot = MagicMock()
    terminal._notice = MagicMock()

    return terminal


# ---------------------------------------------------------------------------
# 1. excel_bridge.write_command
# ---------------------------------------------------------------------------

class TestExcelBridgeWriteCommand(unittest.TestCase):
    def setUp(self):
        self.tmpdir = tempfile.TemporaryDirectory()
        self.cmd_dir = pathlib.Path(self.tmpdir.name) / "__mmg_cmds"

    def tearDown(self):
        self.tmpdir.cleanup()

    def _write(self, cmd, params):
        """Call write_command with a patched _CMD_DIR."""
        import scripts.excel_bridge as bridge
        orig = bridge._CMD_DIR
        bridge._CMD_DIR = self.cmd_dir
        try:
            return write_command(cmd, params)
        finally:
            bridge._CMD_DIR = orig

    def test_creates_directory(self):
        self._write("stop_bot", {})
        self.assertTrue(self.cmd_dir.exists())

    def test_file_is_valid_json(self):
        path = self._write("connect", {"host": "localhost", "port": 8765, "username": "Alice"})
        data = json.loads(path.read_text(encoding="utf-8"))
        self.assertEqual(data["cmd"], "connect")
        self.assertEqual(data["params"]["username"], "Alice")

    def test_filename_starts_with_cmd(self):
        path = self._write("stop_bot", {})
        self.assertTrue(path.name.startswith("cmd_"))
        self.assertTrue(path.name.endswith(".json"))

    def test_multiple_writes_produce_unique_files(self):
        paths = [self._write("cancel_all", {}) for _ in range(5)]
        names = [p.name for p in paths]
        # All distinct (timestamps / serial counters differ)
        self.assertEqual(len(set(names)), len(names))


# ---------------------------------------------------------------------------
# 2. _execute_vba_command dispatching
# ---------------------------------------------------------------------------

class TestExecuteVbaCommand(unittest.TestCase):
    def setUp(self):
        self.tmpdir = tempfile.TemporaryDirectory()
        self.cmd_dir = pathlib.Path(self.tmpdir.name)
        self.terminal = _make_terminal(self.cmd_dir)

    def tearDown(self):
        self.tmpdir.cleanup()

    def _exec(self, cmd, params):
        self.terminal._execute_vba_command({"cmd": cmd, "params": params})

    def test_connect_dispatches(self):
        self._exec("connect", {"host": "localhost", "port": 8765, "username": "Bob"})
        self.terminal.do_connect.assert_called_once_with("localhost", 8765, "Bob")

    def test_connect_missing_username_shows_error(self):
        self._exec("connect", {"host": "localhost", "port": 8765, "username": ""})
        self.terminal.do_connect.assert_not_called()
        self.terminal._notice.assert_called_once()
        args = self.terminal._notice.call_args
        self.assertTrue(args.kwargs.get("error") or (len(args.args) > 1 and args.args[1]))

    def test_submit_order_limit(self):
        self._exec("submit_order", {
            "symbol": "STOCK_A", "side": "BUY", "order_type": "LIMIT",
            "price": 100, "quantity": 5,
        })
        self.terminal.do_submit_order.assert_called_once_with(
            "STOCK_A", "BUY", "LIMIT", 100, 5
        )

    def test_submit_order_market_null_price(self):
        self._exec("submit_order", {
            "symbol": "STOCK_A", "side": "SELL", "order_type": "MARKET",
            "price": None, "quantity": 3,
        })
        self.terminal.do_submit_order.assert_called_once_with(
            "STOCK_A", "SELL", "MARKET", None, 3
        )

    def test_submit_order_limit_missing_price_shows_error(self):
        self._exec("submit_order", {
            "symbol": "STOCK_A", "side": "BUY", "order_type": "LIMIT",
            "price": None, "quantity": 5,
        })
        self.terminal.do_submit_order.assert_not_called()
        self.terminal._notice.assert_called_once()

    def test_submit_order_zero_qty_shows_error(self):
        self._exec("submit_order", {
            "symbol": "STOCK_A", "side": "BUY", "order_type": "LIMIT",
            "price": 100, "quantity": 0,
        })
        self.terminal.do_submit_order.assert_not_called()

    def test_cancel_order(self):
        self._exec("cancel_order", {"order_id": 42})
        self.terminal.do_cancel_order.assert_called_once_with(42)

    def test_cancel_order_zero_id_ignored(self):
        self._exec("cancel_order", {"order_id": 0})
        self.terminal.do_cancel_order.assert_not_called()

    def test_cancel_all(self):
        self._exec("cancel_all", {})
        self.terminal.do_cancel_all.assert_called_once()

    def test_start_bot(self):
        self._exec("start_bot", {"script_path": "scripts\\\\demo_bot.py"})
        self.terminal.do_start_bot.assert_called_once_with("scripts\\demo_bot.py")

    def test_start_bot_empty_path_shows_error(self):
        self._exec("start_bot", {"script_path": ""})
        self.terminal.do_start_bot.assert_not_called()

    def test_stop_bot(self):
        self._exec("stop_bot", {})
        self.terminal.do_stop_bot.assert_called_once()

    def test_unknown_command_does_not_raise(self):
        # Should log a warning but not raise
        self._exec("fly_to_moon", {})
        self.terminal.do_connect.assert_not_called()

    def test_params_as_json_string(self):
        """VBA may write params as a nested JSON string; must be parsed."""
        data = {
            "cmd": "cancel_all",
            "params": "{}",
        }
        self.terminal._execute_vba_command(data)
        self.terminal.do_cancel_all.assert_called_once()


# ---------------------------------------------------------------------------
# 3. _poll_cmd_queue: reads files, executes, deletes
# ---------------------------------------------------------------------------

class TestPollCmdQueue(unittest.TestCase):
    def setUp(self):
        self.tmpdir = tempfile.TemporaryDirectory()
        self.cmd_dir = pathlib.Path(self.tmpdir.name) / "__mmg_cmds"
        self.cmd_dir.mkdir()
        self.terminal = _make_terminal(self.cmd_dir)

    def tearDown(self):
        self.tmpdir.cleanup()

    def _drop_file(self, name: str, data: dict) -> pathlib.Path:
        path = self.cmd_dir / name
        path.write_text(json.dumps(data), encoding="utf-8")
        return path

    def test_reads_and_deletes_file(self):
        path = self._drop_file("cmd_001.json", {"cmd": "cancel_all", "params": {}})
        self.terminal._poll_cmd_queue()
        self.assertFalse(path.exists(), "Command file should be deleted after processing.")
        self.terminal.do_cancel_all.assert_called_once()

    def test_processes_multiple_files_in_order(self):
        self._drop_file("cmd_001.json", {"cmd": "cancel_all", "params": {}})
        self._drop_file("cmd_002.json", {"cmd": "stop_bot", "params": {}})
        self.terminal._poll_cmd_queue()
        self.terminal.do_cancel_all.assert_called_once()
        self.terminal.do_stop_bot.assert_called_once()
        self.assertEqual(list(self.cmd_dir.glob("cmd_*.json")), [])

    def test_malformed_json_does_not_crash(self):
        bad = self.cmd_dir / "cmd_bad.json"
        bad.write_text("not json", encoding="utf-8")
        self.terminal._poll_cmd_queue()   # must not raise
        # File should be cleaned up
        self.assertFalse(bad.exists())

    def test_nonexistent_queue_dir_is_ignored(self):
        self.terminal.cmd_queue_dir = pathlib.Path("/nonexistent/__mmg_cmds")
        self.terminal._poll_cmd_queue()   # must not raise

    def test_none_queue_dir_is_ignored(self):
        self.terminal.cmd_queue_dir = None
        self.terminal._poll_cmd_queue()   # must not raise


# ---------------------------------------------------------------------------
# 4. VBA source code sanity checks
# ---------------------------------------------------------------------------

class TestGenerateVbaCode(unittest.TestCase):
    def setUp(self):
        # Use a custom absolute path so we can assert it appears in the VBA.
        self.vba = _generate_vba_code(_TEST_CMD_DIR)

    def test_contains_all_macro_names(self):
        required = [
            "MMG_Connect", "MMG_SubmitOrder", "MMG_CancelAll",
            "MMG_CancelOrder", "MMG_StartBot", "MMG_StopBot", "MMG_WriteCommand",
        ]
        for name in required:
            self.assertIn(name, self.vba, f"VBA macro '{name}' not found in generated code.")

    def test_cmd_dir_embedded_in_vba(self):
        # The absolute path must appear as a VBA Private Const.
        self.assertIn("CMD_DIR", self.vba)
        self.assertIn(_TEST_CMD_DIR, self.vba)

    def test_no_thisworkbook_path(self):
        # VBA must NOT rely on ThisWorkbook.Path (it may be empty when the
        # workbook has not been saved yet).
        self.assertNotIn("ThisWorkbook.Path", self.vba)

    def test_option_explicit(self):
        self.assertIn("Option Explicit", self.vba)

    def test_open_for_output_present(self):
        self.assertIn("Open cmdFile For Output As", self.vba)

    def test_error_handler_present(self):
        # Top-level error handler must be present in MMG_WriteCommand.
        self.assertIn("On Error GoTo HandleError", self.vba)

    def test_application_caller_in_cancel_order(self):
        self.assertIn("Application.Caller", self.vba)

    def test_default_cmd_dir_uses_project_root(self):
        # When no argument is given, the path should contain the default CMD_SUBDIR.
        default_vba = _generate_vba_code()
        self.assertIn(CMD_SUBDIR, default_vba)
        self.assertIn("CMD_DIR", default_vba)

    def test_custom_cmd_dir(self):
        custom = _generate_vba_code(r"C:\custom\my_cmds")
        self.assertIn("my_cmds", custom)
        # Default CMD_SUBDIR must NOT appear when a fully custom path is used
        # (unless the custom path happens to contain the substring; it doesn't here).
        self.assertNotIn(CMD_SUBDIR, custom)


if __name__ == "__main__":
    unittest.main()
