"""AdminPanel: Game Master interface (Excel-based or CLI fallback).

Provides:
    - Game control buttons: Start, Pause, Resume, Stop
    - User monitoring table: all users' cash, positions, PnL
    - Global trade log viewer
    - Event injection: text input + broadcast button
    - Game timer display

Uses AdminClient for server communication.
"""

from __future__ import annotations

import logging
import time
from typing import Any

from admin.admin_client import AdminClient
from common.config import UI_POLL_INTERVAL_MS

logger = logging.getLogger("mmg.admin")

COLOR_INPUT = (242, 242, 242)
COLOR_DISPLAY = (226, 239, 218)
COLOR_NOTE = (255, 242, 204)
COLOR_HEADER = (217, 225, 242)


class AdminPanel:
    """Game Master control panel."""

    def __init__(self) -> None:
        self.client: AdminClient | None = None
        self.app: Any = None          # xlwings.App (if Excel mode)
        self.wb: Any = None           # xlwings.Book (if Excel mode)
        self.sheet: Any = None        # xlwings.Sheet — cached to avoid stale COM proxies
        self.mode: str = "excel"      # "excel" or "cli"

    # ------------------------------------------------------------------
    # Lifecycle
    # ------------------------------------------------------------------

    def launch_excel(self, host: str, port: int, admin_username: str) -> None:
        """Launch the admin panel as an Excel workbook.

        Logic:
            1. Create AdminClient, connect to server with admin_username.
            2. Open Excel workbook (new or from template).
            3. Setup admin layout:
                - Game control panel (Start/Pause/Resume/Stop buttons)
                - User status table
                - Trade log table
                - Event injection panel
                - Timer display
            4. Register callbacks for GAME_EVENT, PORTFOLIO_UPDATE, etc.
            5. Start periodic polling.
        """
        try:
            import xlwings as xw  # type: ignore
        except Exception:
            logger.warning("xlwings unavailable, falling back to CLI mode")
            self.launch_cli(host, port, admin_username)
            return

        self.client = AdminClient()
        self.client.connect(host, port, admin_username)
        self.mode = "excel"
        self.app = xw.App(visible=True)
        self.wb = self.app.books.add()
        sheet = self.wb.sheets[0]
        sheet.name = "Admin"
        self._setup_layout(sheet, host, port, admin_username)
        self._refresh_input_emphasis(sheet)
        self.sheet = sheet  # cache the sheet reference to avoid stale COM proxies

        while True:
            if self.client is None or not self.client.is_connected:
                break
            try:
                self._refresh_input_emphasis(self.sheet)
                self._process_excel_commands(self.sheet)
                status = self.client.get_full_status()
                self._update_user_table(status)
                self._update_trade_log(status.get("recent_events", []))
                self._update_game_info(
                    status.get("game_state", "UNKNOWN"),
                    float(status.get("remaining_seconds", 0.0)),
                )
            except Exception as exc:
                logger.warning("Admin poll error (continuing): %s", exc)
            time.sleep(max(0.2, UI_POLL_INTERVAL_MS / 1000.0))

    def launch_cli(self, host: str, port: int, admin_username: str) -> None:
        """Launch the admin panel as a CLI interface (fallback).

        Logic:
            1. Create AdminClient, connect.
            2. Print menu of available commands.
            3. Enter input loop:
                 "start" → client.start_game()
                 "pause" → client.pause_game()
                 "resume" → client.resume_game()
                 "stop" → client.stop_game()
                 "news <msg>" → client.inject_event(msg)
                 "status" → client.get_full_status(), pretty-print
                 "quit" → disconnect and exit
        """
        self.mode = "cli"
        self.client = AdminClient()
        self.client.connect(host, port, admin_username)
        print("Admin CLI ready. Commands: start, pause, resume, stop, news <msg>, status, quit")
        while True:
            try:
                cmd = input("admin> ").strip()
            except (EOFError, KeyboardInterrupt):
                cmd = "quit"
            if not cmd:
                continue
            if cmd == "start":
                print(self.client.start_game())
            elif cmd == "pause":
                print(self.client.pause_game())
            elif cmd == "resume":
                print(self.client.resume_game())
            elif cmd == "stop":
                print(self.client.stop_game())
            elif cmd.startswith("news "):
                print(self.client.inject_event(cmd[5:].strip()))
            elif cmd == "status":
                print(self.client.get_full_status())
            elif cmd == "quit":
                self.shutdown()
                break
            else:
                print("Unknown command")

    def shutdown(self) -> None:
        """Clean shutdown."""
        if self.client:
            self.client.disconnect()
        self.client = None
        if self.wb is not None:
            try:
                self.wb.close()
            except Exception:
                pass
        self.wb = None
        if self.app is not None:
            try:
                self.app.quit()
            except Exception:
                pass
        self.app = None

    # ------------------------------------------------------------------
    # Excel UI updates (admin-specific)
    # ------------------------------------------------------------------

    def _update_user_table(self, status: dict) -> None:
        """Write all users' status to the monitoring table.

        Columns: User ID, Username, Cash, Positions (per instrument), PnL
        """
        if self.sheet is None:
            return
        users = status.get("users", {}).get("users", [])
        rows = [["user_id", "username", "cash", "open_order_count", "realized_pnl"]]
        for u in users:
            rows.append(
                [
                    u.get("user_id"),
                    u.get("username"),
                    u.get("cash"),
                    u.get("open_order_count"),
                    u.get("realized_pnl"),
                ]
            )
        self.sheet.range("A10").value = rows
        self.sheet.range("A10:E10").api.Font.Bold = True

    def _update_trade_log(self, trades: list[dict]) -> None:
        """Write global trade log to the trade log table."""
        if self.sheet is None:
            return
        rows = [["time", "entry_type", "data"]]
        for t in trades[-20:]:
            rows.append([t.get("timestamp"), t.get("entry_type"), str(t.get("data"))])
        self.sheet.range("H10").value = rows
        self.sheet.range("H10:J10").api.Font.Bold = True

    def _update_game_info(self, game_state: str, remaining: float) -> None:
        """Update game state and timer display."""
        if self.sheet is None:
            return
        self.sheet["A7"].value = game_state
        self.sheet["C7"].value = f"{remaining:.1f}s"
        if game_state == "RUNNING":
            self.sheet["A7"].color = (198, 239, 206)
        elif game_state == "PAUSED":
            self.sheet["A7"].color = (255, 235, 156)
        else:
            self.sheet["A7"].color = COLOR_DISPLAY

    def _setup_layout(self, sheet: Any, host: str, port: int, admin_username: str) -> None:
        """Build a clearer Excel layout with one-screen controls and legend."""
        sheet.clear()
        try:
            sheet.api.Application.ActiveWindow.DisplayGridlines = False
        except Exception:
            logger.debug("Could not disable gridlines for admin sheet.")
        for col, width in [("A", 14), ("B", 18), ("C", 12), ("D", 18), ("E", 18), ("F", 3), ("G", 3), ("H", 12), ("I", 14), ("J", 54)]:
            sheet.range(f"{col}:{col}").column_width = width

        sheet["A1"].value = "MMG Admin Panel"
        sheet["A2"].value = f"Connected as: {admin_username}"
        sheet["A3"].value = f"Server: {host}:{port}"
        sheet["A5"].value = "Command"
        sheet["A6"].value = "News"
        sheet["B6"].value = "FED surprise hike +50bps (example)"
        sheet["H5"].value = "Hint:"
        sheet["I5"].value = "Use START/PAUSE/RESUME/STOP/NEWS"
        sheet["H6"].value = "Hint:"
        sheet["I6"].value = "Set B5=NEWS to send B6 text"
        sheet["A7"].value = "WAITING"
        sheet["B7"].value = "Game State"
        sheet["C7"].value = "--"
        sheet["D7"].value = "Remaining"
        sheet["A9"].value = "Users"
        sheet["H9"].value = "Recent Events"
        sheet["A35"].value = "Legend"
        sheet["A36"].value = "Input cell"
        sheet["A37"].value = "Display cell"
        sheet["A38"].value = "Hint area"

        sheet["B5"].color = COLOR_INPUT
        sheet["B6"].color = COLOR_INPUT
        # A7 (game state value) and C7 (timer) are display cells; B7 (label) stays white
        sheet["A7"].color = COLOR_DISPLAY
        sheet["C7"].color = COLOR_DISPLAY
        sheet["A36"].color = COLOR_INPUT
        sheet["A37"].color = COLOR_DISPLAY
        sheet["A38"].color = COLOR_NOTE
        sheet["H5:I6"].color = COLOR_NOTE
        sheet["H5:I6"].api.Font.Italic = True
        sheet["A36:A38"].api.Font.Italic = True
        sheet["A9:E9"].color = COLOR_HEADER
        sheet["H9:J9"].color = COLOR_HEADER
        sheet.range("A1:J1").api.Font.Bold = True
        sheet.range("A9:E9").api.Font.Bold = True
        sheet.range("H9:J9").api.Font.Bold = True
        sheet.range("A1:J40").api.Borders.LineStyle = -4142
        for module_rng in ["A1:E7", "H5:I6", "A9:E33", "H9:J33", "A35:C38"]:
            self._set_module_border(sheet, module_rng)

    def _process_excel_commands(self, sheet: Any) -> None:
        """Read simple command cell and dispatch admin operations."""
        if self.client is None:
            return
        command = str(sheet["B5"].value or "").strip().upper()
        if not command:
            return
        if command == "START":
            self.client.start_game()
        elif command == "PAUSE":
            self.client.pause_game()
        elif command == "RESUME":
            self.client.resume_game()
        elif command == "STOP":
            self.client.stop_game()
        elif command == "NEWS":
            message = str(sheet["B6"].value or "").strip()
            if message:
                self.client.inject_event(message)
        # else: unknown command — silently ignore

        # Clear the command cell after dispatching so it isn't re-triggered
        sheet["B5"].value = None
        self._refresh_input_emphasis(sheet)

    def _set_module_border(self, sheet: Any, range_addr: str) -> None:
        """Apply thick black border around a module region."""
        try:
            rng = sheet.range(range_addr).api
            for edge in (7, 8, 9, 10):  # xlEdgeLeft/Top/Bottom/Right
                border = rng.Borders(edge)
                border.LineStyle = 1
                border.Weight = 4
                border.Color = 0
        except Exception:
            logger.debug("Failed to set admin module border: %s", range_addr)

    def _refresh_input_emphasis(self, sheet: Any) -> None:
        """Highlight filled input cells with blue bold text."""
        for cell in ("B5", "B6"):
            try:
                value = sheet[cell].value
                has_value = value not in (None, "", "FED surprise hike +50bps (example)")
                sheet[cell].api.Font.Bold = bool(has_value)
                sheet[cell].api.Font.Color = 12611584 if has_value else 0
            except Exception:
                logger.debug("Failed to refresh admin input emphasis for %s", cell)
