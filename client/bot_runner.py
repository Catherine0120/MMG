"""BotRunner: execute user-provided trading bot scripts.

Supports two execution modes:
    1. In-process Python: Load and run a .py script in a background thread,
       passing the existing TradingAPI object. The bot shares the same
       WebSocket connection and user identity. Preferred mode.
    2. Subprocess: Launch an .exe or .py as a child process. The subprocess
       connects to the server independently with the same username
       (server allows multiple connections per user).

The BotRunner is owned by ExcelTerminal and controlled via the Bot Panel.
"""

from __future__ import annotations

import logging
import subprocess
import sys
import threading
import importlib.util
from pathlib import Path
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from client.api import TradingAPI

logger = logging.getLogger("mmg.bot")


class BotRunner:
    """Manages execution of a user-provided trading bot."""

    def __init__(self, api: TradingAPI) -> None:
        """
        Args:
            api: The TradingAPI instance from the parent terminal.
                 Passed to in-process bots so they share the connection.
        """
        self.api = api
        self._thread: threading.Thread | None = None
        self._process: subprocess.Popen | None = None
        self._stop_event = threading.Event()
        self.is_running: bool = False
        self.log_lines: list[str] = []       # Captured bot output (last N lines)

    # ------------------------------------------------------------------
    # In-process Python bot
    # ------------------------------------------------------------------

    def run_python_inprocess(self, script_path: str) -> None:
        """Load and execute a Python script in a background thread.

        The script is expected to define a `run(api)` function or to use
        TradingAPI directly when imported.

        Logic:
            1. Validate script_path exists and ends with .py.
            2. Set is_running = True, clear _stop_event.
            3. Start a daemon thread that:
                a. Loads the script module dynamically.
                b. If module has a run(api) function, call it.
                c. Otherwise, the script's top-level code runs on import.
                d. Catch exceptions, log to self.log_lines.
            4. Thread sets is_running = False when done.

        Args:
            script_path: Path to a .py file.
        """
        path = Path(script_path)
        if not path.exists() or path.suffix.lower() != ".py":
            raise FileNotFoundError(f"Invalid python script path: {script_path}")
        self.stop()
        self._stop_event.clear()
        self.is_running = True
        self.log_lines.append(f"Starting in-process bot: {path}")
        self._thread = threading.Thread(
            target=self._inprocess_thread, args=(str(path),), daemon=True, name="mmg-bot-inprocess"
        )
        self._thread.start()

    def _inprocess_thread(self, script_path: str) -> None:
        """Thread target for in-process bot execution.

        Logic:
            1. spec = importlib.util.spec_from_file_location(...)
            2. module = importlib.util.module_from_spec(spec)
            3. Inject `api` into module namespace.
            4. spec.loader.exec_module(module)
            5. If module has `run` callable: module.run(self.api)
            6. Catch exceptions → log_lines.append(error_msg)
            7. self.is_running = False
        """
        try:
            module_name = f"mmg_user_bot_{int(threading.get_native_id())}"
            spec = importlib.util.spec_from_file_location(module_name, script_path)
            if spec is None or spec.loader is None:
                raise RuntimeError("Unable to load script module")
            module = importlib.util.module_from_spec(spec)
            setattr(module, "api", self.api)
            setattr(module, "stop_event", self._stop_event)
            spec.loader.exec_module(module)
            run_fn = getattr(module, "run", None)
            if callable(run_fn):
                run_fn(self.api)
            self.log_lines.append("In-process bot exited.")
        except Exception as exc:
            self.log_lines.append(f"In-process bot error: {exc}")
            logger.exception("In-process bot crashed")
        finally:
            self.is_running = False

    # ------------------------------------------------------------------
    # Subprocess bot (.exe or standalone .py)
    # ------------------------------------------------------------------

    def run_subprocess(self, executable_path: str) -> None:
        """Launch a bot as a child process.

        Logic:
            1. Determine if .py or .exe.
            2. Build command:
                .py → [sys.executable, script_path, --host, --port, --username]
                .exe → [exe_path, --host, --port, --username]
            3. subprocess.Popen with stdout/stderr capture.
            4. Start a daemon thread to read stdout/stderr → log_lines.
            5. Set is_running = True.
        """
        path = Path(executable_path)
        if not path.exists():
            raise FileNotFoundError(f"Bot executable not found: {executable_path}")
        self.stop()
        self._stop_event.clear()

        host = getattr(self.api.connector, "host", "localhost") if self.api.connector else "localhost"
        port = getattr(self.api.connector, "port", 8765) if self.api.connector else 8765
        username = self.api.username or "BOT"

        if path.suffix.lower() == ".py":
            cmd = [sys.executable, str(path), "--host", str(host), "--port", str(port), "--user", str(username)]
        else:
            cmd = [str(path), "--host", str(host), "--port", str(port), "--user", str(username)]

        self._process = subprocess.Popen(
            cmd,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            bufsize=1,
        )
        self.is_running = True
        self.log_lines.append(f"Starting subprocess bot: {' '.join(cmd)}")

        def _capture_output() -> None:
            try:
                if self._process and self._process.stdout:
                    for line in self._process.stdout:
                        self.log_lines.append(line.rstrip("\n"))
            finally:
                self.is_running = False

        self._thread = threading.Thread(target=_capture_output, daemon=True, name="mmg-bot-log-reader")
        self._thread.start()

    # ------------------------------------------------------------------
    # Control
    # ------------------------------------------------------------------

    def stop(self) -> None:
        """Stop the running bot (either in-process or subprocess).

        Logic:
            1. Set _stop_event (in-process bots can check this to exit gracefully).
            2. If subprocess: terminate the process.
            3. Wait for thread to finish.
            4. Set is_running = False.
        """
        self._stop_event.set()
        if self._process is not None and self._process.poll() is None:
            self._process.terminate()
            try:
                self._process.wait(timeout=2.0)
            except subprocess.TimeoutExpired:
                self._process.kill()
        self._process = None
        if self._thread is not None and self._thread.is_alive():
            self._thread.join(timeout=2.0)
        self.is_running = False
        self.log_lines.append("Bot stopped.")

    def get_log(self, n: int = 10) -> list[str]:
        """Return the last n lines of bot log output."""
        return self.log_lines[-n:]
