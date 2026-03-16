"""ExcelTerminal: top-level controller for one user's Excel trading terminal.

Lifecycle:
    1. launch() → open Excel workbook, setup UI layout, inject VBA, save as .xlsm,
       start connector, begin polling.
    2. Main loop: Excel stays open, _poll_loop() runs in daemon thread.
       - _poll_incoming():    drains WebSocket callbacks, refreshes UI.
       - _poll_cmd_queue():   picks up JSON command files written by VBA button macros.
    3. shutdown() → disconnect, stop bot, close workbook.

Button mechanism (VBA command queue):
    When the user clicks a shape button in Excel, the VBA macro writes a small
    JSON file to <workbook_dir>/__mmg_cmds/cmd_<timestamp>.json.  The polling
    loop reads each file, parses the command, calls the appropriate do_*()
    method, and deletes the file.  This replaces the unreliable RunPython
    callback approach and requires no xlwings add-in.

Threading:
    - Main thread:  initial launch, Excel COM setup, workbook save.
    - Daemon thread (_poll_loop): periodic UI refresh + cmd queue drain.
      All COM calls on this thread go through xlwings which serialises them.
    - Daemon thread (ClientConnector): WebSocket + asyncio.
"""

from __future__ import annotations

import json
import logging
import pathlib
import re
import threading
import time
from typing import Any

from common.config import UI_POLL_INTERVAL_MS
from client.connector import ClientConnector
from client.api import TradingAPI
from client.bot_runner import BotRunner
from excel_ui.ui_manager import UIManager
from excel_ui import handlers

logger = logging.getLogger("mmg.terminal")

# xlsm FileFormat constant for SaveAs
_XL_FORMAT_XLSM = 52  # xlOpenXMLWorkbookMacroEnabled


class ExcelTerminal:
    """Controller for one user's Excel-based trading terminal."""

    def __init__(self) -> None:
        self.app: Any = None
        self.wb: Any = None
        self.connector: ClientConnector | None = None
        self.api: TradingAPI | None = None
        self.bot_runner: BotRunner | None = None
        self.ui_manager: UIManager | None = None
        self._username: str = ""   # set in launch(); used for per-user filenames
        self._workbook_path: str | None = None  # Full path to saved workbook

        # Cached state for UI refresh (updated by WebSocket callbacks; pushed to
        # Excel by _poll_incoming on the daemon thread where COM is initialised)
        self.game_state: str = "WAITING"
        self.remaining_seconds: float = 0.0
        self.order_books: dict[str, dict] = {}
        self.my_orders: list[dict] = []
        self.portfolio: dict = {}
        self.recent_trades: list[dict] = []
        self.game_events: list[dict] = []

        # Connection state tracked independently so _poll_incoming can always
        # push the correct status even after setup_layout clears the sheet.
        self._is_connected: bool = False
        self._user_id: int | None = None

        # Layout-rebuild flag: set by _on_initial_sync (asyncio thread) when
        # instruments arrive; consumed by _poll_incoming (daemon/COM thread).
        self._layout_dirty: bool = False
        self._layout_instruments: list[str] = []

        # Pending game result (set by _on_game_result, shown by _poll_incoming)
        self._game_result: dict | None = None

        # Command queue directory — set in _save_as_xlsm(), per-user
        self.cmd_queue_dir: pathlib.Path | None = None

        self._poll_thread: threading.Thread | None = None
        self._stop_event = threading.Event()

    def _safe_username(self) -> str:
        """Return a filesystem-safe version of the username (max 30 chars)."""
        return re.sub(r"[^a-zA-Z0-9_-]", "_", self._username or "user")[:30]

    # ------------------------------------------------------------------
    # Lifecycle
    # ------------------------------------------------------------------

    def launch(self, username: str, host: str, port: int) -> None:
        """Open Excel, setup UI, inject VBA, save workbook, connect to exchange.

        Logic:
            1. Import xlwings (deferred to avoid errors on non-Windows systems).
            2. Open Excel and add a new workbook.
            3. Setup UI layout (headers, cells, shape buttons bound to VBA macros).
            4. Save as mmg_terminal.xlsm in the project root so that VBA's
               ThisWorkbook.Path resolves correctly and the command queue
               directory is predictable.
            5. Create the __mmg_cmds/ command queue directory.
            6. Connect to the exchange server.
            7. Register API callbacks, start the polling thread.
        """
        import xlwings as xw  # type: ignore

        self._username = username

        # Must set AccessVBOM BEFORE opening Excel; Excel reads security settings
        # at startup and caches them — changing the registry while Excel is already
        # running has no effect on the current session.
        UIManager._enable_vba_access()

        # Per-user cmd_subdir keeps multiple simultaneous terminals isolated.
        safe_user = self._safe_username()
        cmd_subdir = f"__mmg_cmds_{safe_user}"

        if self.app is None:
            self.app = xw.App(visible=True)
        if self.wb is None:
            self.wb = self.app.books.add()
        if self.ui_manager is None:
            self.ui_manager = UIManager(self.wb, cmd_subdir=cmd_subdir)
            self.ui_manager.setup_layout(instruments=[])

        self.ui_manager.update_connection_status(False, None, username)

        # Save as .xlsm so VBA macros are persisted and ThisWorkbook.Path is set
        self._save_as_xlsm()

        # Connect to exchange
        self.api = TradingAPI()

        # Register callbacks BEFORE connecting so INITIAL_SYNC is captured
        handlers.set_terminal(self)
        self.api.on_order_book_update(self._on_order_book_update)
        self.api.on_order_update(self._on_order_update)
        self.api.on_trade(self._on_trade)
        self.api.on_game_event(self._on_game_event)
        self.api.on_game_result(self._on_game_result)
        self.api.on_initial_sync(self._on_initial_sync)
        self.api.on_portfolio_update(self._on_portfolio_update)

        ack = self.api.connect(host, port, username)
        self._is_connected = True
        self._user_id = ack.get("user_id")
        self.bot_runner = BotRunner(self.api)
        self.ui_manager.update_connection_status(True, self._user_id, username)

        if self.api.initial_sync_payload:
            self._on_initial_sync(self.api.initial_sync_payload)

        self._stop_event.clear()
        self._poll_thread = threading.Thread(
            target=self._poll_loop, daemon=True, name="mmg-excel-poller"
        )
        self._poll_thread.start()

    def shutdown(self) -> None:
        """Stop polling, disconnect, stop bot, close Excel."""
        self._stop_event.set()
        if self._poll_thread and self._poll_thread.is_alive():
            self._poll_thread.join(timeout=2.0)
        if self.bot_runner:
            self.bot_runner.stop()
        if self.api:
            self.api.disconnect()
        self.api = None

    # ------------------------------------------------------------------
    # Workbook persistence
    # ------------------------------------------------------------------

    def _save_as_xlsm(self) -> None:
        """Save the workbook as mmg_terminal.xlsm in the project root.

        After saving, sets self.cmd_queue_dir to <workbook_dir>/__mmg_cmds
        and creates that directory so VBA can immediately write command files.

        The file is saved using the COM SaveAs API with FileFormat=52
        (xlOpenXMLWorkbookMacroEnabled) to ensure the .xlsm container format
        is used even though no VBA is loaded yet (it will be injected from
        the UIManager.setup_layout call that injects the VBA module).
        """
        if self.wb is None:
            return
        # Project root is two levels up from this file (excel_ui/terminal.py)
        project_root = pathlib.Path(__file__).resolve().parent.parent
        safe_user = self._safe_username()
        # Per-user filename avoids the "Cannot access" lock error when multiple
        # terminals run simultaneously (e.g. Alice + Bob both open at once).
        xlsm_filename = f"mmg_terminal_{safe_user}.xlsm"
        xlsm_path = project_root / xlsm_filename
        try:
            self.wb.api.SaveAs(Filename=str(xlsm_path), FileFormat=_XL_FORMAT_XLSM)
            self._workbook_path = str(xlsm_path)  # Store path for polling thread
            logger.info("Workbook saved as %s", xlsm_path)
        except Exception as exc:
            logger.warning("SaveAs xlsm failed (%s); continuing without file save.", exc)
            # Even if SaveAs fails, store the workbook path for thread-local reconnection
            try:
                self._workbook_path = self.wb.fullname
            except Exception:
                pass

        # Per-user command queue directory matches what the VBA module was compiled with.
        try:
            wb_full = self.wb.fullname
            wb_dir = pathlib.Path(wb_full).parent if wb_full else project_root
        except Exception:
            wb_dir = project_root
        cmd_subdir = f"__mmg_cmds_{safe_user}"
        self.cmd_queue_dir = wb_dir / cmd_subdir
        self.cmd_queue_dir.mkdir(parents=True, exist_ok=True)
        logger.info("Command queue directory: %s", self.cmd_queue_dir)

    # ------------------------------------------------------------------
    # Polling loop
    # ------------------------------------------------------------------

    def _poll_loop(self) -> None:
        """Daemon thread: refresh UI and drain VBA command queue every tick.

        COM must be initialised on every thread that calls into Excel.  Without
        this the xlwings cell-write calls in _poll_incoming raise silently (all
        errors are swallowed by the try/except in that method), producing the
        symptom of buttons working (pure file/WebSocket I/O) while the display
        never updates.

        CRITICAL: To avoid RPC_E_WRONG_THREAD errors, this thread must create
        its own xlwings objects rather than using objects created on the main
        thread. We reconnect to the workbook using its saved path.
        """
        # COM initialization is mandatory for thread-local Excel access
        try:
            import pythoncom  # type: ignore
            pythoncom.CoInitialize()
            logger.info("[POLL] COM initialized on polling thread")
        except ImportError:
            logger.critical("[POLL] pythoncom not available - cannot initialize COM")
            raise
        except Exception as exc:
            # CoInitialize can return S_FALSE if already initialized, which is OK
            # But other failures are fatal
            logger.critical(f"[POLL] COM initialization failed: {exc}")
            raise

        # Create thread-local xlwings objects - mandatory for correct COM threading
        if not self._workbook_path:
            logger.critical("[POLL] No workbook path available - cannot create thread-local objects")
            raise RuntimeError("Workbook path not set before polling started")

        try:
            import xlwings as xw  # type: ignore
            # Reconnect to the workbook from this thread
            thread_wb = xw.Book(self._workbook_path)
            safe_user = self._safe_username()
            cmd_subdir = f"__mmg_cmds_{safe_user}"
            thread_ui_manager = UIManager(thread_wb, cmd_subdir=cmd_subdir)
            logger.info("[POLL] Thread-local xlwings objects created successfully")
        except Exception as exc:
            logger.critical(f"[POLL] Failed to create thread-local xlwings objects: {exc}", exc_info=True)
            raise RuntimeError(f"Cannot create thread-local Excel objects: {exc}") from exc

        # Startup self-test: verify first COM write succeeds
        try:
            logger.info("[POLL] Running startup self-test: attempting first COM write")
            import time as time_module
            test_start = time_module.time()
            # Perform a simple write operation to verify COM threading works
            thread_ui_manager.update_connection_status("TESTING")
            test_duration = time_module.time() - test_start
            logger.info(f"[POLL] Startup self-test PASSED: COM write succeeded in {test_duration:.3f}s")
        except Exception as exc:
            logger.critical(f"[POLL] Startup self-test FAILED: First COM write failed: {exc}", exc_info=True)
            raise RuntimeError(f"COM threading self-test failed: {exc}") from exc

        try:
            interval = max(0.05, UI_POLL_INTERVAL_MS / 1000.0)
            while not self._stop_event.is_set():
                self._poll_incoming(thread_ui_manager)
                self._poll_cmd_queue()
                time.sleep(interval)
        finally:
            try:
                import pythoncom  # type: ignore
                pythoncom.CoUninitialize()
            except Exception:
                pass

    def _poll_incoming(self, ui_manager: UIManager | None = None) -> None:
        """Push cached WebSocket state to Excel UI.

        WebSocket callbacks run in the asyncio/WebSocket thread where Excel COM
        is not initialised.  They only update Python-side caches.  This method
        runs on the daemon polling thread (COM-safe) and does all the actual
        cell writes.

        Args:
            ui_manager: Thread-local UIManager instance. If None, uses self.ui_manager.
        """
        import logging
        logger = logging.getLogger("mmg.terminal")

        ui_mgr = ui_manager or self.ui_manager
        if ui_mgr is None:
            return
        try:
            # --- Layout rebuild triggered by _on_initial_sync -----------------
            # Instruments are now known; setup_layout must run on a COM thread.
            if self._layout_dirty and self._layout_instruments:
                self._layout_dirty = False
                ui_mgr.setup_layout(instruments=self._layout_instruments)
                # setup_layout clears the sheet, so immediately restore status
                ui_mgr.update_connection_status(
                    self._is_connected, self._user_id, self._username
                )

            # --- Connection status --------------------------------------------
            ui_mgr.update_connection_status(
                self._is_connected, self._user_id, self._username
            )

            # --- Game timer / state -------------------------------------------
            logger.info(f"[POLL] Updating UI: game_state={self.game_state}, remaining={self.remaining_seconds}")
            logger.debug(f"[TERMINAL] Cache updated: game_state={self.game_state}, remaining_seconds={self.remaining_seconds}")
            ui_mgr.update_game_status(self.game_state, self.remaining_seconds)

            # --- Order book (for the currently-selected instrument) -----------
            if self.order_books:
                try:
                    instr = str(
                        ui_mgr.sheet.range("B5").value or ""
                    ).strip()
                except Exception:
                    instr = ""
                book = self.order_books.get(instr)
                if book is None:
                    book = next(iter(self.order_books.values()))
                symbol = book.get("symbol", "")
                bids_count = len(book.get("bids", []))
                asks_count = len(book.get("asks", []))
                logger.debug(f"[TERMINAL] Cache updated: order_book symbol={symbol}, bids={bids_count}, asks={asks_count}")
                ui_mgr.update_order_book(book)

            # --- My open orders -----------------------------------------------
            logger.debug(f"[TERMINAL] Cache updated: my_orders count={len(self.my_orders)}")
            ui_mgr.update_my_orders(self.my_orders)

            # --- Portfolio ----------------------------------------------------
            cash = self.portfolio.get("cash") if self.portfolio else None
            positions_count = len(self.portfolio.get("positions", [])) if self.portfolio else 0
            logger.debug(f"[TERMINAL] Cache updated: portfolio cash={cash}, positions={positions_count}")
            ui_mgr.update_portfolio(self.portfolio)

            # --- Recent trades ------------------------------------------------
            logger.debug(f"[TERMINAL] Cache updated: recent_trades count={len(self.recent_trades)}")
            ui_mgr.update_recent_trades(self.recent_trades)

            # --- Game event log -----------------------------------------------
            if self.game_events:
                ui_mgr.update_events(self.game_events)

            # --- Bot status ---------------------------------------------------
            if self.bot_runner:
                ui_mgr.update_bot_status(
                    self.bot_runner.is_running, self.bot_runner.get_log(5)
                )

            # --- Game result (show once then clear) ---------------------------
            if self._game_result is not None:
                result = self._game_result
                self._game_result = None
                ui_mgr.show_results(result)

            ui_mgr.refresh_input_emphasis()
            self._handle_action_clicks_fallback()
        except KeyboardInterrupt:
            # Allow clean shutdown
            logger.info("[POLL] Keyboard interrupt received")
            raise
        except Exception as exc:
            # Log non-fatal errors but allow fatal COM errors to propagate
            if "RPC_E_WRONG_THREAD" in str(exc) or "CoInitialize" in str(exc):
                logger.critical(f"[POLL] Fatal COM threading error: {exc}", exc_info=True)
                raise
            logger.error(f"[POLL] Error updating UI: {exc}", exc_info=True)

    # ------------------------------------------------------------------
    # VBA command queue processing
    # ------------------------------------------------------------------

    def _poll_cmd_queue(self) -> None:
        """Scan __mmg_cmds/ for new JSON command files written by VBA macros.

        Files are processed in alphabetical order (timestamp-prefixed names
        give chronological order), executed, then deleted.  Errors in
        individual files are logged but do not interrupt processing of others.
        """
        if self.cmd_queue_dir is None or not self.cmd_queue_dir.exists():
            return
        for cmd_file in sorted(self.cmd_queue_dir.glob("cmd_*.json")):
            try:
                text = cmd_file.read_text(encoding="utf-8")
                cmd_file.unlink()  # delete before processing to avoid double-fire on error
                data = json.loads(text)
                self._execute_vba_command(data)
            except json.JSONDecodeError as exc:
                logger.warning("Malformed command file %s: %s", cmd_file.name, exc)
            except Exception as exc:
                logger.warning("Failed to process command file %s: %s", cmd_file.name, exc)
                try:
                    cmd_file.unlink(missing_ok=True)
                except Exception:
                    pass

    def _execute_vba_command(self, data: dict) -> None:
        """Dispatch a command dict read from a VBA command file.

        Expected format:
            {"cmd": "<action>", "params": {<key>: <value>, ...}}

        The "params" value can be a JSON object (already parsed by json.loads)
        or occasionally a JSON string if the VBA produced nested JSON text.
        All do_*() methods are called from the polling daemon thread; they
        communicate with the exchange via thread-safe queue operations.
        """
        cmd = data.get("cmd", "")
        params = data.get("params", {})
        if isinstance(params, str):
            try:
                params = json.loads(params)
            except Exception:
                params = {}

        logger.debug("VBA command: %s %s", cmd, params)

        try:
            if cmd == "connect":
                host = str(params.get("host", "localhost"))
                port_raw = params.get("port", 8765)
                port = int(port_raw) if port_raw else 8765
                username = str(params.get("username", "")).strip()
                if not username:
                    self._notice("Username is required.", error=True)
                    return
                self.do_connect(host, port, username)
                self._notice("Connected. Waiting for market data sync.")

            elif cmd == "submit_order":
                symbol = str(params.get("symbol", ""))
                side = str(params.get("side", "BUY")).upper()
                order_type = str(params.get("order_type", "LIMIT")).upper()
                price_raw = params.get("price")
                price = int(price_raw) if price_raw is not None and price_raw != "null" else None
                quantity_raw = params.get("quantity", 0)
                quantity = int(quantity_raw) if quantity_raw else 0

                if not symbol:
                    self._notice("Symbol is required.", error=True)
                    return
                if order_type == "LIMIT" and (price is None or price <= 0):
                    self._notice("LIMIT order requires a positive Price.", error=True)
                    return
                if quantity <= 0:
                    self._notice("Quantity must be a positive integer.", error=True)
                    return
                self.do_submit_order(symbol, side, order_type, price, quantity)
                self._notice(f"Order submitted: {side} {quantity}x {symbol} @ {price or 'MKT'}")

            elif cmd == "cancel_order":
                order_id_raw = params.get("order_id", 0)
                order_id = int(order_id_raw) if order_id_raw else 0
                if order_id > 0:
                    self.do_cancel_order(order_id)
                    self._notice(f"Cancel request sent for order {order_id}.")

            elif cmd == "cancel_all":
                self.do_cancel_all()
                self._notice("Cancel-all request sent.")

            elif cmd == "start_bot":
                raw_path = str(params.get("script_path", "")).strip()
                # VBA escapes backslashes; unescape here
                script_path = raw_path.replace("\\\\", "\\")
                if not script_path:
                    self._notice("Bot script path is required.", error=True)
                    return
                self.do_start_bot(script_path)
                self._notice(f"Bot started: {pathlib.Path(script_path).name}")

            elif cmd == "stop_bot":
                self.do_stop_bot()
                self._notice("Bot stopped.")

            else:
                logger.warning("Unknown VBA command: %r", cmd)

        except Exception as exc:
            logger.error("VBA command '%s' failed: %s", cmd, exc)
            self._notice(f"Command failed: {exc}", error=True)

    # ------------------------------------------------------------------
    # Action triggers (called by handlers.py and _execute_vba_command)
    # ------------------------------------------------------------------

    def do_connect(self, host: str, port: int, username: str) -> None:
        """(Re)connect to the exchange server."""
        try:
            if self.bot_runner:
                self.bot_runner.stop()
            if self.api and self.api.is_connected:
                self.api.disconnect()
            self.api = TradingAPI()

            # Register callbacks BEFORE connecting so INITIAL_SYNC is captured
            self.api.on_order_book_update(self._on_order_book_update)
            self.api.on_order_update(self._on_order_update)
            self.api.on_trade(self._on_trade)
            self.api.on_game_event(self._on_game_event)
            self.api.on_game_result(self._on_game_result)
            self.api.on_initial_sync(self._on_initial_sync)
            self.api.on_portfolio_update(self._on_portfolio_update)

            ack = self.api.connect(host, port, username)
            self._is_connected = True
            self._user_id = ack.get("user_id")
            self._username = username
            if self.ui_manager:
                self.ui_manager.update_connection_status(True, self._user_id, username)
            if self.api.initial_sync_payload:
                self._on_initial_sync(self.api.initial_sync_payload)
            self.bot_runner = BotRunner(self.api)
        except Exception:
            self._is_connected = False
            self._user_id = None
            if self.ui_manager:
                self.ui_manager.update_connection_status(False, None, username)
            raise

    def do_submit_order(
        self, symbol: str, side: str, order_type: str, price: int | None, quantity: int
    ) -> None:
        """Send a limit or market order to the exchange."""
        if self.api is None:
            return
        try:
            if order_type == "LIMIT":
                self.api.submit_limit_order(symbol, side, int(price or 0), int(quantity))
            else:
                self.api.submit_market_order(symbol, side, int(quantity))
        except Exception:
            self._notice("Order request failed. Check inputs and server state.", error=True)
            raise

    def do_cancel_order(self, order_id: int) -> None:
        """Cancel a specific order by ID."""
        if self.api:
            self.api.cancel_order(order_id)

    def do_cancel_all(self) -> None:
        """Cancel all open orders for the current user."""
        if self.api:
            self.api.cancel_all()

    def do_start_bot(self, script_path: str) -> None:
        """Start a trading bot from the given script path."""
        if not self.bot_runner:
            return
        if script_path.lower().endswith(".py"):
            self.bot_runner.run_python_inprocess(script_path)
        else:
            self.bot_runner.run_subprocess(script_path)

    def do_stop_bot(self) -> None:
        """Stop the running trading bot."""
        if self.bot_runner:
            self.bot_runner.stop()

    # ------------------------------------------------------------------
    # WebSocket callback handlers
    # ------------------------------------------------------------------

    def _on_order_book_update(self, payload: dict) -> None:
        # Cache only — UI is pushed by _poll_incoming on the COM-safe daemon thread.
        symbol = payload.get("symbol")
        bids_count = len(payload.get("bids", []))
        asks_count = len(payload.get("asks", []))
        logger.debug(f"[HANDLERS] Handling order_book_update: symbol={symbol}, bids={bids_count}, asks={asks_count}")
        if symbol:
            self.order_books[symbol] = payload

    def _on_order_update(self, payload: dict) -> None:
        # Cache only — _poll_incoming pushes to Excel.
        order_id = payload.get("order_id")
        status = payload.get("status", "")
        logger.debug(f"[HANDLERS] Handling order_update: order_id={order_id}, status={status}")
        if order_id is not None:
            updated = False
            for i, o in enumerate(self.my_orders):
                if o.get("order_id") == order_id:
                    if status in ("FILLED", "CANCELLED"):
                        self.my_orders.pop(i)
                    else:
                        self.my_orders[i] = payload
                    updated = True
                    break
            if not updated and status not in ("FILLED", "CANCELLED"):
                self.my_orders.append(payload)

    def _on_trade(self, payload: dict) -> None:
        # Cache only.
        trade_id = payload.get("trade_id")
        symbol = payload.get("symbol")
        price = payload.get("price")
        quantity = payload.get("quantity")
        logger.debug(f"[HANDLERS] Handling trade: trade_id={trade_id}, symbol={symbol}, price={price}, quantity={quantity}")
        self.recent_trades.insert(0, payload)
        self.recent_trades = self.recent_trades[:20]

    def _on_game_event(self, payload: dict) -> None:
        # Cache only.
        import logging
        logger = logging.getLogger("mmg.terminal")
        event_type = payload.get("event_type", "")
        logger.debug(f"[HANDLERS] Handling game_event: event_type={event_type}")
        logger.info(f"[TERMINAL] _on_game_event called: {payload}")

        self.game_events.insert(0, payload)
        self.game_events = self.game_events[:20]

        # Update game_state based on event_type
        logger.info(f"[TERMINAL] event_type={event_type}, current game_state={self.game_state}")

        if event_type == "GAME_START":
            self.game_state = "RUNNING"
        elif event_type == "GAME_PAUSE":
            self.game_state = "PAUSED"
        elif event_type == "GAME_RESUME":
            self.game_state = "RUNNING"
        elif event_type == "GAME_END":
            self.game_state = "ENDED"

        logger.info(f"[TERMINAL] Updated game_state to: {self.game_state}")

        # Update remaining_seconds if provided
        if "remaining_seconds" in payload:
            self.remaining_seconds = float(payload.get("remaining_seconds", self.remaining_seconds))
            logger.info(f"[TERMINAL] Updated remaining_seconds to: {self.remaining_seconds}")

    def _on_portfolio_update(self, payload: dict) -> None:
        # Cache only — _poll_incoming pushes to Excel.
        cash = payload.get("cash")
        positions_count = len(payload.get("positions", []))
        logger.debug(f"[HANDLERS] Handling portfolio_update: cash={cash}, positions={positions_count}")
        self.portfolio = payload

    def _on_game_result(self, payload: dict) -> None:
        # Store result; _poll_incoming will call show_results on the COM thread.
        self._game_result = payload

    def _on_initial_sync(self, payload: dict) -> None:
        """Update all caches from the server's initial-sync snapshot.

        Called from the asyncio WebSocket thread OR from the main/daemon thread
        (when initial_sync_payload is available immediately after connect).
        We never call Excel COM here — instead we set _layout_dirty so that
        _poll_incoming rebuilds the layout on the COM-safe daemon thread.
        """
        import logging
        logger = logging.getLogger("mmg.terminal")
        logger.info(f"[TERMINAL] _on_initial_sync called: game_state={payload.get('game_state')}, remaining={payload.get('remaining_seconds')}")

        self.order_books = payload.get("order_books", {})
        self.portfolio = payload.get("portfolio", {})
        self.my_orders = payload.get("open_orders", [])
        self.recent_trades = payload.get("recent_trades", [])
        self.game_state = payload.get("game_state", self.game_state)
        self.remaining_seconds = float(payload.get("remaining_seconds", self.remaining_seconds))

        logger.info(f"[TERMINAL] After _on_initial_sync: self.game_state={self.game_state}, self.remaining_seconds={self.remaining_seconds}")

        new_instruments = list(self.order_books.keys())
        if new_instruments:
            self._layout_instruments = new_instruments
            self._layout_dirty = True

    # ------------------------------------------------------------------
    # Active-cell fallback (last resort when VBA macros are unavailable)
    # ------------------------------------------------------------------

    def _handle_action_clicks_fallback(self) -> None:
        """Detect cell-selection-based action triggers as an ultimate fallback.

        If the user clicks an action cell (e.g. A3 for CONNECT) and VBA macros
        are not firing (macros disabled, VBA injection failed), this method
        reads the selected cell address and dispatches the matching action.
        Debounced via UIManager to prevent double-firing within 0.8 s.
        """
        if self.ui_manager is None:
            return
        action = self.ui_manager.consume_action_click()
        if action is None:
            return
        try:
            if action == "CONNECT":
                host, port, username = self.ui_manager.read_connection_inputs()
                if not username:
                    self._notice("Username is required.", error=True)
                    return
                self.do_connect(host, port, username)
                self._notice("Connected. Waiting for market data sync.")

            elif action == "SUBMIT_ORDER":
                order = self.ui_manager.read_order_inputs()
                if not order["symbol"]:
                    self._notice("Symbol is required.", error=True)
                    return
                if order["order_type"] == "LIMIT" and (order["price"] is None or order["price"] <= 0):
                    self._notice("LIMIT order requires a positive Price.", error=True)
                    return
                if order["quantity"] <= 0:
                    self._notice("Quantity must be a positive integer.", error=True)
                    return
                self.do_submit_order(
                    order["symbol"], order["side"], order["order_type"],
                    order["price"], order["quantity"],
                )
                self._notice("Order submitted.")

            elif action == "CANCEL_ALL":
                self.do_cancel_all()
                self._notice("Cancel-all request sent.")

            elif action == "START_BOT":
                script_path = self.ui_manager.read_bot_script_path()
                if not script_path:
                    self._notice("Please provide bot script path.", error=True)
                    return
                self.do_start_bot(script_path)
                self._notice("Bot started.")

            elif action == "STOP_BOT":
                self.do_stop_bot()
                self._notice("Bot stopped.")

        except Exception as exc:
            self._notice(f"Action failed: {exc}", error=True)

    # ------------------------------------------------------------------
    # Convenience
    # ------------------------------------------------------------------

    def _notice(self, message: str, error: bool = False) -> None:
        """Write a notice message to the UI if available."""
        if self.ui_manager:
            self.ui_manager.show_notice(message, is_error=error)
