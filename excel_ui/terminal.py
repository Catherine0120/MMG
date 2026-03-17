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
import queue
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

        # UI event queue: daemon thread enqueues events, main thread consumes
        # and performs Excel COM operations (Solution A for COM threading bug)
        self.ui_event_queue: queue.Queue = queue.Queue()

        # Latest UI state snapshot for high-frequency state (connection, game, order book).
        # Written by daemon thread, read by main thread. Atomic dict replacement under GIL.
        self._ui_snapshot: dict = {}

        # Urgent render flags set by WS callbacks; cleared by main thread after rendering.
        # Ensures state transitions (GAME_START etc.) appear in the next 100ms cycle.
        self._urgent_ui_flags: dict = {}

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

        # Initialize command queue directory using the same root as VBA injection.
        # Path must match CMD_DIR baked into the VBA module by _inject_vba_module().
        # This replaces the old _save_as_xlsm() call which was the only place that
        # set cmd_queue_dir — workbook save is not required for the queue to work.
        project_root = pathlib.Path(__file__).resolve().parent.parent
        self.cmd_queue_dir = project_root / cmd_subdir
        self.cmd_queue_dir.mkdir(parents=True, exist_ok=True)
        logger.info("[TERMINAL] Command queue directory: %s", self.cmd_queue_dir)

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

        # Main thread event loop: consume UI events and perform Excel COM operations
        logger.info("[TERMINAL] Entering main UI event loop (Ctrl+C to exit)")
        try:
            while True:
                self._consume_ui_events()
                time.sleep(0.1)  # 100ms cycle, responsive to UI updates
        except KeyboardInterrupt:
            logger.info("[TERMINAL] Shutting down...")
            self.shutdown()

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
        """DEPRECATED — do not call.

        cmd_queue_dir is now initialized directly in launch() using the same
        project_root formula as _inject_vba_module(), so workbook save is not
        required for the VBA command queue to function.

        Retained for reference only. Will be removed in a future cleanup.
        """
        import warnings
        warnings.warn(
            "_save_as_xlsm() is deprecated and has no effect. "
            "cmd_queue_dir is set in launch().",
            DeprecationWarning,
            stacklevel=2,
        )
        return

    # ------------------------------------------------------------------
    # Polling loop
    # ------------------------------------------------------------------

    def _poll_loop(self) -> None:
        """Daemon thread: enqueue UI events and drain VBA command queue every tick.

        This thread NO LONGER makes Excel COM calls directly. Instead, it:
        1. Enqueues UI update events via _poll_incoming() (no COM)
        2. Processes VBA command files via _poll_cmd_queue() (file I/O only)

        The main thread consumes the UI event queue and performs all COM operations.
        This is Solution A: queue-based architecture to avoid RPC_E_WRONG_THREAD.
        """
        try:
            interval = max(0.05, UI_POLL_INTERVAL_MS / 1000.0)
            while not self._stop_event.is_set():
                self._poll_incoming()
                self._poll_cmd_queue()
                time.sleep(interval)
        except Exception as exc:
            logger.error(f"[POLL] Poll loop error: {exc}", exc_info=True)

    def _poll_incoming(self, ui_manager: UIManager | None = None) -> None:
        """Enqueue UI update events from cached WebSocket state.

        WebSocket callbacks run in the asyncio/WebSocket thread where Excel COM
        is not initialised. They only update Python-side caches. This method
        runs on the daemon polling thread and enqueues UI update events for the
        main thread to consume and execute (Solution A: queue-based architecture).

        Args:
            ui_manager: Unused (kept for compatibility). Events are enqueued, not executed.
        """
        try:
            # --- Layout rebuild triggered by _on_initial_sync -----------------
            if self._layout_dirty and self._layout_instruments:
                self._layout_dirty = False
                self.ui_event_queue.put({
                    "type": "setup_layout",
                    "instruments": self._layout_instruments.copy()
                })

            # --- A': First batch → snapshot (connection, game, order_book) ----
            # These are high-frequency state values; writing to a shared dict
            # means the main thread always reads the latest value, never stale
            # queue entries. Atomic dict replacement is safe under CPython's GIL.
            self._ui_snapshot = {
                "connection_status": {
                    "connected": self._is_connected,
                    "user_id": self._user_id,
                    "username": self._username,
                },
                "game_status": {
                    "state": self.game_state,
                    "remaining_seconds": self.remaining_seconds,
                },
                "order_books": self.order_books.copy() if self.order_books else {},
            }

            # --- My open orders -----------------------------------------------
            self.ui_event_queue.put({
                "type": "my_orders",
                "orders": self.my_orders.copy()
            })

            # --- Portfolio ----------------------------------------------------
            self.ui_event_queue.put({
                "type": "portfolio",
                "portfolio": self.portfolio.copy()
            })

            # --- Recent trades ------------------------------------------------
            self.ui_event_queue.put({
                "type": "recent_trades",
                "trades": self.recent_trades.copy()
            })

            # --- Game event log -----------------------------------------------
            if self.game_events:
                self.ui_event_queue.put({
                    "type": "game_events",
                    "events": self.game_events.copy()
                })

            # --- Bot status ---------------------------------------------------
            if self.bot_runner:
                self.ui_event_queue.put({
                    "type": "bot_status",
                    "is_running": self.bot_runner.is_running,
                    "log": self.bot_runner.get_log(5)
                })

            # --- Game result (show once then clear) ---------------------------
            if self._game_result is not None:
                result = self._game_result
                self._game_result = None
                self.ui_event_queue.put({
                    "type": "game_result",
                    "result": result.copy()
                })

            # --- UI refresh actions -------------------------------------------
            self.ui_event_queue.put({
                "type": "refresh_input_emphasis"
            })

            self.ui_event_queue.put({
                "type": "handle_action_clicks_fallback"
            })

        except Exception as exc:
            logger.error(f"[POLL] Error enqueuing UI events: {exc}", exc_info=True)

    def _consume_ui_events(self) -> None:
        """Drain UI event queue and perform Excel COM operations.

        Called from main thread only. Processes all pending events from the
        queue populated by _poll_incoming() running on the daemon thread.
        This is the Solution A architecture: all COM calls happen here.
        """
        ui_mgr = self.ui_manager
        if ui_mgr is None:
            return

        # --- D': Urgent flags — state transitions render in next 100ms cycle --
        # Set by WS callbacks (_on_game_event) to bypass snapshot lag.
        if self._urgent_ui_flags.pop("game_status", False):
            try:
                ui_mgr.update_game_status(self.game_state, self.remaining_seconds)
            except Exception as exc:
                logger.error(f"[UI] Urgent game_status render error: {exc}", exc_info=True)

        # --- A': Render snapshot (connection, game_status, order_book) --------
        snapshot = self._ui_snapshot
        if snapshot:
            try:
                cs = snapshot.get("connection_status", {})
                if cs:
                    ui_mgr.update_connection_status(
                        cs["connected"], cs["user_id"], cs["username"]
                    )

                gs = snapshot.get("game_status", {})
                if gs:
                    ui_mgr.update_game_status(gs["state"], gs["remaining_seconds"])

                books = snapshot.get("order_books", {})
                if books:
                    try:
                        instr = str(ui_mgr.sheet.range("B5").value or "").strip()
                    except Exception:
                        instr = ""
                    book = books.get(instr) or next(iter(books.values()), None)
                    if book:
                        ui_mgr.update_order_book(book)
            except Exception as exc:
                logger.error(f"[UI] Snapshot render error: {exc}", exc_info=True)

        # --- Queue: my_orders, portfolio, recent_trades, game_events, etc. ----
        processed = 0
        while processed < 50:  # Limit per cycle to avoid blocking
            try:
                event = self.ui_event_queue.get_nowait()
            except queue.Empty:
                break

            try:
                event_type = event.get("type")
                ui_mgr = self.ui_manager
                if ui_mgr is None:
                    continue

                if event_type == "setup_layout":
                    ui_mgr.setup_layout(instruments=event["instruments"])
                    # setup_layout clears the sheet, so immediately restore status
                    ui_mgr.update_connection_status(
                        self._is_connected, self._user_id, self._username
                    )

                elif event_type == "my_orders":
                    ui_mgr.update_my_orders(event["orders"])

                elif event_type == "portfolio":
                    ui_mgr.update_portfolio(event["portfolio"])

                elif event_type == "recent_trades":
                    ui_mgr.update_recent_trades(event["trades"])

                elif event_type == "game_events":
                    ui_mgr.update_events(event["events"])

                elif event_type == "bot_status":
                    ui_mgr.update_bot_status(
                        event["is_running"],
                        event["log"]
                    )

                elif event_type == "game_result":
                    ui_mgr.show_results(event["result"])

                elif event_type == "refresh_input_emphasis":
                    ui_mgr.refresh_input_emphasis()

                elif event_type == "handle_action_clicks_fallback":
                    self._handle_action_clicks_fallback()

                elif event_type == "notice":
                    ui_mgr.show_notice(event["message"], is_error=event["is_error"])

                else:
                    logger.warning(f"[UI] Unknown event type: {event_type}")

            except Exception as exc:
                logger.error(f"[UI] Error processing event {event.get('type')}: {exc}", exc_info=True)

            processed += 1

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
                logger.info("[CMD_QUEUE] Detected command file: %s", cmd_file.name)
                text = cmd_file.read_text(encoding="utf-8")
                cmd_file.unlink()  # delete before processing to avoid double-fire on error
                data = json.loads(text)
                logger.info("[CMD_QUEUE] Parsed command: %s", data)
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

        logger.info("[VBA_CMD] Dispatching cmd=%r params=%s", cmd, params)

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
            # Enqueue UI update instead of direct COM call
            self.ui_event_queue.put({
                "type": "connection_status",
                "connected": True,
                "user_id": self._user_id,
                "username": username
            })
            if self.api.initial_sync_payload:
                self._on_initial_sync(self.api.initial_sync_payload)
            self.bot_runner = BotRunner(self.api)
        except Exception:
            self._is_connected = False
            self._user_id = None
            # Enqueue UI update instead of direct COM call
            self.ui_event_queue.put({
                "type": "connection_status",
                "connected": False,
                "user_id": None,
                "username": username
            })
            raise

    def do_submit_order(
        self, symbol: str, side: str, order_type: str, price: int | None, quantity: int
    ) -> None:
        """Send a limit or market order to the exchange."""
        if self.api is None:
            logger.warning("[SUBMIT] api is None — not connected, order dropped")
            return
        logger.info("[SUBMIT] Calling api: symbol=%s side=%s type=%s price=%s qty=%s", symbol, side, order_type, price, quantity)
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
        if symbol:
            self.order_books[symbol] = payload

    def _on_order_update(self, payload: dict) -> None:
        # Cache only — _poll_incoming pushes to Excel.
        order_id = payload.get("order_id")
        status = payload.get("status", "")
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
        self.recent_trades.insert(0, payload)
        self.recent_trades = self.recent_trades[:20]

    def _on_game_event(self, payload: dict) -> None:
        # Cache only.
        import logging
        logger = logging.getLogger("mmg.terminal")
        logger.info(f"[TERMINAL] _on_game_event called: {payload}")

        self.game_events.insert(0, payload)
        self.game_events = self.game_events[:20]

        # ===== DIAGNOSTIC: Check payload structure =====
        logger.info(f"[TERMINAL] Payload keys: {list(payload.keys())}")
        logger.info(f"[TERMINAL] Payload game_state field: {payload.get('game_state', 'NOT_PRESENT')}")
        # ===============================================

        # Update game_state based on event_type
        event_type = payload.get("event_type", "")
        logger.info(f"[TERMINAL] event_type={event_type}, current game_state={self.game_state}")

        if event_type == "GAME_START":
            self.game_state = "RUNNING"
        elif event_type == "GAME_PAUSE":
            self.game_state = "PAUSED"
        elif event_type == "GAME_RESUME":
            self.game_state = "RUNNING"
        elif event_type == "GAME_END":
            self.game_state = "ENDED"

        # D': Signal main thread to render game_status immediately (bypass snapshot lag)
        if event_type in ("GAME_START", "GAME_PAUSE", "GAME_RESUME", "GAME_END"):
            self._urgent_ui_flags["game_status"] = True

        logger.info(f"[TERMINAL] Updated game_state to: {self.game_state}")

        # Update remaining_seconds if provided
        if "remaining_seconds" in payload:
            self.remaining_seconds = float(payload.get("remaining_seconds", self.remaining_seconds))
            logger.info(f"[TERMINAL] Updated remaining_seconds to: {self.remaining_seconds}")

    def _on_portfolio_update(self, payload: dict) -> None:
        # Cache only — _poll_incoming pushes to Excel.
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
        self.ui_event_queue.put({
            "type": "notice",
            "message": message,
            "is_error": error
        })
