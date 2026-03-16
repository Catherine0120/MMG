"""Button click handlers for the Excel trading terminal.

Each handler is a module-level function that xlwings macros can call.
The handlers read input from Excel cells, invoke the appropriate
ExcelTerminal method, and let the polling loop handle UI updates.

These functions are registered as xlwings RunPython callbacks when
buttons are created in UIManager.setup_layout().
"""

from __future__ import annotations

import logging
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from excel_ui.terminal import ExcelTerminal

logger = logging.getLogger("mmg.handlers")

# Global reference to the active terminal instance.
# Set by ExcelTerminal.launch() so handlers can access it.
_terminal: ExcelTerminal | None = None


def set_terminal(terminal: ExcelTerminal) -> None:
    """Register the active terminal instance for handler access."""
    global _terminal
    _terminal = terminal


# ------------------------------------------------------------------
# Button handlers
# ------------------------------------------------------------------

def on_connect_click() -> None:
    """Handler for the Connect button.

    Logic:
        1. Read host, port, username from UI (via ui_manager.read_connection_inputs()).
        2. Call terminal.do_connect(host, port, username).
        3. Errors are caught and displayed in the status cell.
    """
    if _terminal is None or _terminal.ui_manager is None:
        return
    try:
        host, port, username = _terminal.ui_manager.read_connection_inputs()
        if not username:
            _terminal.ui_manager.show_notice("Username is required.", is_error=True)
            return
        _terminal.do_connect(host, port, username)
        _terminal.ui_manager.show_notice("Connected. Waiting for market data sync.")
    except Exception as exc:
        _terminal.ui_manager.show_notice(f"Connect failed: {exc}", is_error=True)
        logger.exception("Connect click failed: %s", exc)


def on_submit_order_click() -> None:
    """Handler for the Submit Order button.

    Logic:
        1. Read symbol, side, type, price, qty from UI (via ui_manager.read_order_inputs()).
        2. Basic client-side validation (non-empty fields, numeric values).
        3. Call terminal.do_submit_order(symbol, side, type, price, qty).
    """
    if _terminal is None or _terminal.ui_manager is None:
        return
    try:
        order = _terminal.ui_manager.read_order_inputs()
        if not order["symbol"]:
            _terminal.ui_manager.show_notice("Symbol is required.", is_error=True)
            return
        if order["side"] not in {"BUY", "SELL"}:
            _terminal.ui_manager.show_notice("Side must be BUY or SELL.", is_error=True)
            return
        if order["order_type"] not in {"LIMIT", "MARKET"}:
            _terminal.ui_manager.show_notice("Order type must be LIMIT or MARKET.", is_error=True)
            return
        if order["quantity"] <= 0:
            _terminal.ui_manager.show_notice("Quantity must be a positive integer.", is_error=True)
            return
        if order["order_type"] == "LIMIT" and (order["price"] is None or order["price"] <= 0):
            _terminal.ui_manager.show_notice("LIMIT order requires a positive Price.", is_error=True)
            return
        _terminal.do_submit_order(
            symbol=order["symbol"],
            side=order["side"],
            order_type=order["order_type"],
            price=order["price"],
            quantity=order["quantity"],
        )
        _terminal.ui_manager.show_notice("Order submitted.")
    except Exception as exc:
        _terminal.ui_manager.show_notice(f"Submit failed: {exc}", is_error=True)
        logger.exception("Submit click failed: %s", exc)


def on_cancel_order_click(order_id: int) -> None:
    """Handler for a per-row Cancel button.

    Logic:
        1. Call terminal.do_cancel_order(order_id).
    """
    if _terminal is None:
        return
    _terminal.do_cancel_order(int(order_id))
    if _terminal.ui_manager is not None:
        _terminal.ui_manager.show_notice(f"Cancel request sent for order_id={order_id}.")


def on_cancel_all_click() -> None:
    """Handler for the Cancel All button.

    Logic:
        1. Call terminal.do_cancel_all().
    """
    if _terminal is None:
        return
    _terminal.do_cancel_all()
    if _terminal.ui_manager is not None:
        _terminal.ui_manager.show_notice("Cancel-all request sent.")


def on_start_bot_click() -> None:
    """Handler for the Start Bot button.

    Logic:
        1. Read script path from UI (via ui_manager.read_bot_script_path()).
        2. Validate file exists.
        3. Call terminal.do_start_bot(script_path).
    """
    if _terminal is None or _terminal.ui_manager is None:
        return
    script_path = _terminal.ui_manager.read_bot_script_path()
    if not script_path:
        _terminal.ui_manager.show_notice("Please provide bot script path.", is_error=True)
        return
    _terminal.do_start_bot(script_path)
    _terminal.ui_manager.show_notice("Bot start requested.")


def on_stop_bot_click() -> None:
    """Handler for the Stop Bot button.

    Logic:
        1. Call terminal.do_stop_bot().
    """
    if _terminal is None:
        return
    _terminal.do_stop_bot()
    if _terminal.ui_manager is not None:
        _terminal.ui_manager.show_notice("Bot stop requested.")
