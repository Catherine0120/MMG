"""TradingAPI: high-level synchronous API for bot developers and Excel handlers.

Wraps ClientConnector to provide simple blocking calls like:
    result = api.submit_limit_order("STOCK_A", "BUY", price=100, quantity=10)

Internally, each blocking call:
    1. Builds the protocol message with a unique request_id.
    2. Sends it via connector.send().
    3. Waits for a response with the matching request_id (using an Event).
    4. Returns the response payload dict.

Also supports registering callbacks for asynchronous server pushes
(ORDER_UPDATE, ORDER_BOOK_UPDATE, TRADE, GAME_EVENT, etc.).
"""

from __future__ import annotations

import threading
import time
from typing import Callable, Any

from common.protocol import MessageType
from client.connector import ClientConnector


class TradingAPI:
    """High-level synchronous trading API."""

    def __init__(self) -> None:
        self.connector: ClientConnector | None = None
        self.user_id: int | None = None
        self.username: str | None = None

        # Pending request-response correlation: request_id → (Event, result_holder)
        self._pending: dict[str, tuple[threading.Event, list]] = {}

        # Callback registry for async push messages
        self._callbacks: dict[MessageType, list[Callable]] = {}

        # Background poller thread (drains incoming_queue, routes messages)
        self._poller_thread: threading.Thread | None = None
        self._poller_stop = threading.Event()
        self.initial_sync_payload: dict | None = None
        self._last_error: str | None = None

    # ------------------------------------------------------------------
    # Connection
    # ------------------------------------------------------------------

    def connect(self, host: str, port: int, username: str) -> dict:
        """Connect to the exchange server.

        Logic:
            1. Create ClientConnector(host, port, username).
            2. connector.start()  — launches background WS thread.
            3. Start _poller_loop thread — polls incoming_queue, routes messages.
            4. Wait for CONNECT_ACK (blocking, with timeout).
            5. Extract user_id from response.
            6. Return the CONNECT_ACK payload.
        """
        self.connector = ClientConnector(host, port, username)
        self.username = username
        self.connector.start()

        self._poller_stop.clear()
        self._poller_thread = threading.Thread(target=self._poller_loop, daemon=True, name="mmg-api-poller")
        self._poller_thread.start()

        deadline = time.time() + 8.0
        while time.time() < deadline:
            if self._last_error:
                raise ConnectionError(self._last_error)
            if self.user_id is not None:
                break
            time.sleep(0.05)
        if self.user_id is None:
            raise TimeoutError("CONNECT_ACK timeout")
        return {"user_id": self.user_id, "username": self.username}

    def disconnect(self) -> None:
        """Disconnect from the server, stop all background threads.

        Logic:
            1. Stop the poller thread.
            2. connector.stop().
            3. Reset state.
        """
        self._poller_stop.set()
        if self._poller_thread and self._poller_thread.is_alive():
            self._poller_thread.join(timeout=2.0)
        if self.connector is not None:
            self.connector.stop()
        self.connector = None
        self.user_id = None
        self.username = None
        self._pending.clear()

    @property
    def is_connected(self) -> bool:
        return self.connector is not None and self.connector.connected

    # ------------------------------------------------------------------
    # Trading operations (blocking request-response)
    # ------------------------------------------------------------------

    def submit_limit_order(
        self, symbol: str, side: str, price: int, quantity: int
    ) -> dict:
        """Submit a limit order and wait for ORDER_ACK.

        Args:
            symbol: Instrument symbol (e.g. "STOCK_A").
            side: "BUY" or "SELL".
            price: Limit price (positive int).
            quantity: Order quantity (positive int).

        Returns:
            ORDER_ACK payload: {order_id, status, message}
        """
        response = self._send_and_wait(
            MessageType.SUBMIT_ORDER,
            {
                "symbol": symbol,
                "side": side,
                "order_type": "LIMIT",
                "price": int(price),
                "quantity": int(quantity),
            },
        )
        return response.get("payload", response)

    def submit_market_order(self, symbol: str, side: str, quantity: int) -> dict:
        """Submit a market order and wait for ORDER_ACK.

        Same as submit_limit_order but order_type=MARKET, no price.
        """
        response = self._send_and_wait(
            MessageType.SUBMIT_ORDER,
            {
                "symbol": symbol,
                "side": side,
                "order_type": "MARKET",
                "quantity": int(quantity),
            },
        )
        return response.get("payload", response)

    def cancel_order(self, order_id: int) -> dict:
        """Cancel an open order and wait for CANCEL_ACK.

        Returns:
            CANCEL_ACK payload: {order_id, status, message}
        """
        response = self._send_and_wait(MessageType.CANCEL_ORDER, {"order_id": int(order_id)})
        return response.get("payload", response)

    def cancel_all(self, symbol: str | None = None) -> dict:
        """Cancel all open orders (optionally for one symbol).

        Returns:
            CANCEL_ACK payload with count of cancelled orders.
        """
        payload = {"symbol": symbol} if symbol else {}
        response = self._send_and_wait(MessageType.CANCEL_ALL, payload)
        return response.get("payload", response)

    # ------------------------------------------------------------------
    # Market data (request-response)
    # ------------------------------------------------------------------

    def get_order_book(self, symbol: str) -> dict:
        """Request and return the full order book snapshot."""
        response = self._send_and_wait(MessageType.GET_ORDER_BOOK, {"symbol": symbol})
        return response.get("payload", response)

    def get_my_orders(self) -> list[dict]:
        """Request and return list of user's open orders."""
        response = self._send_and_wait(MessageType.GET_MY_ORDERS, {})
        payload = response.get("payload", response)
        return payload.get("orders", [])

    def get_portfolio(self) -> dict:
        """Request and return the user's portfolio."""
        response = self._send_and_wait(MessageType.GET_PORTFOLIO, {})
        return response.get("payload", response)

    # ------------------------------------------------------------------
    # Callback registration for async pushes
    # ------------------------------------------------------------------

    def on_trade(self, callback: Callable[[dict], None]) -> None:
        """Register a callback for TRADE messages."""
        self._register_callback(MessageType.TRADE, callback)

    def on_order_book_update(self, callback: Callable[[dict], None]) -> None:
        """Register a callback for ORDER_BOOK_UPDATE messages."""
        self._register_callback(MessageType.ORDER_BOOK_UPDATE, callback)

    def on_order_update(self, callback: Callable[[dict], None]) -> None:
        """Register a callback for ORDER_UPDATE messages."""
        self._register_callback(MessageType.ORDER_UPDATE, callback)

    def on_game_event(self, callback: Callable[[dict], None]) -> None:
        """Register a callback for GAME_EVENT messages."""
        self._register_callback(MessageType.GAME_EVENT, callback)

    def on_game_result(self, callback: Callable[[dict], None]) -> None:
        """Register a callback for GAME_RESULT messages."""
        self._register_callback(MessageType.GAME_RESULT, callback)

    def on_initial_sync(self, callback: Callable[[dict], None]) -> None:
        """Register a callback for INITIAL_SYNC messages."""
        self._register_callback(MessageType.INITIAL_SYNC, callback)

    def on_portfolio_update(self, callback: Callable[[dict], None]) -> None:
        """Register a callback for PORTFOLIO_UPDATE messages."""
        self._register_callback(MessageType.PORTFOLIO_UPDATE, callback)

    # ------------------------------------------------------------------
    # Internal: message routing
    # ------------------------------------------------------------------

    def _poller_loop(self) -> None:
        """Background thread: poll connector.incoming_queue, route messages.

        Logic:
            while not stopped:
                msgs = connector.poll()   # drain queue
                for msg in msgs:
                    if msg has request_id matching a pending request:
                        fulfill the pending Event with this response
                    else:
                        invoke registered callbacks for this message type
                sleep briefly (50ms) to avoid busy-waiting
        """
        import logging
        logger = logging.getLogger("mmg.client")

        while not self._poller_stop.is_set():
            if self.connector is None:
                time.sleep(0.05)
                continue
            msgs = self.connector.poll()
            for msg in msgs:
                req_id = msg.get("request_id")
                if req_id and req_id in self._pending:
                    event, holder = self._pending[req_id]
                    holder.append(msg)
                    event.set()
                    continue

                msg_type_raw = msg.get("type")
                if msg_type_raw == MessageType.CONNECT_ACK.value:
                    payload = msg.get("payload", {})
                    self.user_id = payload.get("user_id")
                elif msg_type_raw == MessageType.ERROR.value:
                    payload = msg.get("payload", {})
                    self._last_error = str(payload.get("message", "Unknown connection error"))

                try:
                    msg_type = MessageType(msg_type_raw)
                except Exception:
                    continue
                if msg_type == MessageType.INITIAL_SYNC:
                    self.initial_sync_payload = msg.get("payload", {})

                callbacks = self._callbacks.get(msg_type, [])
                logger.info(f"[API] Routing {msg_type_raw} to {len(callbacks)} callbacks")
                for callback in callbacks:
                    try:
                        callback(msg.get("payload", {}))
                    except Exception as e:
                        logger.error(f"[API] Callback error for {msg_type_raw}: {e}")
            time.sleep(0.05)

    def _send_and_wait(self, msg_type: MessageType, payload: dict, timeout: float = 5.0) -> dict:
        """Send a request and block until the matching response arrives.

        Logic:
            1. Generate request_id.
            2. Build message with request_id.
            3. Create Event + result holder, store in _pending[request_id].
            4. connector.send(message).
            5. event.wait(timeout).
            6. If timed out: raise TimeoutError.
            7. Return the result.
        """
        if self.connector is None:
            raise RuntimeError("Not connected")
        request_id = f"req-{int(time.time() * 1000)}-{len(self._pending)}"
        event = threading.Event()
        holder: list[dict] = []
        self._pending[request_id] = (event, holder)
        try:
            import logging as _logging
            _logging.getLogger("mmg.client").info("[API] _send_and_wait: type=%s req_id=%s", msg_type.value, request_id)
            self.connector.send({"type": msg_type.value, "payload": payload, "request_id": request_id, "timestamp": time.time()})
            if not event.wait(timeout=timeout):
                raise TimeoutError(f"Timeout waiting for {msg_type.value}")
            return holder[0]
        finally:
            self._pending.pop(request_id, None)

    def _register_callback(self, msg_type: MessageType, callback: Callable) -> None:
        """Register a callback for a specific message type."""
        if msg_type not in self._callbacks:
            self._callbacks[msg_type] = []
        self._callbacks[msg_type].append(callback)
