"""ExchangeServer: top-level orchestrator.

Owns all server-side state and coordinates:
    - WebSocket server (accept connections, receive/send messages)
    - Message routing (dispatch to appropriate handler)
    - Order lifecycle (validate → match → apply → broadcast)
    - Game lifecycle (delegate to GameController)
    - Broadcasting (order book updates, trades, portfolio, game events)
"""

from __future__ import annotations

import asyncio
import logging
import time
from typing import Any

from websockets.exceptions import ConnectionClosed
from websockets.asyncio.server import serve

from common.enums import OrderSide, OrderType, OrderStatus, GameState
from common.models import MarketConfig
from common.protocol import MessageType, build_message, parse_message
from common.config import TIMER_BROADCAST_INTERVAL_S, WS_MAX_MESSAGE_SIZE, WS_PING_INTERVAL, WS_PING_TIMEOUT

from exchange.order import Order
from exchange.market import Market
from exchange.user_manager import UserManager
from exchange.game_controller import GameController
from exchange.event_logger import EventLogger

logger = logging.getLogger("mmg.exchange")


class ExchangeServer:
    """Central exchange server managing all game state."""

    def __init__(self, config: MarketConfig) -> None:
        self.config = config

        # --- Core components ---
        self.markets: dict[str, Market] = {
            inst.symbol: Market(inst) for inst in config.instruments
        }
        self.user_manager = UserManager(config)
        self.game_controller = GameController(
            config=config,
            on_game_end=self._on_game_end,
            on_timer_tick=self._on_timer_tick,
        )
        self.event_logger = EventLogger()

        # --- Connection state ---
        # Multiple WebSocket connections per user (for bot support)
        self.connections: dict[int, list[Any]] = {}
        self.ws_to_user_id: dict[Any, int] = {}

        # --- ID counters ---
        self._next_order_id: int = 1

    # ==================================================================
    # Server lifecycle
    # ==================================================================

    async def start(self) -> None:
        """Start the WebSocket server and block until shutdown.

        Logic:
            1. Log startup info (host, port, instruments).
            2. Start websockets.serve() on config.host:config.port.
            3. await server.wait_closed() (blocks forever).
        """
        logger.info(
            "Starting exchange server at ws://%s:%s instruments=%s",
            self.config.host,
            self.config.port,
            [inst.symbol for inst in self.config.instruments],
        )
        async with serve(
            self._handle_connection,
            self.config.host,
            self.config.port,
            max_size=WS_MAX_MESSAGE_SIZE,
            ping_interval=WS_PING_INTERVAL,
            ping_timeout=WS_PING_TIMEOUT,
        ) as server:
            await server.wait_closed()

    # ==================================================================
    # Connection handling
    # ==================================================================

    async def _handle_connection(self, websocket: Any) -> None:
        """Per-connection handler: runs for the lifetime of one WebSocket.

        Logic:
            1. Wait for first message (must be CONNECT).
            2. Register user (or admin) via user_manager.
            3. Store websocket in self.connections.
            4. Send CONNECT_ACK with game info.
            5. Send initial state sync (order books, portfolio, game state).
            6. Enter message loop:
                 while connected:
                     raw = await websocket.recv()
                     parse and dispatch to _process_message()
            7. On disconnect: clean up connection from self.connections.
        """
        user_id: int | None = None
        try:
            raw = await websocket.recv()
            msg_type, payload, _, request_id = parse_message(raw)
            if msg_type != MessageType.CONNECT:
                await websocket.send(
                    build_message(
                        MessageType.ERROR,
                        {"code": "CONNECT_REQUIRED", "message": "First message must be CONNECT"},
                        request_id=request_id,
                    )
                )
                return

            username = str(payload.get("username", "")).strip()
            if not username:
                await websocket.send(
                    build_message(
                        MessageType.ERROR,
                        {"code": "INVALID_USERNAME", "message": "Username is required"},
                        request_id=request_id,
                    )
                )
                return

            if username == self.config.admin_username:
                user = self.user_manager.register_admin(username)
            else:
                existing = self.user_manager.get_user_by_name(username)
                if existing is not None and existing.is_admin:
                    await websocket.send(
                        build_message(
                            MessageType.ERROR,
                            {"code": "USERNAME_TAKEN", "message": "Username already taken"},
                            request_id=request_id,
                        )
                    )
                    return
                user = self.user_manager.register_user(username)

            user_id = user.user_id
            self.connections.setdefault(user_id, []).append(websocket)
            self.ws_to_user_id[websocket] = user_id

            ack_payload = {
                "status": "OK",
                "user_id": user.user_id,
                "username": user.username,
                "game_state": self.game_controller.state.value,
                "instruments": [{"symbol": i.symbol, "description": i.description} for i in self.config.instruments],
                "config": self.config.public_dict(),
            }
            await websocket.send(build_message(MessageType.CONNECT_ACK, ack_payload, request_id=request_id))
            await self._send_initial_sync(user_id)

            async for raw in websocket:
                try:
                    msg_type, payload, _, request_id = parse_message(raw)
                except Exception as exc:
                    await websocket.send(
                        build_message(
                            MessageType.ERROR,
                            {"code": "INVALID_MESSAGE", "message": str(exc)},
                        )
                    )
                    continue
                await self._process_message(user_id, msg_type, payload, request_id)
        except ConnectionClosed:
            pass
        finally:
            if websocket in self.ws_to_user_id:
                uid = self.ws_to_user_id.pop(websocket)
                user_sockets = self.connections.get(uid, [])
                if websocket in user_sockets:
                    user_sockets.remove(websocket)
                if not user_sockets:
                    self.connections.pop(uid, None)

    async def _send_initial_sync(self, user_id: int) -> None:
        """Send full state snapshot to a newly connected (or reconnected) user.

        Logic:
            1. Send ORDER_BOOK_UPDATE for each instrument.
            2. Send PORTFOLIO_UPDATE for this user.
            3. Send GAME_EVENT with current game state and remaining time.
            4. Send user's open orders list.
            5. Send recent global trades.
        """
        payload = self._build_initial_sync_payload(user_id)
        await self._send_to_user(user_id, build_message(MessageType.INITIAL_SYNC, payload))

    # ==================================================================
    # Message routing
    # ==================================================================

    async def _process_message(
        self, user_id: int, msg_type: MessageType, payload: dict, request_id: str | None
    ) -> None:
        """Route a parsed message to the appropriate handler.

        Logic:
            match msg_type:
                SUBMIT_ORDER → _handle_submit_order
                CANCEL_ORDER → _handle_cancel_order
                CANCEL_ALL   → _handle_cancel_all
                GET_ORDER_BOOK → _handle_get_order_book
                GET_MY_ORDERS  → _handle_get_my_orders
                GET_PORTFOLIO  → _handle_get_portfolio
                ADMIN_*        → _handle_admin_*(verify admin first)
                else           → send ERROR(unknown message type)
        """
        if msg_type == MessageType.SUBMIT_ORDER:
            await self._handle_submit_order(user_id, payload, request_id)
        elif msg_type == MessageType.CANCEL_ORDER:
            await self._handle_cancel_order(user_id, payload, request_id)
        elif msg_type == MessageType.CANCEL_ALL:
            await self._handle_cancel_all(user_id, payload, request_id)
        elif msg_type == MessageType.GET_ORDER_BOOK:
            await self._handle_get_order_book(user_id, payload, request_id)
        elif msg_type == MessageType.GET_MY_ORDERS:
            await self._handle_get_my_orders(user_id, payload, request_id)
        elif msg_type == MessageType.GET_PORTFOLIO:
            await self._handle_get_portfolio(user_id, payload, request_id)
        elif msg_type == MessageType.ADMIN_START_GAME:
            await self._handle_admin_start(user_id, request_id)
        elif msg_type == MessageType.ADMIN_PAUSE_GAME:
            await self._handle_admin_pause(user_id, request_id)
        elif msg_type == MessageType.ADMIN_RESUME_GAME:
            await self._handle_admin_resume(user_id, request_id)
        elif msg_type == MessageType.ADMIN_STOP_GAME:
            await self._handle_admin_stop(user_id, request_id)
        elif msg_type == MessageType.ADMIN_INJECT_EVENT:
            await self._handle_admin_inject_event(user_id, payload, request_id)
        elif msg_type == MessageType.ADMIN_GET_STATUS:
            await self._handle_admin_get_status(user_id, request_id)
        else:
            await self._send_to_user(
                user_id,
                build_message(
                    MessageType.ERROR,
                    {"code": "UNKNOWN_MESSAGE", "message": f"Unsupported message: {msg_type.value}"},
                    request_id=request_id,
                ),
            )

    # ==================================================================
    # Order handlers
    # ==================================================================

    async def _handle_submit_order(
        self, user_id: int, payload: dict, request_id: str | None
    ) -> None:
        """Handle SUBMIT_ORDER message.

        Full flow:
            1. Parse payload → build Order object (assign order_id, timestamp).
            2. user_manager.validate_order() → if invalid, send ORDER_ACK(REJECTED).
            3. market.submit_order(order) → get list of trades.
            4. For each trade:
                a. user_manager.apply_trade(trade)
                b. event_logger.log_trade()
                c. Send ORDER_UPDATE to both buyer and seller.
                d. Send PORTFOLIO_UPDATE to both buyer and seller.
                e. For fully filled resting orders: remove from user open_orders.
            5. If order has remaining qty (resting):
                a. user_manager.add_open_order(user_id, order)
            6. Send ORDER_ACK to submitter.
            7. Broadcast ORDER_BOOK_UPDATE for the instrument.
            8. Broadcast TRADE to all users.
            9. event_logger.log_order(order)
        """
        logger.info("[SERVER] _handle_submit_order: user_id=%s payload=%s", user_id, payload)
        if self.game_controller.state != GameState.RUNNING:
            logger.info("[SERVER] SUBMIT_ORDER rejected: game not running (state=%s) user_id=%s", self.game_controller.state, user_id)
            await self._send_to_user(
                user_id,
                build_message(
                    MessageType.ORDER_ACK,
                    {"order_id": None, "status": OrderStatus.REJECTED.value, "message": "Game is not running"},
                    request_id=request_id,
                ),
            )
            return

        try:
            symbol = str(payload["symbol"])
            side = OrderSide(str(payload["side"]))
            order_type = OrderType(str(payload["order_type"]))
            quantity = int(payload["quantity"])
            price = payload.get("price")
            price = int(price) if price is not None else None
        except Exception as exc:
            await self._send_to_user(
                user_id,
                build_message(
                    MessageType.ORDER_ACK,
                    {"order_id": None, "status": OrderStatus.REJECTED.value, "message": f"Invalid payload: {exc}"},
                    request_id=request_id,
                ),
            )
            return

        if symbol not in self.markets:
            await self._send_to_user(
                user_id,
                build_message(
                    MessageType.ORDER_ACK,
                    {"order_id": None, "status": OrderStatus.REJECTED.value, "message": "Unknown symbol"},
                    request_id=request_id,
                ),
            )
            return

        order = Order(
            order_id=self._assign_order_id(),
            user_id=user_id,
            symbol=symbol,
            side=side,
            order_type=order_type,
            price=price,
            quantity=quantity,
            timestamp=time.time(),
        )

        ok, reason = self.user_manager.validate_order(user_id, order)
        if not ok:
            logger.info("[SERVER] Order validation FAILED: user_id=%s reason=%s", user_id, reason)
            order.status = OrderStatus.REJECTED
            await self._send_to_user(
                user_id,
                build_message(
                    MessageType.ORDER_ACK,
                    {"order_id": None, "status": OrderStatus.REJECTED.value, "message": reason},
                    request_id=request_id,
                ),
            )
            return

        market = self.markets[symbol]
        trades = market.submit_order(order)
        logger.info("[SERVER] Order accepted: order_id=%s symbol=%s side=%s price=%s qty=%s trades=%d", order.order_id, symbol, side, price, quantity, len(trades))

        for trade in trades:
            self.user_manager.apply_trade(trade)
            self.event_logger.log_trade(trade.to_dict())

            for uid, oid in ((trade.buyer_id, trade.buyer_order_id), (trade.seller_id, trade.seller_order_id)):
                user = self.user_manager.get_user(uid)
                if user is not None:
                    open_order = user.open_orders.get(oid)
                    if open_order is not None and not open_order.is_active:
                        self.user_manager.remove_open_order(uid, oid)

            buyer = self.user_manager.get_user(trade.buyer_id)
            seller = self.user_manager.get_user(trade.seller_id)
            if buyer:
                await self._send_to_user(
                    trade.buyer_id,
                    build_message(
                        MessageType.ORDER_UPDATE,
                        {
                            "order_id": trade.buyer_order_id,
                            "status": (
                                buyer.open_orders.get(trade.buyer_order_id).status.value
                                if buyer.open_orders.get(trade.buyer_order_id)
                                else OrderStatus.FILLED.value
                            ),
                        },
                    ),
                )
            if seller:
                await self._send_to_user(
                    trade.seller_id,
                    build_message(
                        MessageType.ORDER_UPDATE,
                        {
                            "order_id": trade.seller_order_id,
                            "status": (
                                seller.open_orders.get(trade.seller_order_id).status.value
                                if seller.open_orders.get(trade.seller_order_id)
                                else OrderStatus.FILLED.value
                            ),
                        },
                    ),
                )
            await self._send_portfolio_update(trade.buyer_id)
            await self._send_portfolio_update(trade.seller_id)

            trade_payload = trade.to_dict(
                buyer_name=self.user_manager.get_username(trade.buyer_id),
                seller_name=self.user_manager.get_username(trade.seller_id),
                anonymous=self.config.anonymous_orderbook,
            )
            await self._broadcast_to_all(build_message(MessageType.TRADE, trade_payload))

        if order.is_active:
            self.user_manager.add_open_order(user_id, order)
        else:
            self.user_manager.remove_open_order(user_id, order.order_id)

        self.event_logger.log_order(order.to_dict(username=self.user_manager.get_username(user_id)))
        await self._send_to_user(
            user_id,
            build_message(
                MessageType.ORDER_ACK,
                {"order_id": order.order_id, "status": order.status.value, "message": "OK"},
                request_id=request_id,
            ),
        )
        await self._broadcast_order_book(symbol)

    async def _handle_cancel_order(
        self, user_id: int, payload: dict, request_id: str | None
    ) -> None:
        """Handle CANCEL_ORDER message.

        Logic:
            1. Extract order_id from payload.
            2. Determine which market the order belongs to (look up via user open_orders).
            3. market.cancel_order(order_id, user_id) → cancelled Order or None.
            4. If cancelled:
                a. user_manager.remove_open_order(user_id, order_id)
                b. event_logger.log_cancel()
                c. Send CANCEL_ACK(success) + PORTFOLIO_UPDATE to user.
                d. Broadcast ORDER_BOOK_UPDATE for the instrument.
            5. If not found: send CANCEL_ACK(failed, "Order not found").
        """
        order_id = payload.get("order_id")
        if order_id is None:
            await self._send_to_user(
                user_id,
                build_message(
                    MessageType.CANCEL_ACK,
                    {"order_id": None, "status": "FAILED", "message": "order_id required"},
                    request_id=request_id,
                ),
            )
            return
        order_id = int(order_id)
        user = self.user_manager.get_user(user_id)
        if user is None:
            return
        order = user.open_orders.get(order_id)
        if order is None:
            await self._send_to_user(
                user_id,
                build_message(
                    MessageType.CANCEL_ACK,
                    {"order_id": order_id, "status": "FAILED", "message": "Order not found"},
                    request_id=request_id,
                ),
            )
            return
        market = self.markets[order.symbol]
        cancelled = market.cancel_order(order_id, user_id)
        if cancelled is None:
            await self._send_to_user(
                user_id,
                build_message(
                    MessageType.CANCEL_ACK,
                    {"order_id": order_id, "status": "FAILED", "message": "Cancel failed"},
                    request_id=request_id,
                ),
            )
            return
        self.user_manager.remove_open_order(user_id, order_id)
        self.event_logger.log_cancel(cancelled.to_dict(username=self.user_manager.get_username(user_id)))
        await self._send_to_user(
            user_id,
            build_message(
                MessageType.CANCEL_ACK,
                {"order_id": order_id, "status": "CANCELLED", "message": "OK"},
                request_id=request_id,
            ),
        )
        await self._send_portfolio_update(user_id)
        await self._broadcast_order_book(order.symbol)

    async def _handle_cancel_all(
        self, user_id: int, payload: dict, request_id: str | None
    ) -> None:
        """Handle CANCEL_ALL message.

        Logic:
            1. Optional: extract symbol from payload (cancel for one instrument or all).
            2. For each relevant market: market.cancel_all_user_orders(user_id).
            3. Remove all cancelled orders from user_manager.open_orders.
            4. Log each cancellation.
            5. Send CANCEL_ACK with count of cancelled orders.
            6. Send PORTFOLIO_UPDATE.
            7. Broadcast ORDER_BOOK_UPDATE for affected instruments.
        """
        symbol = payload.get("symbol")
        affected: set[str] = set()
        total_cancelled = 0

        markets = [self.markets[symbol]] if symbol else list(self.markets.values())
        for market in markets:
            cancelled_orders = market.cancel_all_user_orders(user_id)
            for order in cancelled_orders:
                self.user_manager.remove_open_order(user_id, order.order_id)
                self.event_logger.log_cancel(order.to_dict(username=self.user_manager.get_username(user_id)))
            if cancelled_orders:
                affected.add(market.symbol)
            total_cancelled += len(cancelled_orders)

        await self._send_to_user(
            user_id,
            build_message(
                MessageType.CANCEL_ACK,
                {"order_id": None, "status": "OK", "message": f"Cancelled {total_cancelled} orders"},
                request_id=request_id,
            ),
        )
        await self._send_portfolio_update(user_id)
        for sym in affected:
            await self._broadcast_order_book(sym)

    # ==================================================================
    # Query handlers
    # ==================================================================

    async def _handle_get_order_book(
        self, user_id: int, payload: dict, request_id: str | None
    ) -> None:
        """Handle GET_ORDER_BOOK: send ORDER_BOOK_UPDATE for requested symbol."""
        symbol = str(payload.get("symbol", ""))
        market = self.markets.get(symbol)
        if market is None:
            await self._send_to_user(
                user_id,
                build_message(
                    MessageType.ERROR,
                    {"code": "UNKNOWN_SYMBOL", "message": f"Unknown symbol: {symbol}"},
                    request_id=request_id,
                ),
            )
            return
        snapshot = market.get_order_book_snapshot(anonymous=self.config.anonymous_orderbook)
        await self._send_to_user(user_id, build_message(MessageType.ORDER_BOOK_UPDATE, snapshot, request_id=request_id))

    async def _handle_get_my_orders(
        self, user_id: int, payload: dict, request_id: str | None
    ) -> None:
        """Handle GET_MY_ORDERS: send list of user's open orders."""
        user = self.user_manager.get_user(user_id)
        orders = []
        if user is not None:
            orders = [o.to_dict(username=user.username) for o in user.open_orders.values()]
        await self._send_to_user(
            user_id,
            build_message(MessageType.GET_MY_ORDERS, {"orders": orders}, request_id=request_id),
        )

    async def _handle_get_portfolio(
        self, user_id: int, payload: dict, request_id: str | None
    ) -> None:
        """Handle GET_PORTFOLIO: send PORTFOLIO_UPDATE to the requesting user."""
        portfolio = self.user_manager.get_portfolio(user_id, self._get_reference_prices())
        await self._send_to_user(
            user_id,
            build_message(MessageType.PORTFOLIO_UPDATE, portfolio, request_id=request_id),
        )

    # ==================================================================
    # Admin handlers
    # ==================================================================

    async def _handle_admin_start(self, user_id: int, request_id: str | None) -> None:
        """Start the game. Only callable by admin.

        Logic:
            1. game_controller.start_game()
            2. event_logger.log_event("GAME_START")
            3. Broadcast GAME_EVENT(GAME_START) to all users.
        """
        if not self._is_admin(user_id):
            await self._send_to_user(
                user_id,
                build_message(MessageType.ERROR, {"code": "FORBIDDEN", "message": "Admin only"}, request_id=request_id),
            )
            return
        await self.game_controller.start_game()
        self.event_logger.log_event("GAME_START", "Game started")
        await self._broadcast_to_all(
            build_message(
                MessageType.GAME_EVENT,
                {"event_type": "GAME_START", "message": "Game started", "remaining_seconds": self.game_controller.remaining_seconds},
            )
        )
        await self._send_to_user(user_id, build_message(MessageType.ADMIN_START_GAME, {"status": "OK"}, request_id=request_id))

    async def _handle_admin_pause(self, user_id: int, request_id: str | None) -> None:
        """Pause the game."""
        if not self._is_admin(user_id):
            await self._send_to_user(
                user_id,
                build_message(MessageType.ERROR, {"code": "FORBIDDEN", "message": "Admin only"}, request_id=request_id),
            )
            return
        await self.game_controller.pause_game()
        self.event_logger.log_event("GAME_PAUSE", "Game paused")
        await self._broadcast_to_all(
            build_message(MessageType.GAME_EVENT, {"event_type": "GAME_PAUSE", "message": "Game paused"})
        )
        await self._send_to_user(user_id, build_message(MessageType.ADMIN_PAUSE_GAME, {"status": "OK"}, request_id=request_id))

    async def _handle_admin_resume(self, user_id: int, request_id: str | None) -> None:
        """Resume the game."""
        if not self._is_admin(user_id):
            await self._send_to_user(
                user_id,
                build_message(MessageType.ERROR, {"code": "FORBIDDEN", "message": "Admin only"}, request_id=request_id),
            )
            return
        await self.game_controller.resume_game()
        self.event_logger.log_event("GAME_RESUME", "Game resumed")
        await self._broadcast_to_all(
            build_message(MessageType.GAME_EVENT, {"event_type": "GAME_RESUME", "message": "Game resumed"})
        )
        await self._send_to_user(user_id, build_message(MessageType.ADMIN_RESUME_GAME, {"status": "OK"}, request_id=request_id))

    async def _handle_admin_stop(self, user_id: int, request_id: str | None) -> None:
        """Force stop the game → trigger settlement."""
        if not self._is_admin(user_id):
            await self._send_to_user(
                user_id,
                build_message(MessageType.ERROR, {"code": "FORBIDDEN", "message": "Admin only"}, request_id=request_id),
            )
            return
        await self.game_controller.stop_game()
        await self._send_to_user(user_id, build_message(MessageType.ADMIN_STOP_GAME, {"status": "OK"}, request_id=request_id))

    async def _handle_admin_inject_event(
        self, user_id: int, payload: dict, request_id: str | None
    ) -> None:
        """Broadcast a news/event message to all users.

        Logic:
            1. Extract message text from payload.
            2. event_logger.log_event("NEWS", message)
            3. Broadcast GAME_EVENT(NEWS, message) to all users.
        """
        if not self._is_admin(user_id):
            await self._send_to_user(
                user_id,
                build_message(MessageType.ERROR, {"code": "FORBIDDEN", "message": "Admin only"}, request_id=request_id),
            )
            return
        message = str(payload.get("message", "")).strip()
        if not message:
            await self._send_to_user(
                user_id,
                build_message(
                    MessageType.ADMIN_INJECT_EVENT,
                    {"status": "FAILED", "message": "message is required"},
                    request_id=request_id,
                ),
            )
            return
        self.event_logger.log_event("NEWS", message, data=payload.get("data") if isinstance(payload.get("data"), dict) else None)
        await self._broadcast_to_all(
            build_message(
                MessageType.GAME_EVENT,
                {"event_type": "NEWS", "message": message, "remaining_seconds": self.game_controller.remaining_seconds},
            )
        )
        await self._send_to_user(user_id, build_message(MessageType.ADMIN_INJECT_EVENT, {"status": "OK"}, request_id=request_id))

    async def _handle_admin_get_status(
        self, user_id: int, request_id: str | None
    ) -> None:
        """Send full system status to admin.

        Logic: gather user_manager.get_all_status(), all order book snapshots,
               game state, event log → send as one large response.
        """
        if not self._is_admin(user_id):
            await self._send_to_user(
                user_id,
                build_message(MessageType.ERROR, {"code": "FORBIDDEN", "message": "Admin only"}, request_id=request_id),
            )
            return
        payload = {
            "game_state": self.game_controller.state.value,
            "remaining_seconds": self.game_controller.remaining_seconds,
            "users": self.user_manager.get_all_status(),
            "markets": {
                symbol: market.get_order_book_snapshot(anonymous=self.config.anonymous_orderbook)
                for symbol, market in self.markets.items()
            },
            "recent_events": self.event_logger.get_recent(200),
        }
        await self._send_to_user(user_id, build_message(MessageType.ADMIN_GET_STATUS, payload, request_id=request_id))

    # ==================================================================
    # Game lifecycle callbacks
    # ==================================================================

    async def _on_game_end(self) -> None:
        """Called by GameController when the game ends (timer or admin stop).

        Logic:
            1. Cancel all open orders across all markets.
            2. Remove all open orders from user_manager.
            3. user_manager.settle() → rankings.
            4. Broadcast GAME_RESULT to all users (personalized: each user sees their rank).
            5. event_logger.log_event("GAME_END", results_summary).
        """
        for market in self.markets.values():
            cancelled = market.cancel_all_orders()
            for order in cancelled:
                self.user_manager.remove_open_order(order.user_id, order.order_id)
                self.event_logger.log_cancel(order.to_dict(username=self.user_manager.get_username(order.user_id)))

        rankings = self.user_manager.settle()
        settlement_prices = {inst.symbol: inst.fair_value for inst in self.config.instruments}
        for row in rankings:
            payload = {
                "settlement_prices": settlement_prices,
                "rankings": rankings,
                "your_final_pnl": row["final_pnl"],
                "your_rank": row["rank"],
            }
            await self._send_to_user(row["user_id"], build_message(MessageType.GAME_RESULT, payload))

        await self._broadcast_to_all(
            build_message(
                MessageType.GAME_EVENT,
                {"event_type": "GAME_END", "message": "Game ended", "remaining_seconds": 0},
            )
        )
        self.event_logger.log_event("GAME_END", "Game ended", {"rankings_count": len(rankings)})

    async def _on_timer_tick(self, remaining: float) -> None:
        """Called every second by GameController during RUNNING state.

        Logic: broadcast GAME_EVENT(TIMER_UPDATE, remaining_seconds) to all.
        """
        if self.game_controller.state != GameState.RUNNING:
            return
        await self._broadcast_to_all(
            build_message(
                MessageType.GAME_EVENT,
                {
                    "event_type": "TIMER_UPDATE",
                    "message": "Timer update",
                    "remaining_seconds": max(0.0, remaining),
                },
            )
        )
        await asyncio.sleep(TIMER_BROADCAST_INTERVAL_S - 1.0 if TIMER_BROADCAST_INTERVAL_S > 1.0 else 0.0)

    # ==================================================================
    # Broadcasting utilities
    # ==================================================================

    async def _broadcast_to_all(self, message: str) -> None:
        """Send a message string to every connected WebSocket.

        Logic: iterate all connections, send to each. Catch and log send errors.
        """
        coros = []
        for sockets in self.connections.values():
            for ws in list(sockets):
                coros.append(ws.send(message))
        if coros:
            results = await asyncio.gather(*coros, return_exceptions=True)
            for result in results:
                if isinstance(result, Exception):
                    logger.warning("Broadcast send failed: %s", result)

    async def _broadcast_order_book(self, symbol: str) -> None:
        """Build and broadcast ORDER_BOOK_UPDATE for one instrument.

        Logic:
            1. market.get_order_book_snapshot(anonymous=config.anonymous_orderbook)
            2. build_message(ORDER_BOOK_UPDATE, snapshot)
            3. _broadcast_to_all(msg)
        """
        market = self.markets[symbol]
        snapshot = market.get_order_book_snapshot(anonymous=self.config.anonymous_orderbook)
        await self._broadcast_to_all(build_message(MessageType.ORDER_BOOK_UPDATE, snapshot))

    async def _send_to_user(self, user_id: int, message: str) -> None:
        """Send a message to all WebSocket connections of a specific user.

        Logic: look up connections[user_id], send to each.
        """
        coros = [ws.send(message) for ws in list(self.connections.get(user_id, []))]
        if not coros:
            return
        results = await asyncio.gather(*coros, return_exceptions=True)
        for result in results:
            if isinstance(result, Exception):
                logger.warning("Send to user %s failed: %s", user_id, result)

    async def _send_portfolio_update(self, user_id: int) -> None:
        """Build and send PORTFOLIO_UPDATE to one user.

        Logic:
            1. Gather reference_prices from each market (last_trade_price or mid_price).
            2. user_manager.get_portfolio(user_id, reference_prices)
            3. build_message(PORTFOLIO_UPDATE, portfolio)
            4. _send_to_user(user_id, msg)
        """
        portfolio = self.user_manager.get_portfolio(user_id, self._get_reference_prices())
        if not portfolio:
            return
        await self._send_to_user(user_id, build_message(MessageType.PORTFOLIO_UPDATE, portfolio))

    # ==================================================================
    # Helpers
    # ==================================================================

    def _assign_order_id(self) -> int:
        """Return the next order_id and increment the counter."""
        oid = self._next_order_id
        self._next_order_id += 1
        return oid

    def _is_admin(self, user_id: int) -> bool:
        """Check if a user_id corresponds to the admin."""
        user = self.user_manager.get_user(user_id)
        return user is not None and user.is_admin

    def _get_reference_prices(self) -> dict[str, float | None]:
        """Get reference prices for unrealized PnL calculation.

        Priority per instrument: last_trade_price > mid_price > None
        """
        prices: dict[str, float | None] = {}
        for symbol, market in self.markets.items():
            if market.last_trade_price is not None:
                prices[symbol] = float(market.last_trade_price)
            else:
                prices[symbol] = market.order_book.get_mid_price()
        return prices

    def _build_initial_sync_payload(self, user_id: int) -> dict:
        """Build INITIAL_SYNC payload for a user."""
        order_books = {
            symbol: market.get_order_book_snapshot(anonymous=self.config.anonymous_orderbook)
            for symbol, market in self.markets.items()
        }
        portfolio = self.user_manager.get_portfolio(user_id, self._get_reference_prices())
        user = self.user_manager.get_user(user_id)
        open_orders = []
        if user is not None:
            open_orders = [o.to_dict(username=user.username) for o in user.open_orders.values()]
        recent = self.event_logger.get_trades()[-20:]
        market_summaries = {symbol: market.get_summary() for symbol, market in self.markets.items()}
        return {
            "order_books": order_books,
            "portfolio": portfolio,
            "open_orders": open_orders,
            "recent_trades": recent,
            "market_summaries": market_summaries,
            "game_state": self.game_controller.state.value,
            "remaining_seconds": self.game_controller.remaining_seconds,
        }
