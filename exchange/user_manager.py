"""UserManager: tracks all user state — cash, positions, open orders, PnL.

Central authority for:
    - User registration (username → user_id assignment)
    - Order validation (cash, position limits, price/qty rules)
    - Trade application (update cash & positions for both parties)
    - Settlement (compute final PnL at fair values)
"""

from __future__ import annotations

from dataclasses import dataclass, field

from common.enums import OrderSide, OrderType
from common.models import MarketConfig, PositionInfo
from exchange.order import Order
from exchange.trade import Trade


@dataclass
class UserState:
    """Complete state for a single user."""

    user_id: int
    username: str
    cash: int                                           # Current liquid cash
    positions: dict[str, PositionInfo] = field(default_factory=dict)
    open_orders: dict[int, Order] = field(default_factory=dict)  # order_id → Order
    trades: list[Trade] = field(default_factory=list)
    realized_pnl: int = 0
    is_admin: bool = False

    @property
    def reserved_cash(self) -> int:
        """Cash committed to open buy limit orders.

        Logic: sum(order.price * order.remaining_quantity)
               for all open buy limit orders.
        """
        total = 0
        for order in self.open_orders.values():
            if (
                order.side == OrderSide.BUY
                and order.order_type == OrderType.LIMIT
                and order.price is not None
                and order.is_active
            ):
                total += order.price * order.remaining_quantity
        return total

    @property
    def available_cash(self) -> int:
        """Cash available for new buy orders = cash - reserved_cash."""
        return self.cash - self.reserved_cash

    def get_position(self, symbol: str) -> PositionInfo:
        """Get position for a symbol, creating a zero entry if absent."""
        if symbol not in self.positions:
            self.positions[symbol] = PositionInfo()
        return self.positions[symbol]

    def to_portfolio_dict(self, reference_prices: dict[str, float | None] = None) -> dict:
        """Serialize portfolio for PORTFOLIO_UPDATE message.

        Args:
            reference_prices: {symbol: price} for unrealized PnL calculation.
                Uses last_trade_price or mid_price.

        Output:
            {cash, available_cash, positions: {symbol: {quantity, avg_cost, unrealized_pnl}},
             realized_pnl, total_pnl}
        """
        reference_prices = reference_prices or {}
        positions_out: dict[str, dict] = {}
        total_unrealized = 0.0
        for symbol, pos in self.positions.items():
            ref = reference_prices.get(symbol)
            unrealized = None
            if ref is not None and pos.quantity != 0:
                unrealized = (float(ref) - pos.avg_cost) * pos.quantity
                total_unrealized += unrealized
            elif pos.quantity == 0:
                unrealized = 0.0
            positions_out[symbol] = {
                "quantity": pos.quantity,
                "avg_cost": round(pos.avg_cost, 6),
                "unrealized_pnl": None if unrealized is None else round(unrealized, 6),
            }
        total_pnl = float(self.realized_pnl) + total_unrealized
        return {
            "user_id": self.user_id,
            "username": self.username,
            "cash": self.cash,
            "available_cash": self.available_cash,
            "positions": positions_out,
            "realized_pnl": self.realized_pnl,
            "total_unrealized_pnl": round(total_unrealized, 6),
            "total_pnl": round(total_pnl, 6),
        }


class UserManager:
    """Manages all user state for the game."""

    def __init__(self, config: MarketConfig) -> None:
        self.config = config
        self.users: dict[int, UserState] = {}              # user_id → UserState
        self.username_to_id: dict[str, int] = {}           # username → user_id
        self._next_user_id: int = 1

    # ------------------------------------------------------------------
    # User registration
    # ------------------------------------------------------------------

    def register_user(self, username: str) -> UserState:
        """Register a new user or return existing if username already connected.

        Logic:
            1. If username already registered, return existing UserState.
            2. Otherwise: assign next user_id, create UserState with
               initial_capital, empty positions for each instrument.
            3. Store in users dict and username_to_id mapping.

        Args:
            username: User-chosen display name.

        Returns:
            The UserState for this user.

        Raises:
            ValueError: If username is the admin_username (admin can't trade).
        """
        if username == self.config.admin_username:
            raise ValueError(f"'{username}' is reserved for admin")
        if username in self.username_to_id:
            return self.users[self.username_to_id[username]]

        user_id = self._next_user_id
        self._next_user_id += 1
        positions = {inst.symbol: PositionInfo() for inst in self.config.instruments}
        user = UserState(
            user_id=user_id,
            username=username,
            cash=self.config.initial_capital,
            positions=positions,
        )
        self.users[user_id] = user
        self.username_to_id[username] = user_id
        return user

    def register_admin(self, username: str) -> UserState:
        """Register the admin user (no trading capabilities).

        Logic:
            - user_id = 0 (reserved for admin)
            - cash = 0, no positions
            - is_admin = True
        """
        if username in self.username_to_id:
            return self.users[self.username_to_id[username]]
        admin = UserState(
            user_id=0,
            username=username,
            cash=0,
            positions={},
            is_admin=True,
        )
        self.users[0] = admin
        self.username_to_id[username] = 0
        return admin

    def get_user(self, user_id: int) -> UserState | None:
        return self.users.get(user_id)

    def get_user_by_name(self, username: str) -> UserState | None:
        uid = self.username_to_id.get(username)
        return self.users.get(uid) if uid is not None else None

    def get_username(self, user_id: int) -> str:
        """Look up username by user_id."""
        user = self.users.get(user_id)
        return user.username if user else f"User#{user_id}"

    # ------------------------------------------------------------------
    # Order validation
    # ------------------------------------------------------------------

    def validate_order(self, user_id: int, order: Order) -> tuple[bool, str]:
        """Validate an order against all game rules.

        Checks (in order):
            1. User exists and is not admin.
            2. Symbol exists in config.instruments.
            3. price > 0, price % tick_size == 0, min_price <= price <= max_price
               (skip price checks for MARKET orders).
            4. quantity > 0, quantity % lot_size == 0, quantity <= order_size_limit.
            5. Position limit: abs(current_position + order_delta) <= position_limit.
               order_delta = +qty for BUY, -qty for SELL.
            6. Cash check (BUY only):
               - LIMIT: available_cash >= price * quantity
               - MARKET: available_cash > 0

        Args:
            user_id: The user submitting the order.
            order: The order to validate.

        Returns:
            (True, "OK") if valid, or (False, "reason string") if invalid.
        """
        user = self.users.get(user_id)
        if user is None:
            return False, "Unknown user"
        if user.is_admin:
            return False, "Admin cannot trade"

        symbols = {inst.symbol for inst in self.config.instruments}
        if order.symbol not in symbols:
            return False, f"Unknown symbol: {order.symbol}"

        qty = order.quantity
        if qty <= 0 or qty % self.config.lot_size != 0:
            return False, "Invalid quantity"
        if qty > self.config.order_size_limit:
            return False, "Order too large"

        if order.order_type == OrderType.LIMIT:
            if order.price is None:
                return False, "Limit order requires price"
            if order.price <= 0 or order.price % self.config.tick_size != 0:
                return False, "Invalid price"
            if not (self.config.min_price <= order.price <= self.config.max_price):
                return False, "Price out of range"

        pos = user.get_position(order.symbol)
        delta = qty if order.side == OrderSide.BUY else -qty
        if abs(pos.quantity + delta) > self.config.position_limit:
            return False, "Would exceed position limit"

        if order.side == OrderSide.BUY:
            if order.order_type == OrderType.LIMIT:
                assert order.price is not None
                if user.available_cash < order.price * qty:
                    return False, "Insufficient cash"
            elif user.available_cash <= 0:
                return False, "No cash available"
        return True, "OK"

    # ------------------------------------------------------------------
    # Trade application
    # ------------------------------------------------------------------

    def apply_trade(self, trade: Trade) -> None:
        """Update both buyer's and seller's state after a trade.

        Logic for buyer:
            1. cash -= trade.price * trade.quantity
            2. If buyer was short (closing buy):
                 closed_qty = min(trade.quantity, abs(old_short_position))
                 realized_pnl += (avg_cost - trade.price) * closed_qty
                 Reduce total_cost proportionally for closed portion.
                 Remaining trade qty (if any) opens new long position.
               Else (opening/adding to long):
                 total_cost += trade.price * trade.quantity
            3. position.quantity += trade.quantity

        Logic for seller: symmetric (cash increases, position decreases).

        Also: append trade to both users' trade lists.
        """
        buyer = self.users.get(trade.buyer_id)
        seller = self.users.get(trade.seller_id)
        if buyer is None or seller is None:
            return

        notional = trade.price * trade.quantity
        buyer.cash -= notional
        seller.cash += notional

        self._apply_position_change(buyer, trade.symbol, +trade.quantity, trade.price)
        self._apply_position_change(seller, trade.symbol, -trade.quantity, trade.price)

        buyer.trades.append(trade)
        seller.trades.append(trade)

    # ------------------------------------------------------------------
    # Open order tracking
    # ------------------------------------------------------------------

    def add_open_order(self, user_id: int, order: Order) -> None:
        """Track a resting order in the user's open_orders dict."""
        user = self.users.get(user_id)
        if user is None:
            return
        user.open_orders[order.order_id] = order

    def remove_open_order(self, user_id: int, order_id: int) -> None:
        """Remove an order from the user's open_orders (after fill or cancel)."""
        user = self.users.get(user_id)
        if user is None:
            return
        user.open_orders.pop(order_id, None)

    # ------------------------------------------------------------------
    # Settlement
    # ------------------------------------------------------------------

    def settle(self) -> list[dict]:
        """Compute final PnL and rankings for all non-admin users.

        Logic:
            For each user:
                final_pnl = (cash + Σ(position_i.quantity * fair_value_i)) - initial_capital
            Sort by final_pnl descending → assign ranks 1, 2, 3...

        Returns:
            List of dicts: [{user_id, username, rank, final_pnl, cash, positions}, ...]
        """
        fair_value_by_symbol = {inst.symbol: inst.fair_value for inst in self.config.instruments}
        results: list[dict] = []
        for user in self.users.values():
            if user.is_admin:
                continue
            mtm = 0
            positions_out: dict[str, int] = {}
            for symbol, pos in user.positions.items():
                positions_out[symbol] = pos.quantity
                fv = fair_value_by_symbol.get(symbol, 0)
                mtm += pos.quantity * fv
            final_pnl = (user.cash + mtm) - self.config.initial_capital
            results.append(
                {
                    "user_id": user.user_id,
                    "username": user.username,
                    "final_pnl": final_pnl,
                    "cash": user.cash,
                    "positions": positions_out,
                    "realized_pnl": user.realized_pnl,
                }
            )

        results.sort(key=lambda r: r["final_pnl"], reverse=True)
        for idx, row in enumerate(results, start=1):
            row["rank"] = idx
        return results

    # ------------------------------------------------------------------
    # Queries
    # ------------------------------------------------------------------

    def get_portfolio(
        self, user_id: int, reference_prices: dict[str, float | None] = None
    ) -> dict:
        """Build portfolio dict for a single user (for PORTFOLIO_UPDATE)."""
        user = self.users.get(user_id)
        if user is None:
            return {}
        return user.to_portfolio_dict(reference_prices=reference_prices)

    def get_all_status(self) -> dict:
        """Full status of all users — for admin monitoring.

        Returns:
            {users: [{user_id, username, cash, positions, open_order_count, realized_pnl}, ...]}
        """
        users_out = []
        for user in self.users.values():
            positions = {symbol: pos.to_dict() for symbol, pos in user.positions.items()}
            users_out.append(
                {
                    "user_id": user.user_id,
                    "username": user.username,
                    "cash": user.cash,
                    "available_cash": user.available_cash,
                    "positions": positions,
                    "open_order_count": len(user.open_orders),
                    "realized_pnl": user.realized_pnl,
                    "is_admin": user.is_admin,
                }
            )
        users_out.sort(key=lambda u: u["user_id"])
        return {"users": users_out}

    def _apply_position_change(self, user: UserState, symbol: str, delta_qty: int, price: int) -> None:
        """Apply a signed trade quantity to user position at execution price."""
        if delta_qty == 0:
            return
        pos = user.get_position(symbol)
        old_qty = pos.quantity
        old_total = pos.total_cost

        if old_qty == 0:
            pos.quantity = delta_qty
            pos.total_cost = abs(delta_qty) * price
            return

        if old_qty > 0 and delta_qty > 0:
            pos.quantity = old_qty + delta_qty
            pos.total_cost = old_total + (delta_qty * price)
            return
        if old_qty < 0 and delta_qty < 0:
            pos.quantity = old_qty + delta_qty
            pos.total_cost = old_total + (abs(delta_qty) * price)
            return

        close_qty = min(abs(old_qty), abs(delta_qty))
        avg = old_total / abs(old_qty) if old_qty != 0 else 0.0

        if old_qty > 0 and delta_qty < 0:
            user.realized_pnl += int(round((price - avg) * close_qty))
        elif old_qty < 0 and delta_qty > 0:
            user.realized_pnl += int(round((avg - price) * close_qty))

        remaining_old = abs(old_qty) - close_qty
        remain_cost = avg * remaining_old
        open_new = abs(delta_qty) - close_qty

        if open_new == 0:
            new_qty = old_qty + delta_qty
            pos.quantity = new_qty
            pos.total_cost = int(round(remain_cost)) if new_qty != 0 else 0
            return

        new_qty = old_qty + delta_qty
        pos.quantity = new_qty
        pos.total_cost = int(round(open_new * price))
