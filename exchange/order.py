"""Order data model.

An Order represents a user's intent to buy or sell a quantity of an instrument
at a given price (limit) or at the best available price (market).

Lifecycle: OPEN → PARTIALLY_FILLED → FILLED  (or CANCELLED / REJECTED at any stage)
"""

from __future__ import annotations

from dataclasses import dataclass, field
from common.enums import OrderSide, OrderType, OrderStatus


@dataclass
class Order:
    """A single order in the system.

    Fields assigned by the server on creation:
        order_id    — auto-incrementing int, also serves as FIFO sequence number
        timestamp   — server-assigned time.time()

    Fields provided by the user:
        user_id, symbol, side, order_type, price, quantity
    """

    order_id: int
    user_id: int                    # Server-assigned numeric user ID
    symbol: str                     # Instrument symbol
    side: OrderSide
    order_type: OrderType
    price: int | None               # Limit price; None for MARKET orders
    quantity: int                    # Original requested quantity
    filled_quantity: int = 0
    status: OrderStatus = OrderStatus.OPEN
    timestamp: float = 0.0

    @property
    def remaining_quantity(self) -> int:
        return self.quantity - self.filled_quantity

    @property
    def is_active(self) -> bool:
        """True if the order can still participate in matching."""
        return self.status in (OrderStatus.OPEN, OrderStatus.PARTIALLY_FILLED)

    def to_dict(self, username: str | None = None) -> dict:
        """Serialize to dict for protocol messages.

        Args:
            username: If provided, included as display name alongside user_id.
        """
        d = {
            "order_id": self.order_id,
            "user_id": self.user_id,
            "symbol": self.symbol,
            "side": self.side.value,
            "order_type": self.order_type.value,
            "price": self.price,
            "quantity": self.quantity,
            "filled_quantity": self.filled_quantity,
            "remaining_quantity": self.remaining_quantity,
            "status": self.status.value,
            "timestamp": self.timestamp,
        }
        if username is not None:
            d["username"] = username
        return d
