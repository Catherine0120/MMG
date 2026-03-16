"""Trade data model.

A Trade is the record of a matched execution between a buyer and a seller.
Created by the MatchingEngine when an incoming order crosses a resting order.
Trade price is always the resting order's price.
"""

from __future__ import annotations

from dataclasses import dataclass
from common.enums import OrderSide


@dataclass
class Trade:
    """A single executed trade."""

    trade_id: int                   # Server-assigned auto-incrementing
    symbol: str
    price: int                      # Execution price (resting order's price)
    quantity: int
    buyer_id: int                   # user_id of buyer
    seller_id: int                  # user_id of seller
    buyer_order_id: int
    seller_order_id: int
    aggressor_side: OrderSide       # Side of the incoming (aggressive) order
    timestamp: float

    def to_dict(
        self,
        buyer_name: str | None = None,
        seller_name: str | None = None,
        anonymous: bool = False,
    ) -> dict:
        """Serialize to dict for protocol messages.

        Args:
            buyer_name: Display name for buyer (if available).
            seller_name: Display name for seller (if available).
            anonymous: If True, omit user identity fields entirely.
        """
        d = {
            "trade_id": self.trade_id,
            "symbol": self.symbol,
            "price": self.price,
            "quantity": self.quantity,
            "aggressor_side": self.aggressor_side.value,
            "timestamp": self.timestamp,
        }
        if not anonymous:
            d["buyer_id"] = self.buyer_id
            d["seller_id"] = self.seller_id
            if buyer_name:
                d["buyer_name"] = buyer_name
            if seller_name:
                d["seller_name"] = seller_name
        return d
