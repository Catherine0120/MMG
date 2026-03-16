"""OrderBook: per-instrument sorted bid/ask book.

Data structure:
    bids: SortedDict[int, deque[Order]]  — price levels sorted ascending;
          iterate with reversed() to get highest-first (best bid).
    asks: SortedDict[int, deque[Order]]  — price levels sorted ascending;
          iterate forward for lowest-first (best ask).
    orders_by_id: dict[int, Order]       — O(1) lookup for cancel.

Each price level holds a deque of Orders in FIFO arrival order.
Empty price levels are removed immediately.
"""

from __future__ import annotations

from collections import deque
from sortedcontainers import SortedDict

from common.enums import OrderSide
from exchange.order import Order


class OrderBook:
    """Full-depth order book for a single instrument."""

    def __init__(self, symbol: str) -> None:
        self.symbol = symbol
        self.bids: SortedDict[int, deque[Order]] = SortedDict()  # ascending by price
        self.asks: SortedDict[int, deque[Order]] = SortedDict()  # ascending by price
        self.orders_by_id: dict[int, Order] = {}

    # ------------------------------------------------------------------
    # Mutators
    # ------------------------------------------------------------------

    def add_order(self, order: Order) -> None:
        """Insert a resting order into the book at its price level.

        Logic:
            1. Determine side (bid or ask) based on order.side.
            2. If the price level doesn't exist, create a new deque.
            3. Append the order to the deque (FIFO).
            4. Register in orders_by_id for fast cancel lookup.

        Args:
            order: A resting order (must have remaining_quantity > 0).
        """
        if order.price is None or order.remaining_quantity <= 0:
            return
        side_levels = self.bids if order.side == OrderSide.BUY else self.asks
        level = side_levels.setdefault(order.price, deque())
        level.append(order)
        self.orders_by_id[order.order_id] = order

    def remove_order(self, order_id: int) -> Order | None:
        """Remove an order by ID from the book.

        Used for: cancellation, full fill cleanup.

        Logic:
            1. Look up order in orders_by_id. If not found, return None.
            2. Determine side and price level.
            3. Remove from the deque at that price level.
            4. If deque becomes empty, remove the price level from SortedDict.
            5. Remove from orders_by_id.
            6. Return the removed order.

        Returns:
            The removed Order, or None if order_id not found.
        """
        order = self.orders_by_id.pop(order_id, None)
        if order is None or order.price is None:
            return None

        side_levels = self.bids if order.side == OrderSide.BUY else self.asks
        level = side_levels.get(order.price)
        if level is None:
            return None

        for idx, candidate in enumerate(level):
            if candidate.order_id == order_id:
                del level[idx]
                break

        if not level:
            del side_levels[order.price]
        return order

    # ------------------------------------------------------------------
    # Queries
    # ------------------------------------------------------------------

    def get_best_bid(self) -> tuple[int, Order] | None:
        """Return (price, first_order) at the highest bid level.

        Logic:
            - bids is ascending → peekitem(-1) gives highest price.
            - Return (price, first order in that deque).
            - Return None if bids is empty.
        """
        if not self.bids:
            return None
        price, level = self.bids.peekitem(-1)
        if not level:
            return None
        return price, level[0]

    def get_best_ask(self) -> tuple[int, Order] | None:
        """Return (price, first_order) at the lowest ask level.

        Logic:
            - asks is ascending → peekitem(0) gives lowest price.
            - Return (price, first order in that deque).
            - Return None if asks is empty.
        """
        if not self.asks:
            return None
        price, level = self.asks.peekitem(0)
        if not level:
            return None
        return price, level[0]

    def get_best_bid_price(self) -> int | None:
        """Best bid price or None."""
        result = self.get_best_bid()
        return result[0] if result else None

    def get_best_ask_price(self) -> int | None:
        """Best ask price or None."""
        result = self.get_best_ask()
        return result[0] if result else None

    def get_mid_price(self) -> float | None:
        """Mid-price = (best_bid + best_ask) / 2, or None if either side empty."""
        bb = self.get_best_bid_price()
        ba = self.get_best_ask_price()
        if bb is not None and ba is not None:
            return (bb + ba) / 2.0
        return None

    # ------------------------------------------------------------------
    # Snapshot for broadcasting
    # ------------------------------------------------------------------

    def get_snapshot(self, anonymous: bool = True) -> dict:
        """Return the full book as a serializable dict for ORDER_BOOK_UPDATE.

        Output format:
        {
            "symbol": "STOCK_A",
            "bids": [
                {"price": 101, "total_quantity": 15,
                 "orders": [{"order_id": 7, "quantity": 10, "username": ...}, ...]},
                ...
            ],
            "asks": [...],
            "best_bid": 101 | null,
            "best_ask": 102 | null,
        }

        Logic:
            1. Iterate bids in DESCENDING price order → list of price-level dicts.
            2. Iterate asks in ASCENDING price order → list of price-level dicts.
            3. For each price level, list individual orders (with optional user info).
            4. If anonymous=True, omit user_id/username from individual orders.

        Args:
            anonymous: Whether to hide user identity in the snapshot.
        """
        def _build_level(price: int, orders: deque[Order]) -> dict:
            order_rows = []
            total_qty = 0
            for o in orders:
                rem = o.remaining_quantity
                if rem <= 0:
                    continue
                row = {
                    "order_id": o.order_id,
                    "quantity": rem,
                }
                if not anonymous:
                    row["user_id"] = o.user_id
                order_rows.append(row)
                total_qty += rem
            return {
                "price": price,
                "total_quantity": total_qty,
                "orders": order_rows,
            }

        bids = [_build_level(price, self.bids[price]) for price in reversed(self.bids)]
        asks = [_build_level(price, self.asks[price]) for price in self.asks]
        return {
            "symbol": self.symbol,
            "bids": bids,
            "asks": asks,
            "best_bid": self.get_best_bid_price(),
            "best_ask": self.get_best_ask_price(),
        }

    # ------------------------------------------------------------------
    # Helpers
    # ------------------------------------------------------------------

    def get_all_orders_for_user(self, user_id: int) -> list[Order]:
        """Return all resting orders belonging to a given user.

        Used for: cancel-all, portfolio display, state sync.

        Logic:
            - Iterate orders_by_id values.
            - Filter by user_id.
        """
        return [o for o in self.orders_by_id.values() if o.user_id == user_id]

    def __len__(self) -> int:
        """Total number of resting orders in the book."""
        return len(self.orders_by_id)
