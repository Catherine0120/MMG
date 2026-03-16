"""Market: per-instrument container binding OrderBook + MatchingEngine.

Each Market instance manages one tradeable instrument. The ExchangeServer
creates one Market per instrument defined in MarketConfig.

Also tracks per-instrument statistics: last trade price, volume, high/low.
"""

from __future__ import annotations

from common.models import InstrumentConfig
from common.enums import OrderStatus
from exchange.order import Order
from exchange.trade import Trade
from exchange.order_book import OrderBook
from exchange.matching_engine import MatchingEngine


class Market:
    """One instrument's order book + matching engine + statistics."""

    def __init__(self, config: InstrumentConfig) -> None:
        self.config = config
        self.symbol = config.symbol
        self.order_book = OrderBook(symbol=config.symbol)
        self.matching_engine = MatchingEngine()

        # Per-instrument statistics (updated on each trade)
        self.last_trade_price: int | None = None
        self.total_volume: int = 0
        self.high_price: int | None = None
        self.low_price: int | None = None
        self.trade_count: int = 0

    # ------------------------------------------------------------------
    # Order operations
    # ------------------------------------------------------------------

    def submit_order(self, order: Order) -> list[Trade]:
        """Process an incoming order: match, then rest remainder.

        Logic:
            1. Delegate to matching_engine.process_order(order_book, order).
            2. For each resulting trade, update market statistics.
            3. Return list of trades.

        Args:
            order: Validated order (validation done by ExchangeServer before calling).

        Returns:
            List of trades produced (may be empty if order rests entirely).
        """
        trades = self.matching_engine.process_order(self.order_book, order)
        for trade in trades:
            self._update_stats(trade)
        return trades

    def cancel_order(self, order_id: int, user_id: int) -> Order | None:
        """Cancel an open order.

        Logic:
            1. Look up order in order_book.orders_by_id.
            2. Verify order.user_id == user_id (ownership check).
            3. Remove from order_book.
            4. Set order.status = CANCELLED.
            5. Return the cancelled order (or None if not found / not owned).
        """
        order = self.order_book.orders_by_id.get(order_id)
        if order is None or order.user_id != user_id:
            return None
        removed = self.order_book.remove_order(order_id)
        if removed is None:
            return None
        removed.status = OrderStatus.CANCELLED
        return removed

    def cancel_all_user_orders(self, user_id: int) -> list[Order]:
        """Cancel all open orders for a specific user in this market.

        Logic:
            1. Get all orders for user_id from order_book.
            2. Remove each from order_book, set status CANCELLED.
            3. Return list of cancelled orders.
        """
        cancelled: list[Order] = []
        for order in list(self.order_book.get_all_orders_for_user(user_id)):
            removed = self.order_book.remove_order(order.order_id)
            if removed is None:
                continue
            removed.status = OrderStatus.CANCELLED
            cancelled.append(removed)
        return cancelled

    def cancel_all_orders(self) -> list[Order]:
        """Cancel every order in this market (used at game end).

        Logic:
            Iterate all orders_by_id, remove each, set CANCELLED.
            Return the full list.
        """
        cancelled: list[Order] = []
        for order_id in list(self.order_book.orders_by_id):
            removed = self.order_book.remove_order(order_id)
            if removed is None:
                continue
            removed.status = OrderStatus.CANCELLED
            cancelled.append(removed)
        return cancelled

    # ------------------------------------------------------------------
    # Queries
    # ------------------------------------------------------------------

    def get_order_book_snapshot(self, anonymous: bool = True) -> dict:
        """Get the full order book snapshot, including market stats.

        Returns:
            Dict with keys: symbol, bids, asks, best_bid, best_ask,
            last_trade_price, total_volume, high, low.
        """
        snapshot = self.order_book.get_snapshot(anonymous=anonymous)
        snapshot.update(
            {
                "last_trade_price": self.last_trade_price,
                "total_volume": self.total_volume,
                "high": self.high_price,
                "low": self.low_price,
                "trade_count": self.trade_count,
                "mid_price": self.order_book.get_mid_price(),
            }
        )
        return snapshot

    def get_summary(self) -> dict:
        """Compact market summary: last price, bid/ask, volume, high/low."""
        return {
            "symbol": self.symbol,
            "last_trade_price": self.last_trade_price,
            "best_bid": self.order_book.get_best_bid_price(),
            "best_ask": self.order_book.get_best_ask_price(),
            "mid_price": self.order_book.get_mid_price(),
            "total_volume": self.total_volume,
            "high": self.high_price,
            "low": self.low_price,
            "trade_count": self.trade_count,
        }

    # ------------------------------------------------------------------
    # Internal
    # ------------------------------------------------------------------

    def _update_stats(self, trade: Trade) -> None:
        """Update market statistics after a trade.

        Logic:
            - last_trade_price = trade.price
            - total_volume += trade.quantity
            - high_price = max(high_price, trade.price)
            - low_price = min(low_price, trade.price)
            - trade_count += 1
        """
        self.last_trade_price = trade.price
        self.total_volume += trade.quantity
        self.trade_count += 1
        if self.high_price is None or trade.price > self.high_price:
            self.high_price = trade.price
        if self.low_price is None or trade.price < self.low_price:
            self.low_price = trade.price
