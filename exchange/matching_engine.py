"""MatchingEngine: price-time priority (FIFO) order matching.

The engine operates on an OrderBook, modifying it in-place:
    - Removes (partially or fully) matched resting orders
    - Inserts new resting orders for any unmatched remainder (limit only)
    - Returns a list of Trade objects for each match

Trade price is always the RESTING order's price.
Market orders never rest in the book.
"""

from __future__ import annotations

import time
from exchange.order import Order
from exchange.trade import Trade
from exchange.order_book import OrderBook
from common.enums import OrderSide, OrderType, OrderStatus


class MatchingEngine:
    """Stateless matching logic — all state lives in the OrderBook."""

    def __init__(self) -> None:
        self._next_trade_id: int = 1

    # ------------------------------------------------------------------
    # Main entry point
    # ------------------------------------------------------------------

    def process_order(self, book: OrderBook, order: Order) -> list[Trade]:
        """Match an incoming order against the book.

        Dispatch to limit or market matching based on order.order_type.
        After matching, if the order has remaining quantity and is a LIMIT order,
        it rests in the book. Market orders never rest.

        Args:
            book: The OrderBook for the order's instrument.
            order: The incoming order (freshly created, not yet in book).

        Returns:
            List of Trade objects produced by this order (may be empty).

        Side effects:
            - Modifies resting orders in the book (filled_quantity, status).
            - Removes fully filled resting orders from the book.
            - Adds the incoming order to the book if it rests (limit with remainder).
        """
        if order.order_type == OrderType.LIMIT:
            return self._match_limit_order(book, order)
        return self._match_market_order(book, order)

    # ------------------------------------------------------------------
    # Limit order matching
    # ------------------------------------------------------------------

    def _match_limit_order(self, book: OrderBook, order: Order) -> list[Trade]:
        """Match a limit order against the opposite side of the book.

        Algorithm (BUY side — SELL is symmetric):
            trades = []
            while order.remaining > 0:
                best_ask = book.get_best_ask()
                if best_ask is None or best_ask.price > order.price:
                    break                          # no more matchable asks
                resting = best_ask order (first in FIFO at that price)
                fill_qty = min(order.remaining, resting.remaining)
                fill_price = resting.price         # RESTING order's price
                trade = _execute_match(order, resting, fill_price, fill_qty)
                trades.append(trade)
                if resting is fully filled:
                    remove resting from book, set status FILLED
            if order.remaining > 0:
                add order to book (bid side)
                order.status = OPEN or PARTIALLY_FILLED
            else:
                order.status = FILLED
            return trades
        """
        trades: list[Trade] = []

        while order.remaining_quantity > 0:
            if order.side == OrderSide.BUY:
                best = book.get_best_ask()
                if best is None:
                    break
                _, resting = best
                if order.price is None or resting.price is None or resting.price > order.price:
                    break
            else:
                best = book.get_best_bid()
                if best is None:
                    break
                _, resting = best
                if order.price is None or resting.price is None or resting.price < order.price:
                    break

            fill_qty = min(order.remaining_quantity, resting.remaining_quantity)
            fill_price = resting.price if resting.price is not None else 0
            trade = self._execute_match(order, resting, fill_price, fill_qty)
            trades.append(trade)
            if resting.remaining_quantity == 0:
                book.remove_order(resting.order_id)
                resting.status = OrderStatus.FILLED

        if order.remaining_quantity == 0:
            order.status = OrderStatus.FILLED
        elif order.filled_quantity > 0:
            order.status = OrderStatus.PARTIALLY_FILLED
            book.add_order(order)
        else:
            order.status = OrderStatus.OPEN
            book.add_order(order)
        return trades

    # ------------------------------------------------------------------
    # Market order matching
    # ------------------------------------------------------------------

    def _match_market_order(self, book: OrderBook, order: Order) -> list[Trade]:
        """Match a market order against the opposite side of the book.

        Algorithm (BUY side — SELL is symmetric):
            trades = []
            while order.remaining > 0:
                best_ask = book.get_best_ask()
                if best_ask is None:
                    break                          # no liquidity
                resting = best_ask order
                fill_qty = min(order.remaining, resting.remaining)
                fill_price = resting.price
                trade = _execute_match(order, resting, fill_price, fill_qty)
                trades.append(trade)
                if resting is fully filled:
                    remove resting from book, set status FILLED
            # Market orders never rest:
            if len(trades) == 0:
                order.status = REJECTED
            elif order.remaining > 0:
                order.status = PARTIALLY_FILLED    # unfilled part auto-cancelled
            else:
                order.status = FILLED
            return trades
        """
        trades: list[Trade] = []

        while order.remaining_quantity > 0:
            best = book.get_best_ask() if order.side == OrderSide.BUY else book.get_best_bid()
            if best is None:
                break
            _, resting = best
            fill_qty = min(order.remaining_quantity, resting.remaining_quantity)
            fill_price = resting.price if resting.price is not None else 0
            trade = self._execute_match(order, resting, fill_price, fill_qty)
            trades.append(trade)
            if resting.remaining_quantity == 0:
                book.remove_order(resting.order_id)
                resting.status = OrderStatus.FILLED

        if not trades:
            order.status = OrderStatus.REJECTED
        elif order.remaining_quantity > 0:
            order.status = OrderStatus.PARTIALLY_FILLED
        else:
            order.status = OrderStatus.FILLED
        return trades

    # ------------------------------------------------------------------
    # Single match execution
    # ------------------------------------------------------------------

    def _execute_match(
        self,
        incoming: Order,
        resting: Order,
        price: int,
        quantity: int,
    ) -> Trade:
        """Create a Trade record and update both orders' filled_quantity.

        Logic:
            1. Determine buyer/seller based on incoming.side.
            2. Update incoming.filled_quantity += quantity.
            3. Update resting.filled_quantity += quantity.
            4. Update resting.status if fully filled.
            5. Build and return Trade object.

        Args:
            incoming: The aggressive (incoming) order.
            resting: The passive (resting) order from the book.
            price: Execution price (= resting.price).
            quantity: Number of units to trade.

        Returns:
            A new Trade record.
        """
        if incoming.side == OrderSide.BUY:
            buyer_id, seller_id = incoming.user_id, resting.user_id
            buyer_order_id, seller_order_id = incoming.order_id, resting.order_id
        else:
            buyer_id, seller_id = resting.user_id, incoming.user_id
            buyer_order_id, seller_order_id = resting.order_id, incoming.order_id

        incoming.filled_quantity += quantity
        resting.filled_quantity += quantity

        if incoming.remaining_quantity == 0:
            incoming.status = OrderStatus.FILLED
        elif incoming.filled_quantity > 0:
            incoming.status = OrderStatus.PARTIALLY_FILLED

        if resting.remaining_quantity == 0:
            resting.status = OrderStatus.FILLED
        elif resting.filled_quantity > 0:
            resting.status = OrderStatus.PARTIALLY_FILLED

        trade = Trade(
            trade_id=self._next_trade_id,
            symbol=incoming.symbol,
            price=price,
            quantity=quantity,
            buyer_id=buyer_id,
            seller_id=seller_id,
            buyer_order_id=buyer_order_id,
            seller_order_id=seller_order_id,
            aggressor_side=incoming.side,
            timestamp=time.time(),
        )
        self._next_trade_id += 1
        return trade
