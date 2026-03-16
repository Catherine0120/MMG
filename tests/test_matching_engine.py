from common.enums import OrderSide, OrderStatus, OrderType
from exchange.matching_engine import MatchingEngine
from exchange.order import Order
from exchange.order_book import OrderBook


def _limit(order_id: int, user_id: int, side: OrderSide, price: int, qty: int) -> Order:
    return Order(
        order_id=order_id,
        user_id=user_id,
        symbol="STOCK_A",
        side=side,
        order_type=OrderType.LIMIT,
        price=price,
        quantity=qty,
    )


def _market(order_id: int, user_id: int, side: OrderSide, qty: int) -> Order:
    return Order(
        order_id=order_id,
        user_id=user_id,
        symbol="STOCK_A",
        side=side,
        order_type=OrderType.MARKET,
        price=None,
        quantity=qty,
    )


def test_limit_cross_matches_resting_price() -> None:
    book = OrderBook("STOCK_A")
    engine = MatchingEngine()
    resting_ask = _limit(1, 10, OrderSide.SELL, 101, 5)
    book.add_order(resting_ask)

    incoming_buy = _limit(2, 11, OrderSide.BUY, 103, 5)
    trades = engine.process_order(book, incoming_buy)

    assert len(trades) == 1
    assert trades[0].price == 101
    assert trades[0].quantity == 5
    assert incoming_buy.status == OrderStatus.FILLED
    assert resting_ask.status == OrderStatus.FILLED
    assert len(book) == 0


def test_market_order_partial_fill() -> None:
    book = OrderBook("STOCK_A")
    engine = MatchingEngine()
    book.add_order(_limit(1, 10, OrderSide.SELL, 101, 3))

    incoming_buy = _market(2, 11, OrderSide.BUY, 8)
    trades = engine.process_order(book, incoming_buy)

    assert len(trades) == 1
    assert trades[0].quantity == 3
    assert incoming_buy.filled_quantity == 3
    assert incoming_buy.status == OrderStatus.PARTIALLY_FILLED


def test_fifo_at_same_price_level() -> None:
    book = OrderBook("STOCK_A")
    engine = MatchingEngine()
    first = _limit(1, 10, OrderSide.SELL, 101, 2)
    second = _limit(2, 11, OrderSide.SELL, 101, 2)
    book.add_order(first)
    book.add_order(second)

    incoming = _limit(3, 12, OrderSide.BUY, 101, 3)
    trades = engine.process_order(book, incoming)
    assert len(trades) == 2
    assert trades[0].seller_order_id == 1
    assert trades[0].quantity == 2
    assert trades[1].seller_order_id == 2
    assert trades[1].quantity == 1
