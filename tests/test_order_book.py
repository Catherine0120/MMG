from common.enums import OrderSide, OrderType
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


def test_best_bid_ask_and_snapshot() -> None:
    book = OrderBook("STOCK_A")
    b1 = _limit(1, 1, OrderSide.BUY, 100, 10)
    b2 = _limit(2, 2, OrderSide.BUY, 101, 5)
    a1 = _limit(3, 3, OrderSide.SELL, 103, 7)
    a2 = _limit(4, 4, OrderSide.SELL, 102, 8)

    book.add_order(b1)
    book.add_order(b2)
    book.add_order(a1)
    book.add_order(a2)

    assert book.get_best_bid_price() == 101
    assert book.get_best_ask_price() == 102
    assert book.get_mid_price() == 101.5

    snap = book.get_snapshot(anonymous=False)
    assert snap["symbol"] == "STOCK_A"
    assert snap["bids"][0]["price"] == 101
    assert snap["asks"][0]["price"] == 102
    assert "user_id" in snap["bids"][0]["orders"][0]


def test_remove_and_user_filter() -> None:
    book = OrderBook("STOCK_A")
    o1 = _limit(1, 1, OrderSide.BUY, 100, 10)
    o2 = _limit(2, 1, OrderSide.SELL, 105, 6)
    o3 = _limit(3, 2, OrderSide.BUY, 99, 3)
    for o in (o1, o2, o3):
        book.add_order(o)

    mine = book.get_all_orders_for_user(1)
    assert {o.order_id for o in mine} == {1, 2}

    removed = book.remove_order(2)
    assert removed is not None
    assert removed.order_id == 2
    assert 2 not in book.orders_by_id
