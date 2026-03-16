from common.enums import OrderSide, OrderType
from common.models import InstrumentConfig, MarketConfig
from exchange.order import Order
from exchange.trade import Trade
from exchange.user_manager import UserManager


def _cfg() -> MarketConfig:
    return MarketConfig(
        instruments=[InstrumentConfig(symbol="STOCK_A", fair_value=100)],
        initial_capital=10_000,
        order_size_limit=50,
        position_limit=100,
    )


def test_validate_limit_buy_with_cash_reservation() -> None:
    um = UserManager(_cfg())
    u = um.register_user("Alice")
    o1 = Order(
        order_id=1,
        user_id=u.user_id,
        symbol="STOCK_A",
        side=OrderSide.BUY,
        order_type=OrderType.LIMIT,
        price=100,
        quantity=20,
    )
    ok, _ = um.validate_order(u.user_id, o1)
    assert ok
    um.add_open_order(u.user_id, o1)
    assert u.reserved_cash == 2000
    assert u.available_cash == 8000


def test_apply_trade_updates_cash_and_position() -> None:
    um = UserManager(_cfg())
    buyer = um.register_user("Buyer")
    seller = um.register_user("Seller")
    trade = Trade(
        trade_id=1,
        symbol="STOCK_A",
        price=101,
        quantity=10,
        buyer_id=buyer.user_id,
        seller_id=seller.user_id,
        buyer_order_id=1,
        seller_order_id=2,
        aggressor_side=OrderSide.BUY,
        timestamp=0.0,
    )

    um.apply_trade(trade)
    assert buyer.cash == 10_000 - 1010
    assert seller.cash == 10_000 + 1010
    assert buyer.positions["STOCK_A"].quantity == 10
    assert seller.positions["STOCK_A"].quantity == -10


def test_settle_ranking_order() -> None:
    um = UserManager(_cfg())
    a = um.register_user("A")
    b = um.register_user("B")
    a.cash += 100
    b.cash -= 100
    results = um.settle()
    assert results[0]["username"] == "A"
    assert results[0]["rank"] == 1
    assert results[1]["username"] == "B"
    assert results[1]["rank"] == 2
