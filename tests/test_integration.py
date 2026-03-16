from common.enums import OrderSide, OrderType
from common.models import InstrumentConfig, MarketConfig
from exchange.order import Order
from exchange.server import ExchangeServer


def test_market_and_user_manager_integration_flow() -> None:
    config = MarketConfig(instruments=[InstrumentConfig(symbol="STOCK_A", fair_value=100)], initial_capital=50_000)
    server = ExchangeServer(config)
    user_a = server.user_manager.register_user("Alice")
    user_b = server.user_manager.register_user("Bob")

    ask = Order(
        order_id=1,
        user_id=user_a.user_id,
        symbol="STOCK_A",
        side=OrderSide.SELL,
        order_type=OrderType.LIMIT,
        price=101,
        quantity=5,
    )
    ok, reason = server.user_manager.validate_order(user_a.user_id, ask)
    assert ok, reason
    server.markets["STOCK_A"].submit_order(ask)
    server.user_manager.add_open_order(user_a.user_id, ask)

    bid = Order(
        order_id=2,
        user_id=user_b.user_id,
        symbol="STOCK_A",
        side=OrderSide.BUY,
        order_type=OrderType.LIMIT,
        price=102,
        quantity=5,
    )
    ok, reason = server.user_manager.validate_order(user_b.user_id, bid)
    assert ok, reason
    trades = server.markets["STOCK_A"].submit_order(bid)
    assert len(trades) == 1

    server.user_manager.apply_trade(trades[0])
    assert user_b.positions["STOCK_A"].quantity == 5
    assert user_a.positions["STOCK_A"].quantity == -5
