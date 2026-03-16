from common.models import InstrumentConfig, MarketConfig
from exchange.order import Order
from exchange.server import ExchangeServer
from common.enums import OrderSide, OrderType


def _server() -> ExchangeServer:
    cfg = MarketConfig(instruments=[InstrumentConfig(symbol="STOCK_A", fair_value=100)])
    return ExchangeServer(cfg)


def test_build_initial_sync_payload_contains_required_fields() -> None:
    server = _server()
    user = server.user_manager.register_user("Alice")
    payload = server._build_initial_sync_payload(user.user_id)
    assert "order_books" in payload
    assert "portfolio" in payload
    assert "open_orders" in payload
    assert "recent_trades" in payload
    assert "market_summaries" in payload
    assert "game_state" in payload
    assert "remaining_seconds" in payload
    assert "STOCK_A" in payload["order_books"]


def test_initial_sync_open_orders_reflect_resting_orders() -> None:
    server = _server()
    user = server.user_manager.register_user("Alice")
    order = Order(
        order_id=1,
        user_id=user.user_id,
        symbol="STOCK_A",
        side=OrderSide.BUY,
        order_type=OrderType.LIMIT,
        price=100,
        quantity=5,
    )
    server.markets["STOCK_A"].submit_order(order)
    server.user_manager.add_open_order(user.user_id, order)

    payload = server._build_initial_sync_payload(user.user_id)
    assert len(payload["open_orders"]) == 1
    assert payload["open_orders"][0]["order_id"] == 1
