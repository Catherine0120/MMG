from common.protocol import MessageType, build_message, parse_message


def test_build_and_parse_roundtrip() -> None:
    raw = build_message(
        MessageType.SUBMIT_ORDER,
        payload={"symbol": "STOCK_A", "side": "BUY", "quantity": 5},
        request_id="req-1",
    )
    msg_type, payload, ts, req_id = parse_message(raw)
    assert msg_type == MessageType.SUBMIT_ORDER
    assert payload["symbol"] == "STOCK_A"
    assert payload["quantity"] == 5
    assert req_id == "req-1"
    assert isinstance(ts, float)


def test_initial_sync_message_type_exists() -> None:
    raw = build_message(MessageType.INITIAL_SYNC, payload={"order_books": {}})
    msg_type, payload, _, _ = parse_message(raw)
    assert msg_type == MessageType.INITIAL_SYNC
    assert "order_books" in payload
