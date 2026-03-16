from pathlib import Path

from exchange.event_logger import EventLogger


def test_event_logger_basic_and_export(tmp_path: Path) -> None:
    logger = EventLogger()
    logger.log_order({"order_id": 1})
    logger.log_trade({"trade_id": 1})
    logger.log_cancel({"order_id": 1})
    logger.log_event("NEWS", "hello")

    all_entries = logger.get_all()
    assert len(all_entries) == 4
    trade_entries = logger.get_trades()
    assert len(trade_entries) == 1
    assert trade_entries[0]["data"]["trade_id"] == 1

    out = tmp_path / "events.csv"
    logger.export_csv(out)
    assert out.exists()
