"""EventLogger: append-only log of all orders, trades, cancellations, and events.

Provides an audit trail for the entire game session. Used by:
    - Admin panel (view global trade log)
    - Post-game analysis
    - Optional CSV export
"""

from __future__ import annotations

import csv
import time
from dataclasses import dataclass, field
from pathlib import Path


@dataclass
class LogEntry:
    """A single log entry."""
    timestamp: float
    entry_type: str         # "ORDER", "TRADE", "CANCEL", "EVENT", "GAME"
    data: dict = field(default_factory=dict)


class EventLogger:
    """Append-only event log for the game session."""

    def __init__(self) -> None:
        self.entries: list[LogEntry] = []

    def log_order(self, order_dict: dict) -> None:
        """Log a new order submission.

        Logic: append LogEntry(type="ORDER", data=order_dict)
        """
        self.entries.append(LogEntry(timestamp=time.time(), entry_type="ORDER", data=order_dict))

    def log_trade(self, trade_dict: dict) -> None:
        """Log a trade execution.

        Logic: append LogEntry(type="TRADE", data=trade_dict)
        """
        self.entries.append(LogEntry(timestamp=time.time(), entry_type="TRADE", data=trade_dict))

    def log_cancel(self, order_dict: dict) -> None:
        """Log an order cancellation.

        Logic: append LogEntry(type="CANCEL", data=order_dict)
        """
        self.entries.append(LogEntry(timestamp=time.time(), entry_type="CANCEL", data=order_dict))

    def log_event(self, event_type: str, message: str, data: dict | None = None) -> None:
        """Log a game event (start, stop, pause, news injection, etc.).

        Logic: append LogEntry(type="EVENT", data={event_type, message, ...})
        """
        payload = {"event_type": event_type, "message": message}
        if data:
            payload.update(data)
        self.entries.append(LogEntry(timestamp=time.time(), entry_type="EVENT", data=payload))

    # ------------------------------------------------------------------
    # Queries
    # ------------------------------------------------------------------

    def get_all(self) -> list[dict]:
        """Return all log entries as dicts, sorted by timestamp."""
        rows = sorted(self.entries, key=lambda e: e.timestamp)
        return [{"timestamp": e.timestamp, "entry_type": e.entry_type, "data": e.data} for e in rows]

    def get_trades(self) -> list[dict]:
        """Return only TRADE entries."""
        return [entry for entry in self.get_all() if entry["entry_type"] == "TRADE"]

    def get_recent(self, n: int = 50) -> list[dict]:
        """Return the last n entries."""
        if n <= 0:
            return []
        rows = sorted(self.entries, key=lambda e: e.timestamp)
        rows = rows[-n:]
        return [{"timestamp": e.timestamp, "entry_type": e.entry_type, "data": e.data} for e in rows]

    # ------------------------------------------------------------------
    # Export
    # ------------------------------------------------------------------

    def export_csv(self, path: str | Path) -> None:
        """Export all entries to a CSV file.

        Columns: timestamp, entry_type, then flattened data fields.
        """
        path = Path(path)
        rows = self.get_all()
        all_data_keys: set[str] = set()
        for row in rows:
            all_data_keys.update(row["data"].keys())
        data_keys = sorted(all_data_keys)
        fieldnames = ["timestamp", "entry_type", *data_keys]

        with path.open("w", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(f, fieldnames=fieldnames)
            writer.writeheader()
            for row in rows:
                flat = {"timestamp": row["timestamp"], "entry_type": row["entry_type"]}
                for key in data_keys:
                    value = row["data"].get(key)
                    flat[key] = value if isinstance(value, (str, int, float, bool)) or value is None else str(value)
                writer.writerow(flat)
