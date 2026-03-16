"""Shared data models (configuration, position tracking) used across all MMG modules."""

from __future__ import annotations

import json
from dataclasses import dataclass, field, asdict
from pathlib import Path


@dataclass
class InstrumentConfig:
    """Configuration for a single tradeable instrument."""

    symbol: str             # e.g. "STOCK_A"
    fair_value: int         # Hidden; revealed only at settlement
    description: str = ""   # Optional flavor text


@dataclass
class MarketConfig:
    """Complete game configuration — passed to ExchangeServer at init.

    Every game rule is a parameter here; nothing is hardcoded in the engine.
    """

    # --- Instruments (1-5) ---
    instruments: list[InstrumentConfig] = field(default_factory=list)

    # --- Game rules ---
    game_duration_seconds: int = 300
    initial_capital: int = 100_000
    position_limit: int = 100
    order_size_limit: int = 50

    # --- Order book rules ---
    tick_size: int = 1
    lot_size: int = 1
    anonymous_orderbook: bool = True

    # --- Price bounds ---
    min_price: int = 1
    max_price: int = 999_999

    # --- Admin ---
    admin_username: str = "ADMIN"

    # --- Network ---
    host: str = "localhost"
    port: int = 8765

    # -----------------------------------------------------------------
    # Serialization
    # -----------------------------------------------------------------

    def to_dict(self) -> dict:
        """Convert to a plain dict suitable for JSON serialization."""
        d = asdict(self)
        return d

    @classmethod
    def from_dict(cls, data: dict) -> MarketConfig:
        """Build a MarketConfig from a plain dict (e.g. parsed JSON).

        Handles nested InstrumentConfig objects.
        """
        instruments_raw = data.pop("instruments", [])
        instruments = [InstrumentConfig(**i) for i in instruments_raw]
        return cls(instruments=instruments, **data)

    @classmethod
    def from_json(cls, path: str | Path) -> MarketConfig:
        """Load config from a JSON file."""
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        return cls.from_dict(data)

    def to_json(self, path: str | Path) -> None:
        """Save config to a JSON file."""
        with open(path, "w", encoding="utf-8") as f:
            json.dump(self.to_dict(), f, indent=2, ensure_ascii=False)

    def public_dict(self) -> dict:
        """Config info safe to send to users (excludes fair values)."""
        return {
            "instruments": [
                {"symbol": i.symbol, "description": i.description}
                for i in self.instruments
            ],
            "game_duration_seconds": self.game_duration_seconds,
            "initial_capital": self.initial_capital,
            "position_limit": self.position_limit,
            "order_size_limit": self.order_size_limit,
            "tick_size": self.tick_size,
            "lot_size": self.lot_size,
            "anonymous_orderbook": self.anonymous_orderbook,
            "min_price": self.min_price,
            "max_price": self.max_price,
        }


@dataclass
class PositionInfo:
    """Per-instrument position tracking for a single user.

    Tracks net quantity and accumulated cost basis so that avg_cost
    and unrealized PnL can be computed at any time.
    """

    quantity: int = 0       # + = long, - = short
    total_cost: int = 0     # Sum of (price * qty) for all *opening* trades

    @property
    def avg_cost(self) -> float:
        """Volume-weighted average cost of the current position."""
        if self.quantity == 0:
            return 0.0
        return self.total_cost / abs(self.quantity)

    def to_dict(self) -> dict:
        return {
            "quantity": self.quantity,
            "avg_cost": round(self.avg_cost, 4),
            "total_cost": self.total_cost,
        }
