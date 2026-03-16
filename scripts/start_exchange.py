"""Entry point: start the exchange server.

Usage:
    python scripts/start_exchange.py --config path/to/game_config.json

If no --config is provided, uses a built-in default configuration.
"""

from __future__ import annotations

import argparse
import asyncio
import logging
import sys
from pathlib import Path

# Add project root to path
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from common.models import MarketConfig, InstrumentConfig


def build_default_config() -> MarketConfig:
    """Build a reasonable default config for quick testing."""
    return MarketConfig(
        instruments=[
            InstrumentConfig(symbol="STOCK_A", fair_value=100, description="Tech Company"),
            InstrumentConfig(symbol="STOCK_B", fair_value=50, description="Energy Company"),
        ],
        game_duration_seconds=300,
        initial_capital=100_000,
        position_limit=100,
        order_size_limit=50,
    )


def main() -> None:
    """Parse args, load config, start exchange server.

    Logic:
        1. Parse --config and --log-level arguments.
        2. Load MarketConfig from JSON file, or use default.
        3. Configure logging.
        4. Create ExchangeServer(config).
        5. asyncio.run(server.start()).
    """
    parser = argparse.ArgumentParser(description="Start MMG exchange server")
    parser.add_argument("--config", type=str, default="", help="Path to config JSON")
    parser.add_argument("--log-level", type=str, default="INFO", help="Logging level")
    args = parser.parse_args()

    logging.basicConfig(
        level=getattr(logging, args.log_level.upper(), logging.INFO),
        format="%(asctime)s %(levelname)s %(name)s: %(message)s",
    )

    if args.config:
        config = MarketConfig.from_json(args.config)
    else:
        config = build_default_config()

    try:
        from exchange.server import ExchangeServer
    except ModuleNotFoundError as exc:
        missing = getattr(exc, "name", "") or str(exc)
        logging.error(
            "Missing dependency '%s'. Install requirements in this interpreter with:\n"
            "  python -m pip install -r requirements.txt",
            missing,
        )
        raise SystemExit(1) from exc

    server = ExchangeServer(config)
    asyncio.run(server.start())


if __name__ == "__main__":
    main()
