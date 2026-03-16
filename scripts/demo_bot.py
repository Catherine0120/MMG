"""Example trading bot: simple market maker.

Demonstrates how to use TradingAPI to build an automated trading strategy.
This bot:
    1. Connects to the exchange.
    2. Every N seconds, checks the order book.
    3. Places symmetric limit orders around the mid-price.
    4. Cancels stale orders before placing new ones.

Can be run standalone or from within the Excel terminal's Bot Panel.

Usage (standalone):
    python scripts/demo_bot.py --host localhost --port 8765 --user MMBot

Usage (from Excel Bot Panel):
    Enter "scripts/demo_bot.py" in the script path field and click Start Bot.

When run from Bot Panel (in-process mode), the `run(api)` function is called
with the terminal's existing TradingAPI instance.
"""

from __future__ import annotations

import argparse
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from common.config import DEFAULT_HOST, DEFAULT_PORT
from client.api import TradingAPI


def run(api: "TradingAPI") -> None:
    """Main bot logic — called by BotRunner in in-process mode.

    Args:
        api: Connected TradingAPI instance (shared with the terminal).

    Strategy:
        while game is running:
            1. Get order book for each instrument.
            2. Calculate mid-price.
            3. Cancel all existing orders.
            4. Place BUY at mid - spread, SELL at mid + spread.
            5. Sleep for interval.
    """
    symbol = "STOCK_A"
    spread = 1
    size = 2
    interval = 1.0
    while True:
        try:
            book = api.get_order_book(symbol)
            best_bid = book.get("best_bid")
            best_ask = book.get("best_ask")
            if best_bid is not None and best_ask is not None:
                mid = int((best_bid + best_ask) // 2)
                api.cancel_all(symbol)
                api.submit_limit_order(symbol, "BUY", max(1, mid - spread), size)
                api.submit_limit_order(symbol, "SELL", mid + spread, size)
            time.sleep(interval)
        except KeyboardInterrupt:
            break
        except Exception:
            time.sleep(interval)


def main() -> None:
    """Standalone entry point — creates its own TradingAPI connection.

    Logic:
        1. Parse --host, --port, --user, --symbol, --spread, --size, --interval args.
        2. Create TradingAPI, connect.
        3. Call run(api).
    """
    parser = argparse.ArgumentParser(description="MMG demo market-making bot")
    parser.add_argument("--host", default=DEFAULT_HOST, help="Server host")
    parser.add_argument("--port", type=int, default=DEFAULT_PORT, help="Server port")
    parser.add_argument("--user", default="MMBot", help="Username")
    args = parser.parse_args()

    api = TradingAPI()
    api.connect(args.host, args.port, args.user)
    try:
        run(api)
    finally:
        api.disconnect()


if __name__ == "__main__":
    main()
