"""excel_bridge.py -- CLI tool for injecting commands into a running ExcelTerminal.

Usage (called by VBA or from the command line):

    python scripts/excel_bridge.py --cmd connect --host localhost --port 8765 --username Alice
    python scripts/excel_bridge.py --cmd submit_order --symbol STOCK_A --side BUY \\
                                    --order_type LIMIT --price 100 --quantity 5
    python scripts/excel_bridge.py --cmd cancel_order --order_id 42
    python scripts/excel_bridge.py --cmd cancel_all
    python scripts/excel_bridge.py --cmd start_bot --script_path scripts/demo_bot.py
    python scripts/excel_bridge.py --cmd stop_bot

The script writes a JSON command file to <project_root>/__mmg_cmds/ which is
polled by ExcelTerminal._poll_cmd_queue() every ~200 ms.

This script also serves as a testing utility -- you can call it standalone
to simulate button clicks without needing Excel open.
"""

from __future__ import annotations

import argparse
import json
import pathlib
import sys
import time

# Project root is one level above this script
_PROJECT_ROOT = pathlib.Path(__file__).resolve().parent.parent
_CMD_DIR = _PROJECT_ROOT / "__mmg_cmds"


def write_command(cmd: str, params: dict) -> pathlib.Path:
    """Write a command JSON file to the command queue directory.

    Args:
        cmd:    Command name (e.g. "connect", "submit_order").
        params: Command parameters as a dict.

    Returns:
        Path to the written file.

    Raises:
        OSError: If the command directory cannot be created or written.
    """
    _CMD_DIR.mkdir(parents=True, exist_ok=True)
    ts = int(time.time() * 10000)
    filename = _CMD_DIR / f"cmd_{ts}.json"
    payload = {"cmd": cmd, "params": params}
    filename.write_text(json.dumps(payload), encoding="utf-8")
    return filename


def main() -> int:
    """Parse CLI arguments and write the corresponding command file."""
    parser = argparse.ArgumentParser(
        description="MMG Excel Bridge -- write a command to the running terminal.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    parser.add_argument("--cmd", required=True,
                        choices=["connect", "submit_order", "cancel_order",
                                 "cancel_all", "start_bot", "stop_bot"],
                        help="Command to send.")
    parser.add_argument("--host", default="localhost", help="[connect] Server hostname.")
    parser.add_argument("--port", type=int, default=8765, help="[connect] Server port.")
    parser.add_argument("--username", default="", help="[connect] Username.")
    parser.add_argument("--symbol", default="", help="[submit_order] Instrument symbol.")
    parser.add_argument("--side", default="BUY", choices=["BUY", "SELL"],
                        help="[submit_order] Order side.")
    parser.add_argument("--order_type", default="LIMIT", choices=["LIMIT", "MARKET"],
                        help="[submit_order] Order type.")
    parser.add_argument("--price", type=int, default=None,
                        help="[submit_order] Limit price (omit for MARKET).")
    parser.add_argument("--quantity", type=int, default=0,
                        help="[submit_order] Order quantity.")
    parser.add_argument("--order_id", type=int, default=0,
                        help="[cancel_order] Order ID to cancel.")
    parser.add_argument("--script_path", default="",
                        help="[start_bot] Path to bot script.")
    args = parser.parse_args()

    cmd = args.cmd
    if cmd == "connect":
        params: dict = {"host": args.host, "port": args.port, "username": args.username}
    elif cmd == "submit_order":
        params = {
            "symbol": args.symbol,
            "side": args.side.upper(),
            "order_type": args.order_type.upper(),
            "price": args.price,
            "quantity": args.quantity,
        }
    elif cmd == "cancel_order":
        params = {"order_id": args.order_id}
    elif cmd == "cancel_all":
        params = {}
    elif cmd == "start_bot":
        params = {"script_path": args.script_path}
    elif cmd == "stop_bot":
        params = {}
    else:
        print(f"Unknown command: {cmd}", file=sys.stderr)
        return 1

    try:
        path = write_command(cmd, params)
        print(f"[excel_bridge] Command written: {path.name}")
        return 0
    except OSError as exc:
        print(f"[excel_bridge] ERROR writing command: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
