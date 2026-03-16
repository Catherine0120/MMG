"""Entry point: launch a user trading terminal (Excel).

Usage:
    python scripts/start_terminal.py --user Alice --host localhost --port 8765
"""

from __future__ import annotations

import argparse
import logging
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from common.config import DEFAULT_HOST, DEFAULT_PORT
from excel_ui.terminal import ExcelTerminal

# Configure logging
# Console: INFO level for user feedback
# File: DEBUG level for diagnostic analysis
console_handler = logging.StreamHandler()
console_handler.setLevel(logging.INFO)
console_handler.setFormatter(logging.Formatter('%(asctime)s - %(name)s - %(levelname)s - %(message)s'))

file_handler = logging.FileHandler('mmg_debug.log', mode='w')
file_handler.setLevel(logging.DEBUG)
file_handler.setFormatter(logging.Formatter('%(asctime)s - %(name)s - %(levelname)s - %(message)s'))

root_logger = logging.getLogger()
root_logger.setLevel(logging.DEBUG)
root_logger.addHandler(console_handler)
root_logger.addHandler(file_handler)


def main() -> None:
    """Parse args and launch the Excel terminal.

    Logic:
        1. Parse --user (required), --host, --port arguments.
        2. Create ExcelTerminal.
        3. terminal.launch(username, host, port) — opens Excel, injects VBA,
           connects to exchange.
        4. Block in the main thread so the daemon polling thread stays alive.
           Press Ctrl+C (or close the terminal window) to shut down.
    """
    parser = argparse.ArgumentParser(description="Launch MMG user terminal")
    parser.add_argument("--user", required=True, help="Username")
    parser.add_argument("--host", default=DEFAULT_HOST, help="Server host")
    parser.add_argument("--port", type=int, default=DEFAULT_PORT, help="Server port")
    args = parser.parse_args()

    terminal = ExcelTerminal()
    try:
        terminal.launch(username=args.user, host=args.host, port=args.port)
        print(f"[MMG] Terminal running for user '{args.user}'. Press Ctrl+C to quit.")
        # Keep the main thread alive so the daemon polling thread keeps running.
        while True:
            time.sleep(1.0)
    except KeyboardInterrupt:
        print("\n[MMG] Shutting down...")
    finally:
        terminal.shutdown()


if __name__ == "__main__":
    main()
