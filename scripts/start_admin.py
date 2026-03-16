"""Entry point: launch the admin / Game Master panel.

Usage:
    python scripts/start_admin.py --host localhost --port 8765 [--cli]
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from common.config import DEFAULT_HOST, DEFAULT_PORT, DEFAULT_ADMIN_USERNAME
from admin.admin_panel import AdminPanel


def main() -> None:
    """Parse args and launch admin panel.

    Logic:
        1. Parse --host, --port, --admin-user, --cli arguments.
        2. Create AdminPanel.
        3. If --cli: panel.launch_cli(host, port, admin_username).
           Else: panel.launch_excel(host, port, admin_username).
    """
    parser = argparse.ArgumentParser(description="Launch MMG admin panel")
    parser.add_argument("--host", default=DEFAULT_HOST, help="Server host")
    parser.add_argument("--port", type=int, default=DEFAULT_PORT, help="Server port")
    parser.add_argument("--admin-user", default=DEFAULT_ADMIN_USERNAME, help="Admin username")
    parser.add_argument("--cli", action="store_true", help="Launch CLI mode")
    args = parser.parse_args()

    panel = AdminPanel()
    if args.cli:
        panel.launch_cli(args.host, args.port, args.admin_user)
    else:
        panel.launch_excel(args.host, args.port, args.admin_user)


if __name__ == "__main__":
    main()
