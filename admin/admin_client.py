"""AdminClient: WebSocket client for the Game Master.

Extends ClientConnector / TradingAPI with admin-specific commands.
Connects using the admin_username from MarketConfig.
"""

from __future__ import annotations

from client.api import TradingAPI
from common.protocol import MessageType


class AdminClient(TradingAPI):
    """Admin-specific trading API with game control methods.

    Inherits all TradingAPI methods (connect, disconnect, callbacks)
    and adds admin-only operations.
    """

    # ------------------------------------------------------------------
    # Game control (blocking request-response)
    # ------------------------------------------------------------------

    def start_game(self) -> dict:
        """Send ADMIN_START_GAME and wait for acknowledgment.

        Logic: _send_and_wait(ADMIN_START_GAME, {})
        """
        return self._send_and_wait(MessageType.ADMIN_START_GAME, {}).get("payload", {})

    def pause_game(self) -> dict:
        """Send ADMIN_PAUSE_GAME and wait for acknowledgment."""
        return self._send_and_wait(MessageType.ADMIN_PAUSE_GAME, {}).get("payload", {})

    def resume_game(self) -> dict:
        """Send ADMIN_RESUME_GAME and wait for acknowledgment."""
        return self._send_and_wait(MessageType.ADMIN_RESUME_GAME, {}).get("payload", {})

    def stop_game(self) -> dict:
        """Send ADMIN_STOP_GAME and wait for acknowledgment."""
        return self._send_and_wait(MessageType.ADMIN_STOP_GAME, {}).get("payload", {})

    def inject_event(self, message: str) -> dict:
        """Broadcast a news/event to all users.

        Args:
            message: Text message to broadcast.
        """
        return self._send_and_wait(MessageType.ADMIN_INJECT_EVENT, {"message": message}).get("payload", {})

    def get_full_status(self) -> dict:
        """Request full system status snapshot.

        Returns:
            Dict with all users' positions, all order books, trade log, game state.
        """
        return self._send_and_wait(MessageType.ADMIN_GET_STATUS, {}).get("payload", {})
