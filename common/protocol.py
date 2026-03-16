"""WebSocket message protocol: types, builder, parser.

Every message over the wire is a JSON text frame with the envelope:
    {"type": "<MessageType>", "payload": {...}, "timestamp": <float>, "request_id": "<str|null>"}
"""

from __future__ import annotations

import json
import time
import uuid
from enum import Enum


class MessageType(str, Enum):
    """All message types in the MMG protocol."""

    # --- Client → Server ---
    CONNECT = "CONNECT"
    SUBMIT_ORDER = "SUBMIT_ORDER"
    CANCEL_ORDER = "CANCEL_ORDER"
    CANCEL_ALL = "CANCEL_ALL"
    GET_ORDER_BOOK = "GET_ORDER_BOOK"
    GET_MY_ORDERS = "GET_MY_ORDERS"
    GET_PORTFOLIO = "GET_PORTFOLIO"

    # --- Server → Client ---
    CONNECT_ACK = "CONNECT_ACK"
    INITIAL_SYNC = "INITIAL_SYNC"
    ORDER_ACK = "ORDER_ACK"
    ORDER_UPDATE = "ORDER_UPDATE"
    CANCEL_ACK = "CANCEL_ACK"
    ORDER_BOOK_UPDATE = "ORDER_BOOK_UPDATE"
    TRADE = "TRADE"
    PORTFOLIO_UPDATE = "PORTFOLIO_UPDATE"
    GAME_EVENT = "GAME_EVENT"
    GAME_RESULT = "GAME_RESULT"
    ERROR = "ERROR"

    # --- Admin → Server ---
    ADMIN_START_GAME = "ADMIN_START_GAME"
    ADMIN_PAUSE_GAME = "ADMIN_PAUSE_GAME"
    ADMIN_RESUME_GAME = "ADMIN_RESUME_GAME"
    ADMIN_STOP_GAME = "ADMIN_STOP_GAME"
    ADMIN_INJECT_EVENT = "ADMIN_INJECT_EVENT"
    ADMIN_GET_STATUS = "ADMIN_GET_STATUS"


def build_message(
    msg_type: MessageType,
    payload: dict | None = None,
    request_id: str | None = None,
) -> str:
    """Serialize a protocol message to a JSON string.

    Args:
        msg_type: The message type enum value.
        payload: Message-specific data dict (default empty).
        request_id: Optional correlation ID for request-response pairing.

    Returns:
        JSON string ready to send over WebSocket.
    """
    envelope = {
        "type": msg_type.value,
        "payload": payload or {},
        "timestamp": time.time(),
        "request_id": request_id,
    }
    return json.dumps(envelope, ensure_ascii=False)


def parse_message(raw: str) -> tuple[MessageType, dict, float, str | None]:
    """Deserialize a JSON string into protocol components.

    Args:
        raw: Raw JSON string received from WebSocket.

    Returns:
        Tuple of (message_type, payload_dict, timestamp, request_id_or_None).

    Raises:
        ValueError: If JSON is malformed or type is unknown.
    """
    data = json.loads(raw)
    msg_type = MessageType(data["type"])
    payload = data.get("payload", {})
    ts = data.get("timestamp", 0.0)
    req_id = data.get("request_id")
    return msg_type, payload, ts, req_id


def make_request_id() -> str:
    """Generate a unique request ID for request-response correlation."""
    return uuid.uuid4().hex[:12]
