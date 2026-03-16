"""Default constants used across MMG modules."""

# Network
DEFAULT_HOST = "localhost"
DEFAULT_PORT = 8765

# Price / quantity defaults
DEFAULT_TICK_SIZE = 1
DEFAULT_LOT_SIZE = 1
DEFAULT_MIN_PRICE = 1
DEFAULT_MAX_PRICE = 999_999

# Admin
DEFAULT_ADMIN_USERNAME = "ADMIN"

# UI refresh
UI_POLL_INTERVAL_MS = 200          # Excel polls incoming queue every 200ms
ORDER_BOOK_DISPLAY_LEVELS = 15     # Max price levels shown in Excel order book
RECENT_TRADES_DISPLAY = 20         # Max global trades shown in Excel

# Timer
TIMER_BROADCAST_INTERVAL_S = 1.0   # Broadcast remaining time every 1 second

# WebSocket
WS_MAX_MESSAGE_SIZE = 1_048_576    # 1 MB
WS_PING_INTERVAL = 30              # seconds
WS_PING_TIMEOUT = 10               # seconds
