# Technology Stack

## Core Language & Runtime

**Python 3.12/3.13**
- Primary language for entire codebase
- Uses modern Python features: dataclasses, type hints, `from __future__ import annotations`
- Async/await patterns with asyncio for concurrent operations

## Key Dependencies

### Production Dependencies (`requirements.txt`)

**websockets >= 12.0**
- WebSocket protocol implementation for real-time client-server communication
- Used in: `exchange/server.py` (server), `client/connector.py` (client)
- Provides bidirectional message streaming between exchange and trading terminals
```python
from websockets.asyncio.server import serve  # Server-side
from websockets.asyncio.client import connect  # Client-side
```

**xlwings >= 0.31.0**
- Excel COM automation library
- Used in: `excel_ui/terminal.py`, `excel_ui/ui_manager.py`, `excel_ui/handlers.py`
- Enables Python-Excel integration for trading terminal UI
- Creates workbooks, writes data, handles button callbacks
```python
import xlwings as xw
app = xw.App(visible=True)
wb = app.books.add()
```

**sortedcontainers >= 2.4**
- High-performance sorted data structures
- Used in: `exchange/order_book.py`
- Implements price-time priority order book with O(log n) operations
```python
from sortedcontainers import SortedDict
self.bids: SortedDict[int, deque[Order]] = SortedDict()
self.asks: SortedDict[int, deque[Order]] = SortedDict()
```

**pytest >= 7.0**
- Testing framework
- Test files in: `tests/test_*.py`
- Covers order book, matching engine, protocol, integration tests

## Standard Library Usage

### Concurrency & Threading

**asyncio**
- Event loop for WebSocket server (`exchange/server.py`)
- Async message handling and broadcasting
- Timer management in `exchange/game_controller.py`

**threading**
- Background threads for bot execution (`client/bot_runner.py`)
- Polling loops in Excel terminal (`excel_ui/terminal.py`)
- Thread-safe queues for cross-thread communication (`client/connector.py`)

**queue.Queue**
- Thread-safe message passing between WebSocket thread and main thread
- Used in: `client/connector.py` (outgoing_queue, incoming_queue)

### Data Structures & Serialization

**dataclasses**
- Configuration models: `common/models.py` (MarketConfig, InstrumentConfig, PositionInfo)
- Provides serialization via `asdict()` and custom `to_dict()` methods

**json**
- Protocol message serialization (`common/protocol.py`)
- Configuration file loading (`common/models.py`)
- Command queue files for Excel VBA integration

**enum**
- Type-safe enumerations in `common/enums.py`:
  - OrderSide (BUY, SELL)
  - OrderType (LIMIT, MARKET)
  - OrderStatus (OPEN, PARTIALLY_FILLED, FILLED, CANCELLED, REJECTED)
  - GameState (WAITING, RUNNING, PAUSED, SETTLING, FINISHED)

**collections.deque**
- FIFO queues at each price level in order book
- Used in: `exchange/order_book.py`

### Process Management

**subprocess**
- Bot execution in separate processes (`client/bot_runner.py`)
- Supports launching .exe or .py bot scripts
- Captures stdout/stderr for bot logging

**importlib.util**
- Dynamic module loading for in-process Python bots
- Loads user bot scripts at runtime without restart

### Utilities

**pathlib.Path**
- Cross-platform file path handling
- Used throughout for config loading, bot script paths

**logging**
- Structured logging across all modules
- Loggers: "mmg.exchange", "mmg.client", "mmg.bot", "mmg.handlers", "mmg.terminal"

**time**
- Timestamps for protocol messages
- Game timer tracking
- Performance measurement

**uuid**
- Request ID generation for request-response correlation (`common/protocol.py`)

## Architecture Patterns

### Client-Server Model
- **Server**: `exchange/server.py` - Central exchange with WebSocket server
- **Clients**: Multiple connection types supported
  - Excel terminal: `excel_ui/terminal.py`
  - Admin client: `admin/admin_client.py`
  - Bot clients: `client/bot_runner.py`

### Message Protocol
- Custom JSON-based protocol in `common/protocol.py`
- Envelope structure: `{"type": "<MessageType>", "payload": {...}, "timestamp": <float>, "request_id": "<str|null>"}`
- 26 message types for client-server communication

### Component Architecture
```
exchange/
├── server.py           # Top-level orchestrator
├── market.py           # Per-instrument market
├── order_book.py       # Price-time priority book (SortedDict)
├── matching_engine.py  # Order matching logic
├── user_manager.py     # User accounts, positions, validation
├── game_controller.py  # Game lifecycle, timer
└── event_logger.py     # Trade history

client/
├── connector.py        # WebSocket client (async)
├── api.py              # Synchronous API wrapper
└── bot_runner.py       # Bot execution (thread/subprocess)

excel_ui/
├── terminal.py         # Excel terminal controller
├── ui_manager.py       # Excel layout and rendering
└── handlers.py         # Button click handlers

common/
├── protocol.py         # Message types and serialization
├── models.py           # Data models (config, positions)
├── enums.py            # Shared enumerations
└── config.py           # Constants
```

### Threading Model
1. **Main thread**: Excel COM operations, initial setup
2. **Daemon thread (connector)**: WebSocket asyncio event loop
3. **Daemon thread (poller)**: UI refresh, command queue processing
4. **Daemon thread (bot)**: User bot execution

### Data Flow
1. User action in Excel → VBA writes JSON command file
2. Polling thread reads command → calls handler
3. Handler → TradingAPI → ClientConnector.send()
4. Outgoing queue → WebSocket → Exchange server
5. Server processes → broadcasts updates
6. WebSocket → Incoming queue → Callbacks
7. Callbacks update cached state → Polling thread refreshes Excel UI

## Build & Deployment

### Package Management
- **pip** with `requirements.txt`
- No virtual environment config files (pyproject.toml, setup.py, poetry.lock)

### Entry Points
- `scripts/start_exchange.py` - Start exchange server
- `scripts/start_terminal.py` - Launch Excel trading terminal
- `scripts/start_admin.py` - Launch admin client
- `scripts/demo_bot.py` - Example trading bot
- `scripts/excel_bridge.py` - Excel-Python bridge utilities

### Configuration
- JSON-based game configuration: `examples/game_config.json`
- Runtime parameters: host, port, instruments, game rules, position limits
- No environment variables or .env files

### Testing
- pytest test suite in `tests/`
- Unit tests for core components (order book, matching engine, user manager)
- Integration tests for full order lifecycle
- Protocol tests for message serialization

## Platform Considerations

**Windows-specific**
- Excel integration requires Windows + Microsoft Excel
- xlwings uses COM automation (Windows-only)
- VBA macros for button handling

**Cross-platform (server)**
- Exchange server can run on any platform (Linux, macOS, Windows)
- WebSocket protocol is platform-agnostic
- Bot clients can connect from any platform

## Performance Characteristics

**Order Book**: O(log n) insert/delete via SortedDict
**Matching**: O(k) where k = number of orders matched
**WebSocket**: Async I/O for concurrent client handling
**Excel UI**: Polling-based refresh (200ms interval)
**Memory**: All state in-memory (no persistence)
