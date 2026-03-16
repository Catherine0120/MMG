# MMG Project Structure

## Directory Layout

```
MMG/
├── common/                    # Shared types, models, protocol
│   ├── __init__.py
│   ├── enums.py              # OrderSide, OrderType, OrderStatus, GameState
│   ├── models.py             # InstrumentConfig, MarketConfig, PositionInfo
│   ├── protocol.py           # MessageType enum, build_message(), parse_message()
│   └── config.py             # Constants (network, UI, WebSocket settings)
│
├── exchange/                  # Server-side exchange engine
│   ├── __init__.py
│   ├── server.py             # ExchangeServer (WebSocket orchestrator)
│   ├── market.py             # Market (per-instrument container)
│   ├── order_book.py         # OrderBook (sorted bid/ask book)
│   ├── matching_engine.py    # MatchingEngine (price-time priority)
│   ├── order.py              # Order dataclass
│   ├── trade.py              # Trade dataclass
│   ├── user_manager.py       # UserManager (state, validation, PnL)
│   ├── game_controller.py    # GameController (lifecycle, timer)
│   └── event_logger.py       # EventLogger (audit trail)
│
├── client/                    # Client-side connectivity
│   ├── __init__.py
│   ├── connector.py          # ClientConnector (WebSocket client, background thread)
│   ├── api.py                # TradingAPI (synchronous wrapper, request-response)
│   └── bot_runner.py         # BotRunner (execute user bot scripts)
│
├── excel_ui/                  # Excel terminal UI
│   ├── __init__.py
│   ├── terminal.py           # ExcelTerminal (top-level controller)
│   ├── ui_manager.py         # UIManager (Excel layout, rendering)
│   └── handlers.py           # VBA macro code generation
│
├── admin/                     # Admin panel (Game Master)
│   ├── __init__.py
│   ├── admin_panel.py        # AdminPanel (Excel-based control panel)
│   └── admin_client.py       # AdminClient (admin-specific API wrapper)
│
├── scripts/                   # Entry points
│   ├── start_exchange.py     # Launch exchange server
│   ├── start_terminal.py     # Launch Excel terminal
│   ├── start_admin.py        # Launch admin panel
│   ├── demo_bot.py           # Example trading bot
│   └── excel_bridge.py       # Excel VBA bridge utilities
│
├── tests/                     # Unit and integration tests
│   ├── __init__.py
│   ├── test_order_book.py
│   ├── test_matching_engine.py
│   ├── test_user_manager.py
│   ├── test_game_controller.py
│   ├── test_event_logger.py
│   ├── test_protocol.py
│   ├── test_server_protocol_sync.py
│   ├── test_integration.py
│   └── test_terminal_connect.py
│
├── examples/                  # Configuration examples
│   └── game_config.json      # Sample game configuration
│
├── requirements.txt           # Python dependencies
└── .planning/                 # Project documentation (this directory)
    └── codebase/
        ├── ARCHITECTURE.md
        └── STRUCTURE.md
```

## Module Organization

### Core Modules (Dependency Hierarchy)

```
Layer 1: Foundation (no internal dependencies)
├── common/enums.py           # Enum types
├── common/config.py          # Constants
└── common/models.py          # Data models (depends on enums)

Layer 2: Protocol
└── common/protocol.py        # Message protocol (depends on enums)

Layer 3: Exchange Core
├── exchange/order.py         # Order dataclass (depends on common)
├── exchange/trade.py         # Trade dataclass (depends on common)
├── exchange/order_book.py    # OrderBook (depends on order, enums)
├── exchange/matching_engine.py  # MatchingEngine (depends on order, trade, order_book)
├── exchange/market.py        # Market (depends on order_book, matching_engine)
├── exchange/user_manager.py  # UserManager (depends on order, trade, models)
├── exchange/game_controller.py  # GameController (depends on models, enums)
└── exchange/event_logger.py  # EventLogger (no exchange dependencies)

Layer 4: Exchange Server
└── exchange/server.py        # ExchangeServer (depends on all exchange/*)

Layer 5: Client Infrastructure
├── client/connector.py       # ClientConnector (depends on protocol)
└── client/api.py             # TradingAPI (depends on connector, protocol)

Layer 6: Client Applications
├── client/bot_runner.py      # BotRunner (depends on api)
├── excel_ui/ui_manager.py    # UIManager (no dependencies)
├── excel_ui/terminal.py      # ExcelTerminal (depends on connector, api, bot_runner, ui_manager)
├── admin/admin_client.py     # AdminClient (depends on api)
└── admin/admin_panel.py      # AdminPanel (depends on admin_client)

Layer 7: Entry Points
├── scripts/start_exchange.py    # (depends on exchange/server)
├── scripts/start_terminal.py    # (depends on excel_ui/terminal)
└── scripts/start_admin.py       # (depends on admin/admin_panel)
```

## File Descriptions

### `common/` - Shared Types and Protocol

#### `enums.py` (30 lines)
Enumeration types shared across all modules:
- `OrderSide`: BUY, SELL
- `OrderType`: LIMIT, MARKET
- `OrderStatus`: OPEN, PARTIALLY_FILLED, FILLED, CANCELLED, REJECTED
- `GameState`: WAITING, RUNNING, PAUSED, SETTLING, FINISHED

#### `models.py` (125 lines)
Shared data models:
- `InstrumentConfig`: symbol, fair_value, description
- `MarketConfig`: Complete game configuration (instruments, rules, limits)
  - Serialization: `to_dict()`, `from_dict()`, `to_json()`, `from_json()`
  - `public_dict()`: Config safe to send to users (excludes fair values)
- `PositionInfo`: Per-instrument position tracking (quantity, total_cost, avg_cost)

#### `protocol.py` (96 lines)
WebSocket message protocol:
- `MessageType` enum: All message types (CONNECT, SUBMIT_ORDER, ORDER_ACK, TRADE, etc.)
- `build_message()`: Serialize protocol message to JSON string
- `parse_message()`: Deserialize JSON string to protocol components
- Message envelope: `{type, payload, timestamp, request_id}`

#### `config.py` (28 lines)
Default constants:
- Network: `DEFAULT_HOST`, `DEFAULT_PORT`
- Price/quantity: `DEFAULT_TICK_SIZE`, `DEFAULT_LOT_SIZE`, `DEFAULT_MIN_PRICE`, `DEFAULT_MAX_PRICE`
- UI: `UI_POLL_INTERVAL_MS`, `ORDER_BOOK_DISPLAY_LEVELS`, `RECENT_TRADES_DISPLAY`
- Timer: `TIMER_BROADCAST_INTERVAL_S`
- WebSocket: `WS_MAX_MESSAGE_SIZE`, `WS_PING_INTERVAL`, `WS_PING_TIMEOUT`

### `exchange/` - Server-Side Exchange Engine

#### `server.py` (865 lines)
Central exchange server managing all game state:
- WebSocket server (accept connections, route messages)
- Order lifecycle: validate → match → apply → broadcast
- Game lifecycle delegation to GameController
- Broadcasting: order book updates, trades, portfolio, game events
- Settlement: compute final PnL at fair values

**Key sections**:
- Lines 1-63: Initialization, component setup
- Lines 65-95: Server lifecycle (`start()`)
- Lines 97-200: Connection handling (`_handle_connection()`)
- Lines 202-350: Message routing and handlers
- Lines 352-500: Order submission pipeline
- Lines 502-650: Broadcasting logic
- Lines 652-865: Admin commands, settlement, helpers

#### `market.py` (169 lines)
Per-instrument container binding OrderBook + MatchingEngine:
- `submit_order()`: Process incoming order, return trades
- `cancel_order()`: Cancel by order_id with ownership check
- `cancel_all_user_orders()`: Cancel all orders for a user
- `cancel_all_orders()`: Cancel all orders (game end)
- `get_order_book_snapshot()`: Full depth snapshot with stats
- `get_summary()`: Compact market summary
- Market statistics: last_trade_price, total_volume, high_price, low_price, trade_count

#### `order_book.py` (219 lines)
Sorted bid/ask book with FIFO price-time priority:
- Data structure: `SortedDict[int, deque[Order]]` for bids/asks
- `add_order()`: Insert resting order at price level
- `remove_order()`: Cancel by order_id (O(1) lookup)
- `get_best_bid()` / `get_best_ask()`: Top of book
- `get_best_bid_price()` / `get_best_ask_price()`: Price only
- `get_mid_price()`: (best_bid + best_ask) / 2
- `get_snapshot()`: Full depth snapshot (anonymous or attributed)

#### `matching_engine.py` (232 lines)
Stateless price-time priority (FIFO) order matching:
- `process_order()`: Main entry point (dispatch to limit/market)
- `_match_limit_order()`: Match limit order, rest remainder
- `_match_market_order()`: Match market order, never rest
- `_execute_match()`: Create Trade, update order statuses
- Trade price: Always the RESTING order's price

#### `order.py` (~80 lines, estimated)
Order dataclass:
- Fields: order_id, user_id, symbol, side, order_type, price, quantity, filled_quantity, status, timestamp
- `remaining_quantity` property
- `is_active` property
- `to_dict()` serialization

#### `trade.py` (~60 lines, estimated)
Trade dataclass:
- Fields: trade_id, symbol, price, quantity, buyer_id, seller_id, buyer_order_id, seller_order_id, aggressor_side, timestamp
- `to_dict()` serialization

#### `user_manager.py` (426 lines)
Central authority for all user state and validation:
- `UserState` dataclass: cash, positions, open_orders, trades, realized_pnl
- User registration: `register_user()`, `get_or_create_user()`
- Order validation: `validate_order()` (cash, position limits, price/qty rules)
- Trade application: `apply_trade()` (update cash & positions for both parties)
- Position tracking: FIFO cost basis, realized/unrealized PnL
- Settlement: `settle_all_users()` (compute final PnL at fair values)
- Portfolio queries: `get_portfolio()`, `get_leaderboard()`

**Key sections**:
- Lines 1-100: UserState dataclass, properties
- Lines 102-200: User registration, queries
- Lines 202-320: Order validation logic
- Lines 322-426: Trade application, position updates, settlement

#### `game_controller.py` (183 lines)
Game lifecycle state machine and timer:
- State transitions: WAITING → RUNNING → PAUSED → SETTLING → FINISHED
- `start_game()`: Transition to RUNNING, start timer
- `pause_game()`: Freeze timer
- `resume_game()`: Resume from pause
- `stop_game()`: Trigger settlement
- `remaining_seconds` property
- `_timer_loop()`: Background coroutine, broadcast timer every 1 second

#### `event_logger.py` (109 lines)
Append-only log of all orders, trades, cancellations, and events:
- `log_order()`, `log_trade()`, `log_cancel()`, `log_event()`
- `get_all()`: All entries sorted by timestamp
- `get_trades()`: Only TRADE entries
- `get_recent()`: Last n entries
- `export_csv()`: Export to CSV file

### `client/` - Client-Side Connectivity

#### `connector.py` (221 lines)
Async WebSocket client running in background daemon thread:
- Thread-safe queues: `outgoing_queue` (main → WS), `incoming_queue` (WS → main)
- `start()`: Launch daemon thread with asyncio event loop
- `stop()`: Clean shutdown
- `send()`: Enqueue outgoing message (called from main thread)
- `poll()`: Drain incoming messages (called from main thread)
- `_run()`: Main async loop (connect, send/receive loops)

**Threading model**:
- Main thread: Excel COM, UI updates
- Daemon thread: asyncio event loop, WebSocket I/O
- Communication: thread-safe queues

#### `api.py` (307 lines)
High-level synchronous API for bot developers and Excel handlers:
- `connect()`: Connect to server, wait for CONNECT_ACK
- `disconnect()`: Clean shutdown
- Order operations: `submit_limit_order()`, `submit_market_order()`, `cancel_order()`, `cancel_all()`
- Queries: `get_order_book()`, `get_my_orders()`, `get_portfolio()`
- Callback registration: `on_order_update()`, `on_trade()`, `on_game_event()`, etc.
- `_send_and_wait()`: Send request, block until response (request-response correlation)
- `_poller_loop()`: Background thread, drain incoming_queue, route messages

**Request-response pattern**:
1. Generate unique `request_id`
2. Create `threading.Event` + result holder
3. Send message with `request_id`
4. Block on event with timeout
5. Return result when response arrives

#### `bot_runner.py` (193 lines)
Execute user-provided trading bot scripts:
- `run_python_inprocess()`: Load .py script in background thread, pass TradingAPI
- `run_subprocess()`: Launch .exe or .py as child process
- `stop()`: Stop running bot (terminate process or set stop event)
- `get_log()`: Return last n lines of bot output

**Execution modes**:
1. In-process Python: Share WebSocket connection, same user identity
2. Subprocess: Independent connection, same username (server allows multiple connections per user)

### `excel_ui/` - Excel Terminal UI

#### `terminal.py` (715 lines)
Top-level controller for one user's Excel trading terminal:
- `launch()`: Open Excel workbook, setup UI layout, inject VBA, save as .xlsm, start connector
- `_poll_loop()`: Daemon thread, periodic UI refresh + cmd queue drain
- `_poll_incoming()`: Drain WebSocket callbacks, refresh UI
- `_poll_cmd_queue()`: Pick up JSON command files written by VBA button macros
- Order operations: `do_submit_order()`, `do_cancel_order()`, `do_cancel_all()`
- Bot operations: `do_start_bot()`, `do_stop_bot()`

**Button mechanism (VBA command queue)**:
- VBA macro writes JSON file to `<workbook_dir>/__mmg_cmds/cmd_<timestamp>.json`
- Polling loop reads file, parses command, calls `do_*()` method, deletes file
- Replaces unreliable RunPython callback approach

**Threading**:
- Main thread: Initial launch, Excel COM setup, workbook save
- Daemon thread (_poll_loop): Periodic UI refresh + cmd queue drain
- Daemon thread (ClientConnector): WebSocket + asyncio

#### `ui_manager.py` (~500 lines, estimated)
Excel layout and rendering:
- `setup_layout()`: Create sheets, tables, buttons
- `render_order_book()`: Update order book display
- `render_portfolio()`: Update portfolio display
- `render_my_orders()`: Update open orders display
- `render_recent_trades()`: Update trade log display
- `render_game_status()`: Update timer, game state
- `show_notice()`: Display status messages

#### `handlers.py` (~200 lines, estimated)
VBA macro code generation:
- Generate VBA code for button click handlers
- Write JSON command files to cmd queue directory

### `admin/` - Admin Panel (Game Master)

#### `admin_panel.py` (303 lines)
Game Master control panel (Excel-based or CLI fallback):
- `launch_excel()`: Open Excel workbook, setup admin layout, start polling
- `launch_cli()`: CLI fallback mode
- Admin controls: Start, Pause, Resume, Stop game
- User monitoring table: all users' cash, positions, PnL
- Global trade log viewer
- Event injection: text input + broadcast button
- Game timer display

#### `admin_client.py` (~200 lines, estimated)
Admin-specific API wrapper:
- Wraps TradingAPI with admin-specific methods
- `start_game()`, `pause_game()`, `resume_game()`, `stop_game()`
- `inject_event()`: Broadcast custom event to all users
- `get_status()`: Get full game status (all users, all markets)

### `scripts/` - Entry Points

#### `start_exchange.py` (~50 lines, estimated)
Launch exchange server:
- Load game configuration from JSON file
- Create ExchangeServer instance
- Start server (blocking)

#### `start_terminal.py` (~50 lines, estimated)
Launch Excel terminal:
- Prompt for host, port, username
- Create ExcelTerminal instance
- Launch terminal (blocking)

#### `start_admin.py` (~50 lines, estimated)
Launch admin panel:
- Prompt for host, port, admin username
- Create AdminPanel instance
- Launch panel (blocking)

#### `demo_bot.py` (~100 lines, estimated)
Example trading bot:
- Demonstrates TradingAPI usage
- Simple market-making strategy
- Can be run in-process or as subprocess

### `tests/` - Unit and Integration Tests

#### Test Coverage
- `test_order_book.py`: OrderBook operations (add, remove, best bid/ask, snapshot)
- `test_matching_engine.py`: Matching logic (limit, market, FIFO, price-time priority)
- `test_user_manager.py`: User state, validation, trade application, settlement
- `test_game_controller.py`: State transitions, timer, callbacks
- `test_event_logger.py`: Logging, queries, CSV export
- `test_protocol.py`: Message serialization, parsing
- `test_server_protocol_sync.py`: Server message handling
- `test_integration.py`: End-to-end scenarios
- `test_terminal_connect.py`: Terminal connection flow

## Component Relationships

### Data Flow: Order Submission

```
1. User clicks "Submit" in Excel
   ↓
2. VBA macro writes JSON to __mmg_cmds/cmd_<timestamp>.json
   ↓
3. ExcelTerminal._poll_cmd_queue() reads file
   ↓
4. ExcelTerminal.do_submit_order() called
   ↓
5. TradingAPI.submit_limit_order() builds SUBMIT_ORDER message
   ↓
6. ClientConnector.send() enqueues message to outgoing_queue
   ↓
7. ClientConnector._send_loop() sends via WebSocket
   ↓
8. ExchangeServer._handle_connection() receives message
   ↓
9. ExchangeServer._handle_submit_order() validates order
   ↓
10. UserManager.validate_order() checks cash, position limits
    ↓
11. Market.submit_order() processes order
    ↓
12. MatchingEngine.process_order() matches against book
    ↓
13. OrderBook modified (resting orders removed/added)
    ↓
14. Trades generated, UserManager.apply_trade() updates positions
    ↓
15. ExchangeServer broadcasts:
    - ORDER_ACK to submitter
    - ORDER_UPDATE to submitter (if partial fill)
    - TRADE to both parties
    - ORDER_BOOK_UPDATE to all users
    - PORTFOLIO_UPDATE to affected users
    ↓
16. ClientConnector._receive_loop() receives broadcasts
    ↓
17. ClientConnector.incoming_queue.put() enqueues messages
    ↓
18. TradingAPI._poller_loop() drains queue, invokes callbacks
    ↓
19. ExcelTerminal callbacks update cached state
    ↓
20. ExcelTerminal._poll_incoming() pushes to Excel UI
```

### Data Flow: Game Lifecycle

```
1. Admin clicks "Start Game" in Admin Panel
   ↓
2. AdminPanel dispatches ADMIN_START_GAME
   ↓
3. ExchangeServer._handle_admin_start_game()
   ↓
4. GameController.start_game() transitions WAITING → RUNNING
   ↓
5. GameController._timer_loop() starts (asyncio task)
   ↓
6. Every 1 second: GameController._on_timer_tick() callback
   ↓
7. ExchangeServer._on_timer_tick() broadcasts GAME_EVENT with remaining_seconds
   ↓
8. All clients receive timer update, refresh UI
   ↓
9. When timer reaches 0: GameController.stop_game()
   ↓
10. GameController._on_game_end() callback
    ↓
11. ExchangeServer._on_game_end() triggers settlement
    ↓
12. All markets: cancel_all_orders()
    ↓
13. UserManager.settle_all_users() computes final PnL at fair values
    ↓
14. ExchangeServer broadcasts GAME_RESULT with leaderboard
    ↓
15. GameController transitions SETTLING → FINISHED
```

## Key Design Patterns

### 1. **Layered Architecture**
- Clear separation: common → exchange → client → ui
- Each layer depends only on layers below
- No circular dependencies

### 2. **Component-Based Design**
- ExchangeServer orchestrates independent components
- Each component has single responsibility
- Components communicate via well-defined interfaces

### 3. **Request-Response Pattern**
- Client sends request with unique `request_id`
- Server echoes `request_id` in response
- Client correlates response using `request_id`
- Enables synchronous API over async WebSocket

### 4. **Observer Pattern (Callbacks)**
- TradingAPI allows callback registration for push messages
- ExcelTerminal registers callbacks for UI updates
- Decouples message reception from UI rendering

### 5. **Thread-Safe Queues**
- ClientConnector uses queues for cross-thread communication
- Main thread (Excel COM) ↔ Daemon thread (WebSocket)
- Avoids COM threading issues

### 6. **State Machine**
- GameController implements explicit state machine
- Clear state transitions with validation
- Prevents invalid operations (e.g., can't pause from WAITING)

### 7. **Dependency Injection**
- GameController receives callbacks in constructor
- ExchangeServer injects dependencies into components
- Enables testing with mock components

### 8. **Immutable Configuration**
- MarketConfig loaded once at startup
- All game rules parameterized (no hardcoded values)
- Enables different game scenarios without code changes

## File Size Summary

**Large files (>500 lines)**:
- `exchange/server.py`: 865 lines (central orchestrator)
- `excel_ui/terminal.py`: 715 lines (Excel controller)
- `exchange/user_manager.py`: 426 lines (user state & validation)
- `client/api.py`: 307 lines (synchronous API wrapper)
- `admin/admin_panel.py`: 303 lines (admin UI)

**Medium files (200-500 lines)**:
- `exchange/matching_engine.py`: 232 lines
- `client/connector.py`: 221 lines
- `exchange/order_book.py`: 219 lines
- `exchange/game_controller.py`: 183 lines
- `client/bot_runner.py`: 193 lines
- `exchange/market.py`: 169 lines

**Small files (<200 lines)**:
- `common/models.py`: 125 lines
- `exchange/event_logger.py`: 109 lines
- `common/protocol.py`: 96 lines
- `common/enums.py`: 30 lines
- `common/config.py`: 28 lines

**Total estimated codebase**: ~5,000-6,000 lines of Python (excluding tests, comments, blank lines)

## Dependencies

### External Libraries
- `websockets>=12.0` - WebSocket client/server
- `xlwings>=0.31.0` - Excel integration (Windows/Mac)
- `sortedcontainers>=2.4` - SortedDict for OrderBook
- `pytest>=7.0` - Testing framework

### Standard Library
- `asyncio` - Async WebSocket I/O
- `threading` - Background threads for polling
- `queue` - Thread-safe queues
- `dataclasses` - Data models
- `enum` - Enumerations
- `json` - Protocol serialization
- `time` - Timestamps, timers
- `pathlib` - File path handling
- `csv` - Event log export
- `logging` - Structured logging

## Configuration Files

### `examples/game_config.json`
Sample game configuration:
- 2 instruments (STOCK_A, STOCK_B)
- 5-minute game duration
- $100,000 initial capital
- Position limit: 100 shares
- Order size limit: 50 shares
- Tick size: 1, Lot size: 1
- Anonymous order book
- Price bounds: 1-999,999

## Testing Strategy

### Unit Tests
- Test individual components in isolation
- Mock dependencies (e.g., OrderBook for MatchingEngine tests)
- Focus on edge cases, boundary conditions

### Integration Tests
- Test component interactions
- End-to-end order submission flow
- Game lifecycle scenarios
- Settlement calculations

### Test Fixtures
- Sample MarketConfig
- Pre-populated OrderBook
- Mock WebSocket connections
- Sample user states

## Future Extensibility

### Adding New Instruments
1. Update `game_config.json` with new instrument
2. No code changes required (fully parameterized)

### Adding New Order Types
1. Add enum value to `OrderType` in `common/enums.py`
2. Implement matching logic in `matching_engine.py`
3. Update validation in `user_manager.py`

### Adding New Message Types
1. Add enum value to `MessageType` in `common/protocol.py`
2. Add handler in `exchange/server.py`
3. Add API method in `client/api.py`

### Adding New UI Clients
1. Create new client using `ClientConnector` + `TradingAPI`
2. Register callbacks for push messages
3. Implement UI rendering logic
4. No server changes required (protocol-agnostic)

## Performance Considerations

### OrderBook Operations
- `add_order()`: O(log n) for SortedDict insertion
- `remove_order()`: O(1) lookup + O(log n) removal
- `get_best_bid/ask()`: O(1) (SortedDict maintains sorted order)

### Matching Engine
- Limit order matching: O(k) where k = number of matched orders
- Market order matching: O(k) where k = number of matched orders
- Worst case: O(n) where n = total orders in book (full sweep)

### Broadcasting
- O(m) where m = number of connected clients
- Each broadcast sends to all connections (no filtering)
- WebSocket async I/O prevents blocking

### Memory Usage
- OrderBook: O(n) where n = number of resting orders
- UserManager: O(u * i) where u = users, i = instruments
- EventLogger: O(e) where e = total events (grows unbounded)

## Deployment Notes

### Server Deployment
- Single-process, single-threaded (asyncio event loop)
- No database required (all state in memory)
- Suitable for classroom/lab environment (10-50 concurrent users)
- Not designed for production scale

### Client Deployment
- Excel terminal requires Windows or Mac with Excel installed
- xlwings add-in not required (VBA command queue approach)
- Bot runner supports both in-process and subprocess execution

### Network Requirements
- WebSocket connection (ws://, not wss://)
- Default port: 8765
- No authentication (username-based identification only)
- Suitable for trusted local network only
