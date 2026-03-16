# MMG Architecture

## System Overview

MMG (Market Making Game) is a real-time educational trading simulation platform built on a client-server architecture using WebSocket for bidirectional communication. The system simulates a limit order book exchange where multiple users can trade instruments simultaneously under configurable game rules.

## High-Level Architecture

```
┌─────────────────────────────────────────────────────────────────┐
│                         CLIENT LAYER                             │
├──────────────┬──────────────┬──────────────┬────────────────────┤
│ Excel        │ Admin Panel  │ Bot Runner   │ Python API         │
│ Terminal     │ (Game Master)│ (Automated)  │ (Direct)           │
└──────┬───────┴──────┬───────┴──────┬───────┴────────┬───────────┘
       │              │              │                │
       └──────────────┴──────────────┴────────────────┘
                      │
              ┌───────▼────────┐
              │  ClientConnector│  (WebSocket client, background thread)
              │  + TradingAPI   │  (Sync wrapper with request-response)
              └───────┬─────────┘
                      │
                      │ WebSocket (JSON protocol)
                      │
              ┌───────▼─────────┐
              │ ExchangeServer  │  (Central orchestrator)
              └───────┬─────────┘
                      │
       ┌──────────────┼──────────────┐
       │              │              │
┌──────▼──────┐ ┌────▼─────┐ ┌─────▼──────┐
│   Markets   │ │  User    │ │   Game     │
│ (per-symbol)│ │ Manager  │ │ Controller │
└──────┬──────┘ └────┬─────┘ └─────┬──────┘
       │             │              │
┌──────▼──────┐ ┌────▼─────┐ ┌─────▼──────┐
│ OrderBook   │ │UserState │ │EventLogger │
│ + Matching  │ │Positions │ │(Audit log) │
│   Engine    │ │Cash/PnL  │ │            │
└─────────────┘ └──────────┘ └────────────┘
```

## Core Components

### 1. Exchange Server (`exchange/server.py`)

**Role**: Central orchestrator managing all game state and WebSocket connections.

**Responsibilities**:
- Accept and manage WebSocket connections (multiple per user)
- Route incoming messages to appropriate handlers
- Validate orders before submission
- Coordinate order lifecycle: validate → match → apply → broadcast
- Delegate game lifecycle to GameController
- Broadcast updates to all connected clients
- Trigger settlement at game end

**Key Methods**:
- `_handle_connection()` - WebSocket connection handler
- `_handle_submit_order()` - Order submission pipeline
- `_handle_cancel_order()` - Order cancellation
- `_broadcast_*()` - Push updates to clients

### 2. Market (`exchange/market.py`)

**Role**: Per-instrument container binding OrderBook + MatchingEngine.

**Responsibilities**:
- Manage one tradeable instrument
- Process order submissions (delegate to matching engine)
- Track market statistics (last price, volume, high/low)
- Handle order cancellations
- Provide order book snapshots

**Key Data**:
- `order_book: OrderBook` - Sorted bid/ask book
- `matching_engine: MatchingEngine` - Matching logic
- `last_trade_price`, `total_volume`, `high_price`, `low_price`

### 3. OrderBook (`exchange/order_book.py`)

**Role**: Sorted bid/ask book with FIFO price-time priority.

**Data Structure**:
```python
bids: SortedDict[int, deque[Order]]  # price → FIFO queue (ascending)
asks: SortedDict[int, deque[Order]]  # price → FIFO queue (ascending)
orders_by_id: dict[int, Order]       # O(1) lookup for cancellation
```

**Key Operations**:
- `add_order()` - Insert resting order at price level
- `remove_order()` - Cancel by order_id
- `get_best_bid()` / `get_best_ask()` - Top of book
- `get_snapshot()` - Full depth snapshot (anonymous or attributed)

**Design Notes**:
- Bids sorted ascending, iterate with `reversed()` for best bid first
- Asks sorted ascending, iterate forward for best ask first
- Empty price levels removed immediately
- FIFO within each price level using `deque`

### 4. MatchingEngine (`exchange/matching_engine.py`)

**Role**: Stateless price-time priority (FIFO) order matching.

**Algorithm**:
- **Limit orders**: Match against opposite side while price crosses, rest remainder
- **Market orders**: Match at any price, never rest in book
- **Trade price**: Always the RESTING order's price (maker price)
- **Matching priority**: Price first, then time (FIFO within price level)

**Key Logic**:
```
For incoming BUY limit order at price P:
  while order.remaining > 0:
    best_ask = get_best_ask()
    if best_ask is None or best_ask.price > P:
      break  # no more matchable asks
    fill_qty = min(order.remaining, best_ask.remaining)
    execute_trade(price=best_ask.price, qty=fill_qty)
    update order and resting order status
    if resting fully filled: remove from book
  if order.remaining > 0:
    add order to bid side
```

### 5. UserManager (`exchange/user_manager.py`)

**Role**: Central authority for all user state and validation.

**Responsibilities**:
- User registration (username → user_id assignment)
- Order validation (cash, position limits, price/qty rules)
- Trade application (update cash & positions for both parties)
- Position tracking with cost basis (FIFO accounting)
- Realized/unrealized PnL calculation
- Settlement (compute final PnL at fair values)

**UserState Structure**:
```python
user_id: int
username: str
cash: int                                    # Current liquid cash
positions: dict[str, PositionInfo]           # symbol → position
open_orders: dict[int, Order]                # order_id → Order
trades: list[Trade]                          # Trade history
realized_pnl: int                            # Closed position PnL
```

**Validation Rules**:
- Buy orders: `price * quantity <= available_cash`
- Sell orders: `quantity <= current_position + position_limit`
- Position limits: `-position_limit <= net_position <= +position_limit`
- Price bounds: `min_price <= price <= max_price`
- Quantity: `quantity % lot_size == 0`, `quantity <= order_size_limit`

**PnL Accounting**:
- **Opening trades**: Accumulate cost basis
- **Closing trades**: Realize PnL = (exit_price - avg_cost) × close_qty
- **Unrealized PnL**: (reference_price - avg_cost) × current_position
- **Settlement**: Close all positions at fair_value

### 6. GameController (`exchange/game_controller.py`)

**Role**: Game lifecycle state machine and countdown timer.

**State Machine**:
```
WAITING ──start──→ RUNNING ──pause──→ PAUSED
                     │                  │
                     │ resume ←─────────┘
                     │
                     ├──stop──→ SETTLING → FINISHED
                     └──timer──→ SETTLING → FINISHED
```

**Responsibilities**:
- Manage game state transitions
- Run countdown timer (async task, broadcasts every 1 second)
- Pause/resume timer (accumulate elapsed time)
- Trigger settlement callback when time expires or admin stops

**Key Methods**:
- `start_game()` - WAITING → RUNNING, launch timer
- `pause_game()` - RUNNING → PAUSED, freeze timer
- `resume_game()` - PAUSED → RUNNING, resume timer
- `stop_game()` - RUNNING → SETTLING → FINISHED, trigger settlement

### 7. EventLogger (`exchange/event_logger.py`)

**Role**: Append-only audit log for the entire game session.

**Log Entry Types**:
- `ORDER` - New order submission
- `TRADE` - Trade execution
- `CANCEL` - Order cancellation
- `EVENT` - Game events (start, pause, news injection)
- `GAME` - Game lifecycle events

**Uses**:
- Admin panel trade log viewer
- Post-game analysis
- CSV export for research

## Client Architecture

### 1. ClientConnector (`client/connector.py`)

**Role**: Async WebSocket client running in background daemon thread.

**Threading Model**:
- **Main thread**: User code (Excel, bot, CLI)
- **Daemon thread**: asyncio event loop + WebSocket
- **Communication**: Thread-safe queues
  - `outgoing_queue`: Main → WebSocket
  - `incoming_queue`: WebSocket → Main

**Lifecycle**:
```python
connector = ClientConnector(host, port, username)
connector.start()          # Launch daemon thread
connector.send({...})      # Enqueue outgoing message
msgs = connector.poll()    # Drain incoming messages
connector.stop()           # Clean shutdown
```

### 2. TradingAPI (`client/api.py`)

**Role**: High-level synchronous API wrapping ClientConnector.

**Features**:
- **Blocking calls**: `submit_limit_order()`, `cancel_order()`, etc.
- **Request-response correlation**: Uses `request_id` for pairing
- **Callback registry**: Register handlers for async push messages
- **Background poller**: Daemon thread drains incoming queue, routes messages

**Usage Pattern**:
```python
api = TradingAPI()
api.connect(host, port, username)
result = api.submit_limit_order("STOCK_A", "BUY", price=100, qty=10)
api.register_callback(MessageType.TRADE, on_trade_handler)
```

### 3. Excel Terminal (`excel_ui/terminal.py`)

**Role**: Top-level controller for Excel-based trading terminal.

**Architecture**:
- **Main thread**: Excel COM setup, workbook save
- **Daemon thread**: UI refresh loop + command queue polling
- **VBA command queue**: Button clicks write JSON files, daemon reads and dispatches

**UI Components** (managed by `UIManager`):
- Connection panel (host, port, username)
- Order entry panel (symbol, side, type, price, quantity)
- Order book display (15 levels per side)
- Portfolio display (cash, positions, PnL)
- Open orders table
- Recent trades log
- Bot control panel (script path, start/stop)
- Game timer and status

**Button Mechanism**:
- VBA macros write `__mmg_cmds/cmd_<timestamp>.json`
- Daemon thread polls directory, parses commands, executes actions
- Avoids unreliable RunPython callbacks

### 4. Admin Panel (`admin/admin_panel.py`)

**Role**: Game Master interface for game control and monitoring.

**Features**:
- Game control buttons (Start, Pause, Resume, Stop)
- User monitoring table (all users' cash, positions, PnL)
- Global trade log viewer
- Event injection (broadcast text messages)
- Game timer display

**Admin Commands** (via `AdminClient`):
- `ADMIN_START_GAME` - Start the game
- `ADMIN_PAUSE_GAME` - Pause the game
- `ADMIN_RESUME_GAME` - Resume the game
- `ADMIN_STOP_GAME` - Stop and settle
- `ADMIN_INJECT_EVENT` - Broadcast news/events

### 5. BotRunner (`client/bot_runner.py`)

**Role**: Execute user-provided trading bot scripts.

**Execution Modes**:
1. **In-process Python**: Load `.py` script in background thread, share TradingAPI
2. **Subprocess**: Launch `.exe` or `.py` as child process, independent connection

**Bot Interface**:
```python
def run(api: TradingAPI):
    # Bot logic here
    api.submit_limit_order("STOCK_A", "BUY", price=100, qty=10)
```

## Protocol Design

### Message Envelope

Every WebSocket message is a JSON frame:
```json
{
  "type": "SUBMIT_ORDER",
  "payload": { ... },
  "timestamp": 1234567890.123,
  "request_id": "req-abc123"
}
```

### Message Types

**Client → Server**:
- `CONNECT` - Initial handshake
- `SUBMIT_ORDER` - Submit limit/market order
- `CANCEL_ORDER` - Cancel by order_id
- `CANCEL_ALL` - Cancel all user's orders
- `GET_ORDER_BOOK` - Request order book snapshot
- `GET_MY_ORDERS` - Request open orders
- `GET_PORTFOLIO` - Request portfolio

**Server → Client**:
- `CONNECT_ACK` - Connection acknowledged (includes user_id)
- `INITIAL_SYNC` - Full state snapshot on connect
- `ORDER_ACK` - Order submission acknowledged
- `ORDER_UPDATE` - Order status change (fill, cancel)
- `CANCEL_ACK` - Cancellation acknowledged
- `ORDER_BOOK_UPDATE` - Order book changed
- `TRADE` - Trade executed
- `PORTFOLIO_UPDATE` - Portfolio changed
- `GAME_EVENT` - Game state change or news
- `GAME_RESULT` - Final settlement results
- `ERROR` - Error response

**Admin → Server**:
- `ADMIN_START_GAME`, `ADMIN_PAUSE_GAME`, `ADMIN_RESUME_GAME`, `ADMIN_STOP_GAME`
- `ADMIN_INJECT_EVENT` - Broadcast custom event
- `ADMIN_GET_STATUS` - Request full game status

### Request-Response Correlation

- Client generates unique `request_id` for each request
- Server echoes `request_id` in response
- Client blocks on `threading.Event` until matching response arrives
- Enables synchronous API on top of async WebSocket

## Design Patterns

### 1. State Machine Pattern
- **GameController**: Explicit state transitions with guards
- States: WAITING → RUNNING ⇄ PAUSED → SETTLING → FINISHED

### 2. Observer/Callback Pattern
- **TradingAPI**: Callback registry for async push messages
- **ExchangeServer**: Broadcast updates to all connected clients

### 3. Command Pattern
- **Protocol messages**: Each message type is a command with payload
- **VBA command queue**: Button clicks → JSON commands → action dispatch

### 4. Repository Pattern
- **UserManager**: Central authority for user state, encapsulates validation logic
- **EventLogger**: Append-only repository for audit trail

### 5. Strategy Pattern
- **MatchingEngine**: Stateless matching logic, operates on OrderBook
- Separates matching algorithm from order book data structure

### 6. Facade Pattern
- **TradingAPI**: Simple synchronous interface over complex async WebSocket
- **Market**: Unified interface for OrderBook + MatchingEngine + statistics

## Data Flow

### Order Submission Flow

```
1. User clicks "Submit" in Excel
   ↓
2. VBA writes cmd_*.json to __mmg_cmds/
   ↓
3. ExcelTerminal._poll_cmd_queue() reads file
   ↓
4. ExcelTerminal.do_submit_order() calls api.submit_limit_order()
   ↓
5. TradingAPI._send_and_wait() sends SUBMIT_ORDER, blocks on Event
   ↓
6. ClientConnector.outgoing_queue → WebSocket → ExchangeServer
   ↓
7. ExchangeServer._handle_submit_order():
   a. Validate order (UserManager.validate_order)
   b. Create Order object
   c. Submit to Market.submit_order()
   d. MatchingEngine.process_order() → list[Trade]
   e. UserManager.apply_trade() for each trade
   f. Broadcast ORDER_ACK, TRADE, ORDER_BOOK_UPDATE, PORTFOLIO_UPDATE
   ↓
8. ClientConnector.incoming_queue ← WebSocket ← ExchangeServer
   ↓
9. TradingAPI._poller_loop() routes ORDER_ACK to pending request
   ↓
10. Event.set(), api.submit_limit_order() returns result
   ↓
11. ExcelTerminal._poll_incoming() processes callbacks, updates UI
```

### Trade Execution Flow

```
1. MatchingEngine.process_order(book, incoming_order)
   ↓
2. Match against opposite side (price-time priority)
   ↓
3. For each match:
   a. _execute_match(incoming, resting, price, qty)
   b. Update filled_quantity, status for both orders
   c. Create Trade object
   d. Remove fully filled resting order from book
   ↓
4. If incoming has remainder and is LIMIT:
   a. Add to book (bid or ask side)
   ↓
5. Return list[Trade]
   ↓
6. Market._update_stats(trade) for each trade
   ↓
7. ExchangeServer applies trades:
   a. UserManager.apply_trade(buyer, seller, trade)
   b. Update cash, positions, realized PnL
   c. Update open_orders status
   d. EventLogger.log_trade()
   ↓
8. Broadcast to all clients:
   a. TRADE (global)
   b. ORDER_UPDATE (buyer, seller)
   c. PORTFOLIO_UPDATE (buyer, seller)
   d. ORDER_BOOK_UPDATE (all)
```

## Configuration System

### MarketConfig (`common/models.py`)

**Complete game configuration** — every rule is a parameter:

```python
instruments: list[InstrumentConfig]  # 1-5 tradeable symbols
game_duration_seconds: int           # Game length
initial_capital: int                 # Starting cash
position_limit: int                  # Max net position per instrument
order_size_limit: int                # Max order quantity
tick_size: int                       # Price increment
lot_size: int                        # Quantity increment
anonymous_orderbook: bool            # Hide user IDs in order book
min_price: int                       # Price floor
max_price: int                       # Price ceiling
admin_username: str                  # Admin user identifier
host: str                            # Server host
port: int                            # Server port
```

**Serialization**:
- `to_json()` / `from_json()` - Load/save config files
- `public_dict()` - Config safe to send to users (excludes fair values)

### InstrumentConfig

```python
symbol: str          # e.g. "STOCK_A"
fair_value: int      # Hidden until settlement
description: str     # Optional flavor text
```

## Threading Model

### ExchangeServer
- **Main thread**: asyncio event loop
- **WebSocket tasks**: One per connection (async)
- **Timer task**: GameController._timer_loop() (async)

### ClientConnector
- **Main thread**: User code (Excel, bot)
- **Daemon thread**: asyncio event loop + WebSocket

### TradingAPI
- **Main thread**: User code
- **Daemon thread**: _poller_loop() (routes incoming messages)

### ExcelTerminal
- **Main thread**: Excel COM setup
- **Daemon thread**: _poll_loop() (UI refresh + command queue)
- **Daemon thread**: ClientConnector (WebSocket)
- **Daemon thread**: TradingAPI poller

### BotRunner
- **Daemon thread**: In-process bot execution
- **Subprocess**: Independent process for .exe bots

## Key Design Decisions

### 1. Synchronous API over Async WebSocket
- **Rationale**: Excel VBA and simple bots need blocking calls
- **Implementation**: Request-response correlation with threading.Event
- **Trade-off**: Slight latency overhead, but much simpler for users

### 2. VBA Command Queue (JSON files)
- **Rationale**: xlwings RunPython callbacks are unreliable
- **Implementation**: VBA writes JSON, Python polls directory
- **Trade-off**: Slight latency (~200ms), but 100% reliable

### 3. Multiple Connections Per User
- **Rationale**: Support Excel + bot simultaneously
- **Implementation**: Server tracks `connections: dict[int, list[WebSocket]]`
- **Trade-off**: More complex broadcast logic, but enables bot support

### 4. Anonymous Order Book (configurable)
- **Rationale**: Prevent front-running in educational setting
- **Implementation**: `get_snapshot(anonymous=True)` strips user IDs
- **Trade-off**: Less transparency, but fairer for beginners

### 5. Integer Prices and Quantities
- **Rationale**: Avoid floating-point precision issues
- **Implementation**: All prices/quantities are `int`, tick_size enforced
- **Trade-off**: Less flexible, but eliminates rounding errors

### 6. Stateless MatchingEngine
- **Rationale**: Separation of concerns, easier testing
- **Implementation**: All state in OrderBook, engine operates on it
- **Trade-off**: Slightly more coupling, but cleaner architecture

### 7. Append-Only EventLogger
- **Rationale**: Complete audit trail for post-game analysis
- **Implementation**: All events logged with timestamp
- **Trade-off**: Memory usage grows, but enables research use cases

## Performance Considerations

### Order Book Operations
- **Add order**: O(log n) for SortedDict insertion + O(1) for deque append
- **Remove order**: O(1) for dict lookup + O(n) for deque scan (rare)
- **Get best bid/ask**: O(1) with SortedDict
- **Match order**: O(k) where k = number of matches (typically small)

### Broadcasting
- **Trade broadcast**: O(n) where n = number of connected clients
- **Optimization**: Async send to all connections in parallel
- **Bottleneck**: Large number of simultaneous trades

### Excel UI Refresh
- **Polling interval**: 200ms (configurable)
- **Bottleneck**: COM calls to Excel (slow)
- **Optimization**: Batch updates, only refresh changed cells

### WebSocket Message Size
- **Limit**: 1 MB per message
- **Typical**: Order book snapshot ~10-50 KB
- **Optimization**: Anonymous mode reduces payload size

## Security Considerations

### Authentication
- **Current**: Username-only (no password)
- **Rationale**: Educational setting, trusted users
- **Future**: Add password authentication for production

### Validation
- **Server-side**: All order validation in UserManager
- **Client-side**: None (UI hints only)
- **Rationale**: Never trust client input

### Fair Value Protection
- **Hidden**: fair_value not sent to clients until settlement
- **Implementation**: `public_dict()` excludes fair values
- **Rationale**: Prevent cheating in educational game

### Position Limits
- **Enforced**: Server validates position limits on every order
- **Rationale**: Prevent excessive risk-taking

## Extensibility Points

### 1. New Order Types
- Add to `OrderType` enum
- Implement matching logic in `MatchingEngine`
- Update validation in `UserManager`

### 2. New Instruments
- Add to `MarketConfig.instruments`
- Server creates `Market` instance automatically
- No code changes required

### 3. Custom Events
- Use `ADMIN_INJECT_EVENT` to broadcast custom messages
- Clients receive via `GAME_EVENT` callback
- Enables news injection, market shocks, etc.

### 4. Alternative UIs
- Implement new client using `TradingAPI`
- Examples: Web UI, mobile app, CLI
- Protocol is UI-agnostic

### 5. Post-Game Analysis
- Export `EventLogger` to CSV
- Parse trade log for research
- Compute custom metrics (Sharpe ratio, etc.)

## Testing Strategy

### Unit Tests
- `test_order_book.py` - OrderBook operations
- `test_matching_engine.py` - Matching logic
- `test_user_manager.py` - Validation and PnL
- `test_game_controller.py` - State machine
- `test_protocol.py` - Message serialization

### Integration Tests
- `test_integration.py` - Full order lifecycle
- `test_server_protocol_sync.py` - Client-server communication
- `test_terminal_connect.py` - Excel terminal connection

### Manual Testing
- `scripts/demo_bot.py` - Sample bot for testing
- `examples/game_config.json` - Test configuration
