# MMG -- Market Making Game: Memory Bank

> **Last Updated**: 2026-03-16 | **Tests**: ✅ 48 passing (`python -m pytest tests/ -q`)
>
> ### 📊 Current Status
> - ✅ All core logic implemented -- exchange, matching, user management, WebSocket
> - ✅ Excel UI designed, VBA button mechanism operational (debugged 2026-03-14/15)
> - ✅ Admin panel working -- game control, user monitoring, event injection
> - ❌ **Active Issue**: User terminal live display not syncing after game starts --
>   order book, game state, my orders, my trades, and global trades remain stale. See §10.2.

---

## 1. Project Overview

A multi-user **Market Making Game** platform where:

- Each user interacts via an **Excel workbook** (one workbook = one user terminal)
- A central **Exchange Server** handles order matching, portfolio management, and game state
- Users can trade **manually** (Excel buttons) or via **Python bots**
- Supports **1-5 instruments** per game, each with a hidden fair value revealed at settlement
- Up to **5 concurrent users**, localhost-first design
- A **Game Master / Admin panel** controls the game lifecycle and can inject market events

---

## 2. Confirmed Design Decisions

### Game Rules
- **Instruments**: 1-5 per game; each has a symbol + hidden fair value (int, revealed at settlement)
- **Price**: positive integer; `tick_size` and `lot_size` are configurable (default: 1)
- **Order types**: LIMIT, MARKET, CANCEL; no IOC/FOK
- **Order book**: full-depth; configurable anonymity (`anonymous_orderbook: bool`)
- **Settlement**: cancel all open orders -> mark positions at fair value -> rank by final PnL
- **PnL formula**: `(cash + sum(position_i * fair_value_i)) - initial_capital`

### Technical Constraints
- **Scale**: <=5 concurrent users, single machine (Phase 1: localhost)
- **Security**: full-trust model, no sandboxing required
- **Admin**: identified by `admin_username` in config; cannot trade, only controls the game
- **Bots**: in-process thread (shares connection) or subprocess (reconnects as same user)
- **Platform**: Microsoft Excel + xlwings on Windows

---

## 3. Architecture

### 3.1 System Overview

```
+-------------------------------------------------------------------+
|                    Exchange Server (asyncio)                       |
|                                                                   |
|  +------------------+   +-------------------------------+        |
|  | GameController   |   | Market (x N instruments)      |        |
|  | - start/pause/   |   |  +-----------+ +----------+   |        |
|  |   stop/settle    |   |  | OrderBook | | Matching |   |        |
|  | - async timer    |   |  | bids/asks | | Engine   |   |        |
|  +------------------+   +-------------------------------+        |
|                                                                   |
|  +------------------+   +---------------+  +--------------+      |
|  | UserManager      |   | EventLogger   |  | WebSocket    |      |
|  | - portfolios     |   | - trade log   |  | Server       |      |
|  | - positions/PnL  |   | - order log   |  | (port 8765)  |      |
|  | - settlement     |   | - events      |  | - broadcast  |      |
|  +------------------+   +---------------+  +--------------+      |
+-------------------------------------------------------------------+
                                  | WebSocket (JSON)
              +-------------------+-------------------+
              |                   |                   |
       +-----------+       +-----------+       +-----------+
       | Terminal  |       | Terminal  |       |   Admin   |
       | User #1   |       | User #2   |       |   Panel   |
       | (Excel)   |       | (Excel)   |       | (Excel /  |
       | 3 threads |       | 3 threads |       |   CLI)    |
       +-----------+       +-----------+       +-----------+
```

### 3.2 Core Components

| Component | Responsibility |
|-----------|----------------|
| **ExchangeServer** | WebSocket server, message routing, owns all state |
| **GameController** | Game lifecycle: start/pause/resume/stop/settle, async timer |
| **Market** | Per-instrument: one OrderBook + MatchingEngine |
| **OrderBook** | Sorted bid/ask books, full-depth visibility |
| **MatchingEngine** | Price-time (FIFO) matching for limit & market orders |
| **UserManager** | Cash, positions, PnL, validation, settlement ranking |
| **EventLogger** | Append-only log of all orders/trades/events |
| **ClientConnector** | User-side WebSocket client (background asyncio thread) |
| **ExcelTerminal** | Main controller: layout, VBA buttons, polling, COM writes |
| **BotRunner** | Loads/runs user Python scripts in-process or as subprocess |
| **AdminPanel** | Game Master: monitor users, control game, inject events |

### 3.3 Matching Logic (Price-Time Priority / FIFO)

```
LIMIT BUY at price P:
  1. Match against asks with price <= P (ascending price, then time)
  2. Remaining quantity rests in bid book at P

LIMIT SELL at price P:
  1. Match against bids with price >= P (descending price, then time)
  2. Remaining quantity rests in ask book at P

MARKET BUY/SELL:
  1. Take best opposite-side orders until filled
  2. If insufficient liquidity: fill what's available, cancel remainder
  3. Market orders NEVER rest in the book

Trade price = the resting order's price (not the aggressor's)
```

### 3.4 Settlement

When the game timer expires:
1. Cancel all open orders across all instruments
2. `unrealized_pnl_i = position_i * fair_value_i` for each instrument
3. `final_PnL = (cash + sum(unrealized_pnl_i)) - initial_capital`
4. Rank users by final PnL; broadcast results to all terminals

### 3.5 Validation Rules (Server-Side)

| Rule | Check |
|------|-------|
| Price | `price > 0`, `price % tick_size == 0`, `min_price <= price <= max_price` |
| Quantity | `qty > 0`, `qty % lot_size == 0`, `qty <= order_size_limit` |
| Position | `abs(current_position + qty) <= position_limit` |
| Capital | Buy limit: `available_cash >= price * qty` (reserves cash for open buys) |
| Game state | Orders only accepted when `RUNNING` |
| Ownership | Cancel only by the order's owner |

### 3.6 Threading Model

```
User Terminal Process (one per user):

  Main thread (startup only):
    - xw.App(), setup Excel layout, inject VBA, save .xlsm, connect
    - After launch(): sleeps in `while True: sleep(1)`

  Daemon thread -- Polling loop (_poll_loop):
    - Calls pythoncom.CoInitialize() at thread start  <-- COM-safe
    - Every ~100 ms: reads VBA command files (_poll_cmd_queue)
    - Every ~100 ms: pushes Python caches to Excel cells (_poll_incoming)
    - Handles layout rebuild when new instruments arrive (_layout_dirty flag)

  Daemon thread -- WebSocket / asyncio:
    - Receives server messages, updates Python-side caches ONLY
    - Callbacks: _on_order_book_update, _on_order_update, _on_trade, etc.
    - NEVER calls Excel COM (wrong thread / no COM initialization)

Key invariant: All Excel COM calls happen exclusively on the polling daemon thread.
               WebSocket callbacks only update Python dicts/lists.
```

---

## 4. Communication Protocol

### 4.1 Message Envelope

```json
{
  "type": "MESSAGE_TYPE",
  "payload": { ... },
  "timestamp": 1709500000.123,
  "request_id": "optional-uuid"
}
```

### 4.2 Client -> Server

| Type | Payload | Description |
|------|---------|-------------|
| `CONNECT` | `{username}` | Register or reconnect |
| `SUBMIT_ORDER` | `{symbol, side, order_type, price?, quantity}` | Place order |
| `CANCEL_ORDER` | `{order_id}` | Cancel specific order |
| `CANCEL_ALL` | `{symbol?}` | Cancel all open orders (optional: per instrument) |
| `GET_ORDER_BOOK` | `{symbol}` | Request full book snapshot |
| `GET_MY_ORDERS` | `{}` | Request open orders |
| `GET_PORTFOLIO` | `{}` | Request portfolio |

### 4.3 Server -> Client

| Type | Payload | Description |
|------|---------|-------------|
| `CONNECT_ACK` | `{user_id, game_state, instruments, config}` | Connection accepted |
| `INITIAL_SYNC` | `{order_books, portfolio, open_orders, game_state, ...}` | Full state on connect |
| `ORDER_ACK` | `{order_id, status, message}` | Order accepted/rejected |
| `ORDER_UPDATE` | `{order_id, filled_qty, remaining_qty, status}` | Fill notification |
| `CANCEL_ACK` | `{order_id, status}` | Cancellation result |
| `ORDER_BOOK_UPDATE` | `{symbol, bids, asks, timestamp}` | Full book snapshot (broadcast) |
| `TRADE` | `{trade_id, symbol, price, qty, aggressor_side, buyer_id?, seller_id?}` | Trade (broadcast) |
| `PORTFOLIO_UPDATE` | `{cash, positions, unrealized_pnl, realized_pnl}` | User-specific |
| `GAME_EVENT` | `{event_type, message, game_state, remaining_seconds}` | State changes + timer |
| `GAME_RESULT` | `{rankings, your_pnl, settlement_prices}` | Final results |
| `ERROR` | `{code, message, request_id?}` | Error response |

### 4.4 Admin-Only (Client -> Server)

| Type | Description |
|------|-------------|
| `ADMIN_START_GAME` / `ADMIN_STOP_GAME` | Start or end the game |
| `ADMIN_PAUSE_GAME` / `ADMIN_RESUME_GAME` | Pause or resume trading |
| `ADMIN_INJECT_EVENT` | Broadcast news/event text to all users |
| `ADMIN_GET_STATUS` | Full system status snapshot |

---

## 5. File Structure

```
MMG/
+-- exchange/               # Exchange server
|   +-- server.py           # ExchangeServer: WebSocket + routing + state (~865 lines)
|   +-- matching_engine.py  # FIFO price-time matching
|   +-- order_book.py       # SortedDict bid/ask data structure
|   +-- order.py            # Order dataclass
|   +-- trade.py            # Trade dataclass
|   +-- market.py           # Per-instrument container + stats (last/high/low/volume)
|   +-- user_manager.py     # Cash, positions, PnL, settlement
|   +-- game_controller.py  # State machine + async countdown timer
|   +-- event_logger.py     # Append-only log + CSV export
|
+-- client/                 # Client library
|   +-- connector.py        # Async WebSocket client (background asyncio thread)
|   +-- api.py              # Sync TradingAPI wrapping connector
|   +-- bot_runner.py       # In-process thread + subprocess bot execution
|
+-- excel_ui/               # User terminal
|   +-- terminal.py         # ExcelTerminal: lifecycle, polling loop, VBA command queue
|   +-- ui_manager.py       # Cell layout, formatting, update methods, shape buttons
|   +-- handlers.py         # Button click handler dispatch
|
+-- admin/                  # Admin / Game Master
|   +-- admin_client.py     # AdminClient: 6 admin commands
|   +-- admin_panel.py      # Excel UI (command-cell poll) + CLI fallback
|
+-- common/                 # Shared definitions
|   +-- protocol.py         # MessageType enum, build/parse messages
|   +-- models.py           # MarketConfig, InstrumentConfig, PositionInfo
|   +-- enums.py            # OrderSide, OrderType, OrderStatus, GameState
|   +-- config.py           # Default constants (ports, intervals, display limits)
|
+-- scripts/                # Entry points
|   +-- start_exchange.py   # Launch exchange server (w/ missing-dep diagnostics)
|   +-- start_terminal.py   # Launch user terminal (Excel)
|   +-- start_admin.py      # Launch admin panel (--cli flag for CLI mode)
|   +-- demo_bot.py         # Example market-making bot (mid-spread strategy)
|   +-- excel_bridge.py     # CLI tool: write VBA command files for manual testing
|
+-- tests/                  # 48 tests, all passing
|   +-- test_order_book.py
|   +-- test_matching_engine.py
|   +-- test_user_manager.py
|   +-- test_protocol.py
|   +-- test_game_controller.py
|   +-- test_event_logger.py
|   +-- test_integration.py          # End-to-end: two users, crossing orders
|   +-- test_server_protocol_sync.py # INITIAL_SYNC payload + open-order restoration
|   +-- test_terminal_connect.py     # Terminal reconnect path
|   +-- test_vba_button.py           # 30 tests: VBA cmd queue, dispatch, code gen
|
+-- examples/
|   +-- game_config.json    # Example game configuration
+-- README.md               # 14-section engineering doc
+-- MEMORY_BANK.md          # This file
+-- requirements.txt
```

---

## 6. Key Class Designs

### 6.1 Configuration

```python
@dataclass
class InstrumentConfig:
    symbol: str              # e.g. "STOCK_A"
    fair_value: int          # Hidden until settlement
    description: str = ""

@dataclass
class MarketConfig:
    instruments: list[InstrumentConfig]
    game_duration_seconds: int = 300
    initial_capital: int = 100_000
    position_limit: int = 100
    order_size_limit: int = 50
    tick_size: int = 1
    lot_size: int = 1
    anonymous_orderbook: bool = True
    min_price: int = 1
    max_price: int = 999_999
    admin_username: str = "ADMIN"
    host: str = "localhost"
    port: int = 8765

@dataclass
class PositionInfo:
    quantity: int = 0
    total_cost: int = 0      # Cumulative cost basis (sum of price*qty for entries)
    @property avg_cost -> float  # total_cost / abs(quantity)
```

### 6.2 Order & Trade

```python
@dataclass
class Order:
    order_id: int            # Server-assigned auto-incrementing int
    user_id: int             # Server-assigned numeric ID
    symbol: str
    side: OrderSide          # BUY | SELL
    order_type: OrderType    # LIMIT | MARKET
    price: int | None        # None for MARKET orders
    quantity: int
    filled_quantity: int = 0
    status: OrderStatus = OrderStatus.OPEN
    # Properties: remaining_quantity, is_active

@dataclass
class Trade:
    trade_id: int
    symbol: str
    price: int               # Resting order's price
    quantity: int
    buyer_id: int
    seller_id: int
    aggressor_side: OrderSide
    timestamp: float
```

### 6.3 User State

```python
@dataclass
class UserState:
    user_id: int             # Server-assigned (0 = admin)
    username: str            # User-chosen display name
    cash: int
    positions: dict[str, PositionInfo]
    open_orders: dict[int, Order]
    realized_pnl: int = 0
    is_admin: bool = False
    # reserved_cash  = sum(price * qty) for all open buy limit orders
    # available_cash = cash - reserved_cash
```

### 6.4 Key Data Flow

```
User clicks button
  --> VBA macro writes cmd_<timestamp>.json to __mmg_cmds_<user>/
  --> _poll_cmd_queue() reads + deletes file
  --> _execute_vba_command() dispatches to do_connect() / do_submit_order() / etc.
  --> TradingAPI sends WebSocket message to Exchange

Exchange processes order
  --> Sends ORDER_BOOK_UPDATE, ORDER_UPDATE, TRADE, GAME_EVENT to all clients
  --> WebSocket callback (asyncio thread): updates Python cache only
  --> _poll_incoming() (daemon thread, COM-safe): writes cache to Excel cells
```

---

## 7. Excel UI Layout

```
Sheet: "Trading"
+-----------------------------------------------------------+
| Rows 1-3: CONNECTION PANEL                                |
| [A1] Server: [B1] localhost  [C1] Port:   [D1] 8765      |
| [A2] User:   [B2] ________  [C2] Status: [D2] Connected  |
| [A3]   [CONNECT btn]        [D3] RUNNING  [F3] 120.0s    |
+-----------------------------------------------------------+
| Row 5: INSTRUMENT SELECTOR                                |
| [A5] Instrument: [B5] STOCK_A (dropdown)                 |
+-----------------------------------------------------------+
| Rows 7-22: ORDER BOOK  (selected instrument)              |
| Bid Qty | Bid Price |   | Ask Price | Ask Qty             |
|   50    |    101    |   |    102    |   30                 |
|   25    |    100    |   |    103    |   45                 |
+-----------------------------------------------------------+
| Rows 24-27: ORDER ENTRY                                   |
| Side: [BUY]  Type: [LIMIT]                                |
| Symbol: [STOCK_A]  Price: [___]  Qty: [___]               |
|  [SUBMIT ORDER btn]      [CANCEL ALL btn]                 |
+-----------------------------------------------------------+
| Rows 29-40: MY OPEN ORDERS                                |
| OrderID | Symbol | Side | Price | Qty | Status | [Cancel] |
+-----------------------------------------------------------+
| Rows 42-52: MY TRADE HISTORY                              |
| Time | Symbol | Side | Price | Qty                        |
+-----------------------------------------------------------+
| Cols O-S, Rows 1-22: GLOBAL TRADES (all participants)     |
+-----------------------------------------------------------+
| Cols J-M: PORTFOLIO (cash, positions, PnL)                |
| Cols J-M: BOT PANEL (script path, start/stop, log)        |
| Cols J-M: GAME EVENTS / NEWS FEED                         |
+-----------------------------------------------------------+
```

**Buttons** are Excel shape buttons bound to embedded VBA macros. VBA writes JSON command
files to `__mmg_cmds_<username>/`; the Python polling thread reads and executes them.

**Color coding**: input cells = light blue; display cells = light green;
hint/legend cells = pale yellow italic; action rows = darker blue.

---

## 8. Technical Design Notes

### 8.1 VBA Button Mechanism

Excel shape buttons cannot reliably call Python via `RunPython` / `OnAction` -- this depends
on the xlwings add-in, which fails on many machines.

**Solution**: Buttons call embedded VBA macros injected programmatically into the `.xlsm`
workbook (`UIManager._inject_vba_module()`). VBA writes a JSON file:

```
__mmg_cmds_Alice/cmd_20260315123045_0012.json
{"cmd": "submit_order", "params": {"symbol": "STOCK_A", "side": "BUY", ...}}
```

Python's polling thread reads and deletes these files on each tick, dispatching to
`do_connect()`, `do_submit_order()`, etc. No xlwings add-in required.

Per-user isolation: each user gets a unique workbook (`mmg_terminal_Alice.xlsm`) and
command directory (`__mmg_cmds_Alice/`). The absolute path is baked into the VBA `CMD_DIR`
constant at injection time.

### 8.2 COM Threading Constraint

Excel COM (xlwings) requires `pythoncom.CoInitialize()` on each thread that makes COM calls.
The asyncio WebSocket thread does NOT initialize COM.

**Solution**: WebSocket callbacks are **cache-only** -- they update Python dicts/lists only.
A dedicated daemon polling thread calls `pythoncom.CoInitialize()` at startup and is the
sole thread writing to Excel cells (via `_poll_incoming()` every ~100 ms).

### 8.3 Exchange Server Concurrency

asyncio is single-threaded (cooperative scheduling). Matching logic is synchronous within
coroutines (no `await` during matching), so atomicity is guaranteed without locks.

### 8.4 Real-Time Excel Updates

Write entire arrays via xlwings range operations (not cell-by-cell). Use
`app.screen_updating = False` around bulk writes. Throttle to ~10 Hz (100 ms interval).

---

## 9. Progress Tracker 📈

All implementation phases are complete as of 2026-03-14.

| Phase | Scope | Status |
|-------|-------|--------|
| A | Exchange core (order book, matching, market, users, game controller, logger) | ✅ Done |
| B | Networking (WebSocket server, client connector, TradingAPI) | ✅ Done |
| C | Excel UI (ui_manager, terminal, handlers, admin panel) | ✅ Done |
| D | Entry points, demo bot, CLI tools | ✅ Done |
| E | Unit + integration tests (48 tests passing) | ✅ Done |
| F | VBA button mechanism debugging (2026-03-14/15) | ✅ Done |
| G | Live display sync debugging | 🔄 In Progress |

---

## 10. Current State & Open Issues

### 10.1 What Works ✅ (Confirmed in Testing)

- ✅ Exchange server starts, manages game lifecycle (start/pause/resume/stop/settle)
- ✅ Admin panel connects, controls game, displays user table and recent events
- ✅ User terminal connects to exchange server
- ✅ VBA buttons (Connect, Submit Order, Cancel, Start/Stop Bot) transmit commands correctly
      -- orders appear in admin's monitoring table and are matched by the exchange
- ✅ 48 automated tests pass

### 10.2 Open Issue ❌ -- User Terminal Live Display

**🔴 Symptom**: After connecting and starting a game, the user terminal does not update live data:

| Region | Cell(s) | Expected | Actual |
|--------|---------|----------|--------|
| Game state | D3 | "RUNNING" after game starts | Stays "WAITING" |
| Order book | A7:E22 | Live bids/asks | Always empty |
| My open orders | A29:H40 | Submitted orders | Not shown |
| My trade history | A42:F52 | Filled trades | Not shown |
| Global trades | O1:S22 | All market trades | Not shown |

**🔍 Root Cause Analysis**: The display pipeline is:

```
Exchange message → WebSocket callback → Python cache → _poll_incoming() → Excel cells
                   ✅ Working                          ❌ Failing
```

The **left half works** (orders submitted via buttons reach the exchange and are matched).
The **right half fails**: either the Python caches are empty, or the `_poll_incoming()` COM writes are not succeeding.

**🧪 Hypotheses** (in priority order):

1. **WebSocket callbacks not firing**: `_on_game_event`, `_on_order_book_update`, etc. may not be
   registered correctly or messages from the exchange are not reaching the client callbacks.
2. **Python caches remain empty**: Even if callbacks fire, the cache update logic may have bugs
   preventing data from being stored in `self.order_books`, `self.my_orders`, etc.
3. **COM write failures**: `_poll_incoming()` may be failing silently due to COM threading issues
   (despite the 2026-03-15 fix) or Excel object access errors.
4. **Layout not initialized**: `_on_initial_sync` may not trigger layout rebuild when connecting
   before game starts (no order books in initial payload → `_layout_dirty` never set).

**🔧 Next Debug Steps**:

1. **Add comprehensive logging**:
   - In `_on_game_event`, `_on_order_book_update`, `_on_order_update`, `_on_trade`: log when called
   - In `_poll_incoming`: log cache sizes before writing to Excel
   - Change `except Exception: pass` to `except Exception as e: logger.error(f"COM error: {e}")`

2. **Verify message flow**:
   - Confirm admin START broadcasts `GAME_EVENT` (check server logs)
   - Confirm user terminal receives the message (check client logs)
   - Confirm callback is invoked (add print statements)

3. **Test scenarios**:
   - Connect user terminal **after** game starts (so `INITIAL_SYNC` includes live order books)
   - Manually inspect `self.order_books` dict in debugger after receiving `ORDER_BOOK_UPDATE`

4. **Isolate COM vs. data issue**:
   - Add a test button that writes hardcoded data to Excel (bypassing WebSocket)
   - If this works, problem is in the data pipeline; if not, problem is COM threading

### 10.3 Known Bugs 🐛

| # | File | Severity | Issue |
|---|------|----------|-------|
| B1 | `exchange/server.py` | 🟡 Medium | `ORDER_UPDATE` inside trade loop reports `FILLED` for the incoming order on intermediate partial fills. Final `ORDER_ACK` is correct. |
| B2 | `exchange/user_manager.py` | 🟢 Low | `assert order.price is not None` stripped by `-O` flag. Replace with `if price is None: raise ValueError(...)`. |
| B3 | `client/connector.py` | 🟢 Low | `stop()` does not cancel the asyncio receive task; relies on daemon thread auto-kill at process exit. |
| B4 | `client/api.py` | 🟢 Low | `request_id` not collision-proof under concurrent calls at the same millisecond. |
| B7 | `scripts/demo_bot.py` | 🟢 Low | `run(api)` ignores `stop_event` from `BotRunner` -- Stop Bot button cannot stop an in-process bot. |
| B8 | `admin/admin_panel.py` | 🟢 Low | No reconnect logic -- server disconnect crashes the poll loop rather than retrying. |

### 10.4 Next Steps 🎯 (Priority Order)

| Priority | Task | Effort |
|----------|------|--------|
| 🔴 **P0** | **Debug + fix user terminal live display** (§10.2) | Medium |
| 🟡 **P1** | End-to-end manual test once display is working | Medium |
| 🟢 P2 | Fix B7: `demo_bot.py` stop_event support | Very low |
| 🟢 P3 | Fix B3: `connector.py` clean shutdown | Low |
| 🟢 P4 | Fix B8: `admin_panel.py` reconnect logic | Low-medium |
| 🟢 P5 | Fix B1: `server.py` ORDER_UPDATE partial fill status | Low |
| 🟡 P6 | Automate E2E test with Excel COM | High |

---

## 11. Implementation History 📅

### Key Milestones

1. **Design & Planning** ✅ -- 10 Q&A rounds, architecture decided, 13 design issues resolved
2. **Engineering Documentation** ✅ -- `README.md` written (~1600 lines, 14 sections)
3. **Full Implementation** ✅ -- All 38 source files, zero stubs remaining (2026-03-14)
4. **UX Refinements** ✅ -- Single-sheet layout, color-coded regions, thick module borders
5. **VBA Button Mechanism** ✅ (2026-03-14):
   - Replaced unreliable `RunPython`/`OnAction` with embedded VBA macros + JSON command queue
   - `UIManager._inject_vba_module()` programmatically injects `MMGMacros` VBA module
   - Registry key `AccessVBOM=1` set before Excel launch for programmatic VBA access
   - Per-user workbook filenames and isolated command directories for multi-user support
   - Per-row Cancel buttons in My Orders table (VBA reads `order_id` via `Application.Caller`)
   - 30 new tests in `test_vba_button.py`
6. **COM & Threading Fixes** 🔄 (2026-03-14/15):
   - WebSocket callbacks made cache-only (no COM calls from asyncio thread)
   - `_poll_incoming()` consolidated as the sole COM writer (daemon thread)
   - `pythoncom.CoInitialize()` added to `_poll_loop()` at thread startup
   - Admin panel: replaced per-call `wb.sheets["Admin"]["A10"]` proxy with cached `self.sheet`
   - Admin panel UI: hints moved to H/I columns; B7 label background white; B5 input left blank
   - **Status**: Button click mechanism now working, but live display still not syncing (see §10.2)

### Design Issues Resolved

**Round 1**: order_id UUID -> int (#1), cash reservation for open buys (#2),
market order partial fill semantics (#3), admin auth via config (#4), `PositionInfo`
avg-cost tracking (#5), PnL formula confirmed (#6).

**Round 2**: `user_id: int` + `username: str` split (#7), on-connect full state sync via
`INITIAL_SYNC` (#8), timer broadcast every 1 s (#9), global trade tape (#10), market stats
per instrument: last/high/low/volume (#11), two bot modes: in-process + subprocess (#12),
unrealized PnL reference: last_trade -> mid_price -> None (#13).

---

## 12. Key Decisions 🎯

| Date | Decision | Rationale |
|------|----------|-----------|
| 2026-03-03 | WebSocket for communication | Real-time, bidirectional, well-supported |
| 2026-03-03 | xlwings for Excel integration | Best Python-Excel bridge on Windows |
| 2026-03-03 | Price-time priority (FIFO) matching | Industry standard |
| 2026-03-03 | asyncio for server | Single-threaded; no locks needed during matching |
| 2026-03-03 | int prices (not float) | Avoids floating-point arithmetic issues |
| 2026-03-03 | Trade price = resting order's price | Standard exchange convention |
| 2026-03-03 | Market orders rejected if no liquidity | No queuing of unfilled market orders |
| 2026-03-03 | Cash reservation for open buy limits | Prevents capital over-commitment |
| 2026-03-03 | `user_id: int` + `username: str` | User types name; server assigns numeric ID |
| 2026-03-03 | On-connect full state sync | Users joining mid-game see current state immediately |
| 2026-03-03 | Multi-connection per user | `connections: dict[int, list[WS]]` supports bot subprocesses |
| 2026-03-14 | VBA command queue for buttons | Eliminates xlwings add-in; shape → VBA → JSON → Python poll |
| 2026-03-15 | WebSocket callbacks are cache-only | All COM writes must happen on the COM-initialized polling thread |
| 2026-03-15 | `pythoncom.CoInitialize()` in polling thread | Required for xlwings COM access from non-main thread |

---

## 13. Dependencies 📦

```
websockets>=12.0        # WebSocket server & client
xlwings>=0.31.0         # Python-Excel bridge (Windows)
sortedcontainers>=2.4   # SortedDict for order book price levels
pytest>=7.0             # Testing framework
pywin32                 # COM automation (included with xlwings on Windows)
```

**Requirements**: Python ≥ 3.11 and Microsoft Excel (Windows) on all user machines.
