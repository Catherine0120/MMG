# MMG — Market Making Game

> A multi-user, real-time market making simulation platform with Excel-based trading terminals, a central matching engine, and programmatic bot support.

---

## Table of Contents

1. [Project Overview](#1-project-overview)
2. [Features](#2-features)
3. [Quick Start](#3-quick-start)
4. [Architecture](#4-architecture)
5. [Project Structure](#5-project-structure)
6. [Detailed Design](#6-detailed-design)
7. [Communication Protocol](#7-communication-protocol)
8. [Order Matching Logic](#8-order-matching-logic)
9. [Game Mechanics](#9-game-mechanics)
10. [Configuration Reference](#10-configuration-reference)
11. [API Reference](#11-api-reference)
12. [Usage Guide](#12-usage-guide)
13. [Testing](#13-testing)
14. [Dependencies](#14-dependencies)

---

## Implementation Status (2026-03-16)

### ✅ Completed
- Exchange core modules are implemented end-to-end: order book, matching engine, market container, user manager, game controller, event logger, and websocket server routing.
- Client/admin modules are implemented with runnable logic: connector, synchronous API, bot runner, admin client, admin panel (CLI + Excel command-cell mode), and entry scripts.
- Excel UI now uses a single-sheet layout with improved UX: explicit input/display/action regions, color-coded guidance, legend, and input examples.
- UI visual design is finalized (spacing, module borders, input/hint/display colors, panel alignment).
- Button interaction uses **VBA macros embedded in the workbook** (`.xlsm`): each shape button calls a VBA sub that writes a JSON command file to `__mmg_cmds_<username>/`; the Python polling loop reads and executes it within ~200 ms. No xlwings add-in required — macros just need to be enabled in Excel.
- VBA button mechanism debugged and operational (2026-03-14/15): buttons successfully transmit commands to server.
- Startup diagnostics are hardened: if a dependency is missing (e.g., `sortedcontainers`), server startup prints a direct install command for the active interpreter.
- All `TODO: implement` markers were removed and project-wide compile check passes.
- 48 automated tests exist under `tests/` and currently pass via `python -m pytest -q`.

### 🔄 In Progress
- **User terminal live display sync**: After game starts, order book, game state, my orders, my trades, and global trades do not update in real-time. Orders submitted via buttons successfully reach the server and are matched, but the display pipeline (WebSocket → Python cache → Excel cells) is not functioning. See MEMORY_BANK.md §10.2 for detailed debugging plan.

---

## 1. Project Overview

MMG (Market Making Game) is a self-contained trading simulation platform designed for small-group educational settings (≤5 participants). It provides:

- A **central exchange server** with a real-time order matching engine supporting 1–5 tradeable instruments
- **Excel-based trading terminals** where each user can view order books, submit/cancel orders, monitor positions, and perform ad-hoc calculations
- A **programmatic trading API** so users can write Python bots or run executables that trade automatically
- A **Game Master (admin) panel** for controlling game lifecycle, monitoring all activity, and injecting news events
- Full game lifecycle management: configurable rules, timed sessions, automatic settlement at hidden fair values

Each instrument has a hidden **fair value** known only to the Game Master. At the end of the timed session, all positions are settled at fair value and users are ranked by PnL. The game is **zero-sum**: total PnL across all participants sums to zero.

### Design Philosophy

- **Fully parameterized**: All game rules (capital, limits, tick size, duration, instruments, anonymity) are configuration parameters — no hardcoded game logic.
- **Excel-native UX**: Users interact through familiar Excel interfaces. They can use any empty cells for their own calculations, just like a real spreadsheet.
- **Dual-mode trading**: Every operation available in the Excel UI is also available as a Python API call, enabling both manual and algorithmic trading in the same session.
- **Simplicity for small scale**: Optimized for ≤5 users on localhost. No database, no authentication system, no distributed architecture.

---

## 2. Features

| Category | Feature |
|----------|---------|
| **Trading** | Limit orders, market orders, cancel orders, cancel-all |
| **Order Book** | Full-depth display with individual orders; configurable anonymity |
| **Instruments** | 1–5 instruments per session, each with hidden fair value |
| **Portfolio** | Real-time cash, position, average cost, unrealized/realized PnL |
| **Matching** | Price-time priority (FIFO), standard exchange semantics |
| **Excel UI** | xlwings-powered terminal; VBA-macro buttons (`.xlsm`), dropdowns, live data refresh |
| **Bot Support** | Python API + ability to run .py scripts or .exe from within Excel |
| **Admin** | Start/stop/pause game, inject news events, monitor all users, view trade log |
| **Settlement** | Automatic at timer expiry: cancel all orders, mark-to-market at fair value, rank by PnL |

---

## 3. Quick Start

### 3.1 Prerequisites

- Windows + Microsoft Excel (required for user terminals and Excel admin panel)
- Python ≥ 3.11 in PATH
- All commands run from the `MMG/` project root in **PowerShell or CMD** (not WSL — COM/xlwings needs native Windows Python)

### 3.2 Install

```bash
cd "D:\Desktop\Catherine\6 Princeton University\Quant Lab\MMG"
python -m pip install -r requirements.txt
```

Verify:

```bash
python -c "import xlwings, websockets, sortedcontainers; print('OK')"
```

### 3.3 Start the Exchange Server

```bash
# With the provided example config (2 instruments, 5-min game)
python scripts/start_exchange.py --config examples/game_config.json

# OR: omit --config to use the built-in default (same settings)
python scripts/start_exchange.py
```

The server prints `Exchange server started on ws://localhost:8765` when ready.

### 3.4 Launch User Terminals (one per user, each in its own PowerShell window)

```bash
python scripts/start_terminal.py --user Alice --host localhost --port 8765
python scripts/start_terminal.py --user Bob   --host localhost --port 8765
```

What happens on first launch:
1. Python automatically enables **Trust access to the VBA project object model** in the Windows registry (needed for VBA injection — no manual Excel Trust Center change required).
2. Excel opens and the workbook is saved as `mmg_terminal.xlsm`.
3. **Excel shows a yellow security bar: click "Enable Content" / "Enable Macros".** This is required for the shape buttons to work.
4. The terminal connects to the server and the order book appears.

### 3.5 Launch the Admin Panel

```bash
# Excel mode (full UI with command cells)
python scripts/start_admin.py --host localhost --port 8765

# CLI mode (no Excel needed — useful for quick testing)
python scripts/start_admin.py --host localhost --port 8765 --cli
```

### 3.6 Run a Game

In the admin panel, type `START` in the command cell (Excel) or type `start` (CLI) to begin the game. Users can now submit orders from their terminals.

---

### Troubleshooting

**`ModuleNotFoundError: No module named 'sortedcontainers'`** — wrong interpreter:

```bash
python -m pip install -r requirements.txt
python -c "import sortedcontainers; print(sortedcontainers.__version__)"
```

**"Cannot run the macro 'MMG_Connect'"** — Excel macros are disabled:

Click the **yellow security bar** ("Enable Content" or "Enable Macros") that appears when the workbook opens. If the bar is gone, go to File → Options → Trust Center → Trust Center Settings → Macro Settings → select **"Enable all macros"**, then restart the terminal script.

**VBA injection warning in the terminal log** — Excel was already open when the script ran:

Close all Excel windows, then re-run `start_terminal.py`. The registry key (`AccessVBOM`) must be set before Excel starts.

**After clicking CONNECT, the status stays "Disconnected"** — this was a COM threading bug (fixed 2026-03-15):

The fix is included in the current codebase. The `_on_initial_sync` → `setup_layout()` path no longer resets the connection status.

**Order book / my orders / portfolio are all blank after the game starts** — this is the current active issue (debugging in progress):

All WebSocket callbacks now update Python-side caches only; the polling daemon thread should push everything to Excel. However, the display pipeline is not functioning correctly. The issue is being debugged — see MEMORY_BANK.md §10.2 for the detailed investigation plan. Orders submitted via buttons DO reach the server successfully, so the problem is isolated to the display update path.

**Running the server in WSL** — use a venv to avoid system Python pip restrictions:

```bash
python3 -m venv .venv && source .venv/bin/activate
python -m pip install -r requirements.txt
python scripts/start_exchange.py
```

For Excel terminals and admin panel, always use **Windows Python** (PowerShell/CMD), not WSL.

---

## 4. Architecture

### 4.1 System Overview

The system follows a **star topology**: one central Exchange Server connected to N client terminals (user + admin) via WebSocket.

```
                     ┌─────────────────────────────────────────────┐
                     │            Exchange Server Process           │
                     │                                             │
                     │  ExchangeServer                             │
                     │  ├── GameController (lifecycle, timer)      │
                     │  ├── UserManager (cash, positions, PnL)     │
                     │  ├── Market["STOCK_A"]                      │
                     │  │   ├── OrderBook (bids/asks)              │
                     │  │   └── MatchingEngine                     │
                     │  ├── Market["STOCK_B"]                      │
                     │  │   ├── OrderBook                          │
                     │  │   └── MatchingEngine                     │
                     │  ├── EventLogger                            │
                     │  └── WebSocket Server (asyncio)             │
                     └──────────────┬──────────────────────────────┘
                                    │ WebSocket (JSON over TCP)
                 ┌──────────────────┼──────────────────────┐
                 │                  │                      │
        ┌────────┴────────┐ ┌──────┴───────┐  ┌───────────┴──────┐
        │  User Terminal  │ │ User Terminal │  │   Admin Panel    │
        │  (Excel + xw)   │ │ (Excel + xw)  │  │  (Excel or CLI)  │
        │                 │ │              │  │                  │
        │  Main Thread:   │ │  Main Thread: │  │  Game control    │
        │  - Excel COM    │ │  - Excel COM  │  │  User monitoring │
        │  - UI refresh   │ │  - UI refresh │  │  Event injection │
        │                 │ │              │  │  Trade log view  │
        │  Daemon Thread: │ │  Daemon Thrd: │  │                  │
        │  - asyncio loop │ │  - asyncio    │  │  WebSocket client│
        │  - WS client    │ │  - WS client  │  │                  │
        └─────────────────┘ └──────────────┘  └──────────────────┘
```

### 4.2 Threading Model

**Exchange Server** — single-process, single-thread (asyncio):

All logic runs within one asyncio event loop. WebSocket handler coroutines receive messages, call the matching engine **synchronously** (no `await` during matching), and then broadcast results. Because asyncio is cooperatively scheduled, matching calls are atomic — no locks or mutexes needed.

**User Terminal** — single-process, three threads:

| Thread | Role | Communication |
|--------|------|---------------|
| **Main thread** | `launch()`: Excel COM setup, workbook save, initial connect | Runs once at startup, then sleeps in `while True: time.sleep(1)` |
| **Daemon thread (poller)** | `_poll_loop()`: every ~100 ms — drains VBA command queue, pushes cached state to Excel via COM | Reads `cmd_queue_dir/`, calls `ui_manager.update_*()` methods |
| **Daemon thread (WebSocket)** | asyncio event loop, WebSocket client | Receives server messages, updates Python-side caches only (no COM calls) |

> **Key design rule**: All Excel COM calls happen exclusively on the polling daemon thread. WebSocket callbacks never touch COM — they only update the in-memory caches (`order_books`, `my_orders`, `portfolio`, etc.). The polling thread reads those caches and writes to Excel on every tick.

The two threads communicate through `threading.Queue` instances (thread-safe). The main thread polls the incoming queue on a timer (~200ms interval via `xlwings` scheduled callback) and batch-updates Excel cells.

This design resolves the fundamental conflict: **Windows COM objects (Excel) must be accessed from the main thread**, while **asyncio requires its own event loop** which blocks the thread it runs on.

### 4.3 Technology Stack

| Layer | Technology | Version | Rationale |
|-------|-----------|---------|-----------|
| Language | Python | ≥3.11 | Modern typing, asyncio, dataclasses |
| Server async | asyncio | stdlib | Native, single-threaded, no GIL contention |
| Communication | websockets | ≥12.0 | Mature WebSocket library, async-native |
| Serialization | JSON | stdlib | Human-readable, easy to debug |
| Excel bridge | xlwings | ≥0.31 | Best Python–Excel COM bridge on Windows |
| Sorted data | sortedcontainers | ≥2.4 | `SortedDict` for O(log n) price level management |
| Data storage | In-memory | — | Fast, sufficient for ≤5 users, no persistence needed |

---

## 5. Project Structure

```
MMG/
├── MEMORY_BANK.md                 # Project tracking, design decisions, progress
├── README.md                      # This document
├── requirements.txt               # Python dependencies
│
├── common/                        # Shared definitions (no business logic)
│   ├── __init__.py
│   ├── enums.py                   # OrderSide, OrderType, OrderStatus, GameState
│   ├── models.py                  # MarketConfig, InstrumentConfig, PositionInfo
│   ├── protocol.py                # MessageType enum, message builder/parser functions
│   └── config.py                  # Default constants (port, tick size, etc.)
│
├── exchange/                      # Exchange server package
│   ├── __init__.py
│   ├── order.py                   # Order dataclass
│   ├── trade.py                   # Trade dataclass
│   ├── order_book.py              # OrderBook: sorted bid/ask books
│   ├── matching_engine.py         # MatchingEngine: price-time priority matching
│   ├── market.py                  # Market: per-instrument container
│   ├── user_manager.py            # UserManager: user state, portfolio, validation
│   ├── game_controller.py         # GameController: lifecycle, timer, settlement
│   ├── event_logger.py            # EventLogger: append-only log
│   └── server.py                  # ExchangeServer: WebSocket server, message routing
│
├── client/                        # Client library package
│   ├── __init__.py
│   ├── connector.py               # ClientConnector: async WebSocket client
│   ├── api.py                     # TradingAPI: synchronous high-level API
│   └── bot_runner.py              # BotRunner: execute user Python scripts / .exe
│
├── excel_ui/                      # Excel UI package
│   ├── __init__.py
│   ├── terminal.py                # ExcelTerminal: main controller, app lifecycle
│   ├── ui_manager.py              # UIManager: cell layout, batch refresh
│   └── handlers.py                # Button click handlers
│
├── admin/                         # Admin / Game Master package
│   ├── __init__.py
│   ├── admin_client.py            # AdminClient: admin WebSocket connector
│   └── admin_panel.py             # AdminPanel: Excel UI or CLI for game master
│
├── scripts/                       # Entry points
│   ├── start_exchange.py          # Launch exchange server
│   ├── start_terminal.py          # Launch user terminal
│   ├── start_admin.py             # Launch admin panel
│   ├── demo_bot.py                # Example trading bot
│   └── excel_bridge.py            # CLI tool: write VBA command files (testing / CLI override)
│
└── tests/                         # Tests
    ├── __init__.py
    ├── test_order_book.py
    ├── test_matching_engine.py
    ├── test_user_manager.py
    ├── test_protocol.py
    └── test_integration.py
```

### Module Dependency Graph

```
common ←── exchange
common ←── client ←── excel_ui
common ←── client ←── admin
exchange (standalone server process)
excel_ui + client (user terminal process)
admin + client (admin terminal process)
```

`common` has zero dependencies on other MMG packages. `exchange` depends only on `common`. `client`, `excel_ui`, and `admin` depend on `common` (and `client`). No circular dependencies.

---

## 6. Detailed Design

### 6.1 Data Models

#### 6.1.1 Enums (`common/enums.py`)

```python
class OrderSide(str, Enum):
    BUY = "BUY"
    SELL = "SELL"

class OrderType(str, Enum):
    LIMIT = "LIMIT"
    MARKET = "MARKET"

class OrderStatus(str, Enum):
    OPEN = "OPEN"
    PARTIALLY_FILLED = "PARTIALLY_FILLED"
    FILLED = "FILLED"
    CANCELLED = "CANCELLED"
    REJECTED = "REJECTED"

class GameState(str, Enum):
    WAITING = "WAITING"        # Server running, accepting connections, game not started
    RUNNING = "RUNNING"        # Active trading session
    PAUSED = "PAUSED"          # Trading halted (admin action), connections maintained
    SETTLING = "SETTLING"      # Game ended, computing final results
    FINISHED = "FINISHED"      # Results published, no more activity
```

All enums inherit from `str` so they serialize to JSON naturally.

#### 6.1.2 Configuration (`common/models.py`)

```python
@dataclass
class InstrumentConfig:
    symbol: str                  # e.g., "STOCK_A"
    fair_value: int              # Hidden; revealed at settlement
    description: str = ""        # Optional flavor text for the instrument

@dataclass
class MarketConfig:
    # Instruments
    instruments: list[InstrumentConfig]   # 1–5 instruments

    # Game rules
    game_duration_seconds: int   # Session length, e.g. 300
    initial_capital: int         # Starting cash per user, e.g. 100_000
    position_limit: int          # Max abs(position) per instrument per user
    order_size_limit: int        # Max quantity per single order

    # Order book rules
    tick_size: int = 1           # Minimum price increment
    lot_size: int = 1            # Minimum quantity increment
    anonymous_orderbook: bool = True   # Hide user IDs in order book

    # Price bounds
    min_price: int = 1
    max_price: int = 999_999

    # Admin
    admin_username: str = "ADMIN" # Username that gets admin privileges

    # Network
    host: str = "localhost"
    port: int = 8765

    def public_dict(self) -> dict:
        """Config dict safe to send to clients (excludes fair_value)."""

    def to_json(self) -> str
    @classmethod
    def from_json(cls, json_str: str) -> "MarketConfig"
```

#### 6.1.3 Position Tracking (`common/models.py`)

```python
@dataclass
class PositionInfo:
    quantity: int = 0            # Net position: + = long, - = short
    total_cost: int = 0          # Sum of (price × qty) for all opening trades

    @property
    def avg_cost(self) -> float:
        if self.quantity == 0:
            return 0.0
        return self.total_cost / abs(self.quantity)
```

#### 6.1.4 Order (`exchange/order.py`)

```python
@dataclass
class Order:
    order_id: int                # Server-assigned auto-incrementing ID (1, 2, 3, ...)
    user_id: int                 # Server-assigned numeric user ID
    symbol: str                  # Instrument symbol
    side: OrderSide              # BUY or SELL
    order_type: OrderType        # LIMIT or MARKET
    price: int | None            # Limit price (int); None for market orders
    quantity: int                # Original quantity requested
    filled_quantity: int = 0     # Cumulative filled quantity
    status: OrderStatus = OrderStatus.OPEN
    timestamp: float = 0.0       # Server-assigned time.time()

    @property
    def remaining_quantity(self) -> int:
        return self.quantity - self.filled_quantity

    @property
    def is_active(self) -> bool:
        return self.status in (OrderStatus.OPEN, OrderStatus.PARTIALLY_FILLED)
```

`order_id` is an auto-incrementing integer assigned by the server. This serves dual purpose: unique identifier (readable in Excel, easy to reference) and FIFO sequence number (higher ID = later arrival). `user_id` is also server-assigned; users connect with a `username` string and receive a numeric `user_id` in `CONNECT_ACK`.

#### 6.1.5 Trade (`exchange/trade.py`)

```python
@dataclass
class Trade:
    trade_id: int                # Server-assigned auto-incrementing ID
    symbol: str                  # Instrument
    price: int                   # Execution price (always the resting order's price)
    quantity: int                # Quantity traded
    buyer_id: int                # Numeric user ID of buyer
    seller_id: int               # Numeric user ID of seller
    buyer_order_id: int          # Buy-side order ID
    seller_order_id: int         # Sell-side order ID
    aggressor_side: OrderSide    # Side that initiated the trade (the incoming order)
    timestamp: float             # Execution time
```

`to_dict()` accepts optional `buyer_name`/`seller_name` and `anonymous` flag. When `anonymous=True`, user identity fields are omitted.

### 6.2 Exchange Server Components

#### 6.2.1 OrderBook (`exchange/order_book.py`)

The OrderBook maintains all resting orders for one instrument.

**Data structures:**

| Field | Type | Purpose |
|-------|------|---------|
| `symbol` | `str` | Instrument this book belongs to |
| `bids` | `SortedDict[int, deque[Order]]` | Bid side: price → FIFO queue of orders. Iterated **descending** (highest price first). |
| `asks` | `SortedDict[int, deque[Order]]` | Ask side: price → FIFO queue of orders. Iterated **ascending** (lowest price first). |
| `orders_by_id` | `dict[int, Order]` | Fast O(1) lookup by `order_id` for cancel operations |

The `SortedDict` from `sortedcontainers` keeps price levels in sorted order. For bids we iterate with `reversed()` to get descending order; for asks we iterate forward for ascending order.

**Key methods:**

```python
def add_order(self, order: Order) -> None
    """Insert a resting order into the appropriate side at its price level."""

def remove_order(self, order_id: int) -> Order | None
    """Remove an order by ID (for cancellation or full fill). Returns the order or None."""

def get_best_bid(self) -> tuple[int, Order] | None
    """Return (price, first_order) at the best bid level, or None if empty."""

def get_best_ask(self) -> tuple[int, Order] | None
    """Return (price, first_order) at the best ask level, or None if empty."""

def get_mid_price(self) -> float | None
    """Return (best_bid + best_ask) / 2, or None if either side is empty."""

def get_all_orders_for_user(self, user_id: int) -> list[Order]
    """Return all resting orders for a given user_id."""

def get_snapshot(self, anonymous: bool = True) -> dict
    """Return the full order book as a serializable dict.
    If anonymous=True, individual orders omit username."""
```

**Snapshot format:**

```json
{
  "symbol": "STOCK_A",
  "bids": [
    {
      "price": 101,
      "total_quantity": 15,
      "orders": [
        {"order_id": 7, "quantity": 10, "username": "Alice"},
        {"order_id": 12, "quantity": 5, "username": "Bob"}
      ]
    },
    {"price": 100, "total_quantity": 20, "orders": [...]}
  ],
  "asks": [
    {"price": 102, "total_quantity": 8, "orders": [...]},
    {"price": 105, "total_quantity": 30, "orders": [...]}
  ],
  "best_bid": 101,
  "best_ask": 102,
  "timestamp": 1709500123.456
}
```

When `anonymous=True`, the `"username"` field is omitted from each order entry.

#### 6.2.2 MatchingEngine (`exchange/matching_engine.py`)

The MatchingEngine contains pure matching logic. It operates on an OrderBook instance, modifying it in-place (removing filled resting orders, inserting new resting orders).

```python
class MatchingEngine:
    _next_trade_id: int = 0

    def process_order(self, book: OrderBook, order: Order) -> list[Trade]:
        """Main entry point. Routes to limit or market matching."""

    def _match_limit_order(self, book: OrderBook, order: Order) -> list[Trade]:
        """Match a limit order against the opposite side, then rest remainder."""

    def _match_market_order(self, book: OrderBook, order: Order) -> list[Trade]:
        """Match a market order against the opposite side. Never rests."""

    def _execute_match(self, incoming: Order, resting: Order) -> Trade:
        """Execute a single match between incoming and resting order.
        Trade price = resting order's price. Trade qty = min of both remaining."""
```

See [Section 8: Order Matching Logic](#8-order-matching-logic) for detailed algorithms.

#### 6.2.3 Market (`exchange/market.py`)

Market is the **per-instrument container** that binds an OrderBook with a MatchingEngine and provides a clean interface.

```python
class Market:
    config: InstrumentConfig
    order_book: OrderBook
    matching_engine: MatchingEngine

    # Per-instrument statistics (updated on each trade)
    last_trade_price: int | None    # Most recent execution price (for unrealized PnL)
    total_volume: int               # Cumulative traded volume
    high_price: int | None          # Session high
    low_price: int | None           # Session low
    trade_count: int                # Number of trades

    def submit_order(self, order: Order) -> list[Trade]:
        """Process an order: match, then rest remainder. Returns resulting trades."""

    def cancel_order(self, order_id: int, user_id: int) -> Order | None:
        """Cancel an open order. Validates ownership. Returns cancelled order or None."""

    def cancel_all_user_orders(self, user_id: int) -> list[Order]:
        """Cancel all open orders for a user. Returns list of cancelled orders."""

    def cancel_all_orders(self) -> list[Order]:
        """Cancel every order in this market (used at game end for settlement)."""

    def get_order_book_snapshot(self, anonymous: bool) -> dict:
        """Full snapshot including order book + market stats (last/high/low/volume)."""

    def get_summary(self) -> dict:
        """Compact market summary: last price, bid/ask, volume, high/low."""
```

The ExchangeServer creates one `Market` instance per instrument defined in `MarketConfig`.

#### 6.2.4 UserManager (`exchange/user_manager.py`)

UserManager is the **single source of truth** for all user state.

```python
@dataclass
class UserState:
    user_id: int                                # Server-assigned numeric ID
    username: str                               # User-chosen display name
    cash: int                                   # Current liquid cash
    positions: dict[str, PositionInfo]          # symbol → PositionInfo
    open_orders: dict[int, Order]               # order_id → Order (resting)
    trades: list[Trade]                         # This user's trade history
    realized_pnl: int = 0                       # Cumulative realized PnL
    is_admin: bool = False                      # Admin flag (admin cannot trade)

    @property
    def reserved_cash(self) -> int:
        """Cash committed to open buy limit orders."""
        return sum(
            o.price * o.remaining_quantity
            for o in self.open_orders.values()
            if o.side == OrderSide.BUY and o.order_type == OrderType.LIMIT
        )

    @property
    def available_cash(self) -> int:
        """Cash available for new buy orders."""
        return self.cash - self.reserved_cash

class UserManager:
    users: dict[int, UserState]                 # user_id (int) → UserState
    username_to_id: dict[str, int]              # Bidirectional mapping
    config: MarketConfig

    def register_user(self, username: str) -> UserState    # assigns user_id
    def register_admin(self, username: str) -> UserState   # user_id=0, is_admin=True
    def get_user(self, user_id: int) -> UserState | None
    def get_user_by_name(self, username: str) -> UserState | None
    def get_username(self, user_id: int) -> str
    def validate_order(self, user_id: int, order: Order) -> tuple[bool, str]
    def apply_trade(self, trade: Trade) -> None
    def add_open_order(self, user_id: int, order: Order) -> None
    def remove_open_order(self, user_id: int, order_id: int) -> None
    def settle(self) -> list[dict]:
    def get_portfolio(self, user_id: int, reference_prices: dict) -> dict
    def get_all_status(self) -> dict
```

**Validation logic in `validate_order`:**

| Check | Condition | Error |
|-------|-----------|-------|
| Game active | `game_state == RUNNING` | "Game is not running" |
| Price validity | `price > 0 and price % tick_size == 0` | "Invalid price" |
| Price bounds | `min_price <= price <= max_price` | "Price out of range" |
| Quantity validity | `qty > 0 and qty % lot_size == 0` | "Invalid quantity" |
| Order size | `qty <= order_size_limit` | "Order too large" |
| Position limit | `abs(current_pos + delta) <= position_limit` | "Would exceed position limit" |
| Cash (BUY LIMIT) | `available_cash >= price * qty` | "Insufficient cash" |
| Cash (BUY MARKET) | `available_cash > 0` | "No cash available" |

**Trade application in `apply_trade`:**

For each trade, both the buyer and seller are updated:

```
Buyer:
  cash -= trade.price × trade.quantity
  If position was short (closing buy):
    realized_pnl += (avg_cost - trade.price) × min(trade.qty, abs(old_short))
    Adjust total_cost proportionally for closed portion
  Else (opening or adding to long):
    total_cost += trade.price × trade.quantity
  position.quantity += trade.quantity

Seller:
  cash += trade.price × trade.quantity
  If position was long (closing sell):
    realized_pnl += (trade.price - avg_cost) × min(trade.qty, old_long)
    Adjust total_cost proportionally for closed portion
  Else (opening or adding to short):
    total_cost += trade.price × trade.quantity
  position.quantity -= trade.quantity
```

**Settlement in `settle`:**

```
For each user (where is_admin == False):
  1. final_pnl = (cash + Σ(position_i.quantity × fair_value_i)) - initial_capital
  2. Build result: {user_id, username, final_pnl, cash, positions, realized_pnl, ranking}
Sort users by final_pnl descending → assign rankings
```

#### 6.2.5 GameController (`exchange/game_controller.py`)

Manages the game state machine and timer.

```python
class GameController:
    state: GameState                 # Current state
    config: MarketConfig
    start_time: float | None         # When game started (for timer)
    elapsed_paused: float            # Accumulated paused time
    _on_game_end: Callable           # Callback when timer expires
    _on_timer_tick: Callable         # Callback every second → broadcasts remaining time

    async def start_game(self) -> None:
        """Transition WAITING → RUNNING. Start countdown timer."""

    async def pause_game(self) -> None:
        """Transition RUNNING → PAUSED. Suspend timer."""

    async def resume_game(self) -> None:
        """Transition PAUSED → RUNNING. Resume timer."""

    async def stop_game(self) -> None:
        """Force end from any state → SETTLING → FINISHED."""

    @property
    def remaining_seconds(self) -> float:
        """Seconds remaining in the game."""

    async def _timer_loop(self) -> None:
        """Background coroutine: every second, call _on_timer_tick(remaining),
        trigger _on_game_end when time reaches zero."""
```

**State machine:**

```
  WAITING ──start──→ RUNNING ──pause──→ PAUSED
                       │                  │
                       │ resume ←─────────┘
                       │
                       ├──stop──→ SETTLING → FINISHED
                       │
                       └──timer expires──→ SETTLING → FINISHED
```

#### 6.2.6 EventLogger (`exchange/event_logger.py`)

```python
class EventLogger:
    entries: list[LogEntry]

    def log_order(self, order: Order) -> None
    def log_trade(self, trade: Trade) -> None
    def log_cancel(self, order: Order) -> None
    def log_event(self, event_type: str, message: str, data: dict = None) -> None
    def get_all(self) -> list[dict]
    def get_trades(self) -> list[dict]
    def export_csv(self, path: str) -> None

@dataclass
class LogEntry:
    timestamp: float
    entry_type: str     # "ORDER", "TRADE", "CANCEL", "EVENT"
    data: dict
```

#### 6.2.7 ExchangeServer (`exchange/server.py`)

The top-level orchestrator that ties everything together.

```python
class ExchangeServer:
    config: MarketConfig
    markets: dict[str, Market]                            # symbol → Market
    user_manager: UserManager
    game_controller: GameController
    event_logger: EventLogger

    # Connection state — supports MULTIPLE WebSocket connections per user
    connections: dict[int, list[Any]]                     # user_id → [ws, ws, ...]
    ws_to_user_id: dict[Any, int]                         # reverse lookup
    _next_order_id: int                                    # Global order ID counter

    async def start(self) -> None:
        """Start WebSocket server and listen for connections."""

    async def _handle_connection(self, websocket: Any) -> None:
        """Per-connection handler: authenticate via username, then message loop.
        First message must be CONNECT with username. Server assigns user_id,
        sends CONNECT_ACK, then sends full state sync."""

    async def _send_initial_sync(self, user_id: int) -> None:
        """Send full state snapshot to newly connected client:
        all order book snapshots, user portfolio, game state, open orders,
        recent global trades, and market summaries."""

    async def _process_message(self, user_id: int, msg: dict) -> None:
        """Route incoming message to appropriate handler."""

    # --- Order handlers ---
    async def _handle_submit_order(self, user_id: int, payload: dict) -> None
    async def _handle_cancel_order(self, user_id: int, payload: dict) -> None
    async def _handle_cancel_all(self, user_id: int, payload: dict) -> None

    # --- Query handlers ---
    async def _handle_get_order_book(self, user_id: int, payload: dict) -> None
    async def _handle_get_my_orders(self, user_id: int, payload: dict) -> None
    async def _handle_get_portfolio(self, user_id: int, payload: dict) -> None

    # --- Admin handlers ---
    async def _handle_admin_start(self, user_id: int) -> None
    async def _handle_admin_pause(self, user_id: int) -> None
    async def _handle_admin_resume(self, user_id: int) -> None
    async def _handle_admin_stop(self, user_id: int) -> None
    async def _handle_admin_inject_event(self, user_id: int, payload: dict) -> None
    async def _handle_admin_get_status(self, user_id: int) -> None

    # --- Game lifecycle callbacks ---
    async def _on_game_end(self) -> None
        """Called by GameController when timer expires. Triggers settlement."""
    async def _on_timer_tick(self, remaining: float) -> None
        """Called every second. Broadcasts GAME_EVENT(TIMER_UPDATE, remaining)."""

    # --- Broadcasting ---
    async def _broadcast_to_all(self, message: dict) -> None
    async def _broadcast_order_book(self, symbol: str) -> None
    async def _send_to_user(self, user_id: int, message: dict) -> None
        """Send to ALL WebSocket connections for this user_id."""
    async def _send_portfolio_update(self, user_id: int) -> None

    # --- Helpers ---
    def _assign_order_id(self) -> int
    def _is_admin(self, user_id: int) -> bool
    def _get_reference_prices(self) -> dict[str, int | None]
        """Build {symbol: last_trade_price or mid_price or None} for PnL calc."""
```

**Multiple connections per user**: A single user can have both an Excel terminal and one or more bot processes connected simultaneously. The server maintains `connections[user_id]` as a list. All connections for the same user share the same `UserState`. This supports both in-process bots (sharing the terminal's connection) and subprocess bots (establishing their own WebSocket connection with the same username).

**Order submission flow (detailed):**

```
_handle_submit_order(user_id, payload):
    1. Parse payload → create Order object (assign order_id, timestamp)
    2. user_manager.validate_order(user_id, order)
       → If invalid: send ORDER_ACK(REJECTED, reason), return
    3. market = markets[order.symbol]
    4. trades = market.submit_order(order)
    5. For each trade:
       a. user_manager.apply_trade(trade)
       b. event_logger.log_trade(trade)
       c. Send ORDER_UPDATE to both buyer and seller
       d. Send PORTFOLIO_UPDATE to both buyer and seller
       e. Remove fully-filled orders from user_manager.open_orders
    6. If order has remaining_quantity > 0:
       a. user_manager.add_open_order(user_id, order)
    7. Send ORDER_ACK(order_id, status) to submitter
    8. Broadcast ORDER_BOOK_UPDATE for the affected symbol
    9. Broadcast TRADE records to all users (with anonymity applied)
    10. event_logger.log_order(order)
```

### 6.3 Client Components

#### 6.3.1 ClientConnector (`client/connector.py`)

Manages the WebSocket connection from the client side. Designed to run in a **background daemon thread** so it doesn't block the Excel main thread.

```python
class ClientConnector:
    username: str                  # User-chosen display name (sent in CONNECT)
    host: str
    port: int
    user_id: int | None            # Assigned by server in CONNECT_ACK
    _ws: WebSocketClientProtocol | None
    _loop: asyncio.AbstractEventLoop
    _thread: threading.Thread

    # Queues for cross-thread communication
    outgoing_queue: queue.Queue    # Main thread → WS thread (orders to send)
    incoming_queue: queue.Queue    # WS thread → Main thread (responses/updates)

    def start(self) -> None:
        """Start the background thread with asyncio event loop."""

    def stop(self) -> None:
        """Gracefully shut down the connection and thread."""

    def send(self, message: dict) -> None:
        """Thread-safe: put message on outgoing_queue (called from main thread)."""

    def poll(self) -> list[dict]:
        """Thread-safe: drain incoming_queue and return all pending messages."""

    # --- Internal async methods (run in daemon thread) ---
    async def _run(self) -> None:
        """Connect, send CONNECT(username), wait for CONNECT_ACK(user_id),
        then loop: send outgoing messages + receive incoming."""

    async def _send_loop(self) -> None:
        """Poll outgoing_queue and send via WebSocket."""

    async def _receive_loop(self) -> None:
        """Receive from WebSocket and put into incoming_queue."""
```

#### 6.3.2 TradingAPI (`client/api.py`)

High-level **synchronous** API for bot developers. Wraps ClientConnector.

```python
class TradingAPI:
    connector: ClientConnector

    def connect(self, host: str, port: int, username: str) -> bool
    def disconnect(self) -> None

    # Trading operations (blocking: send request, wait for response)
    def submit_limit_order(self, symbol: str, side: str, price: int, quantity: int) -> dict
    def submit_market_order(self, symbol: str, side: str, quantity: int) -> dict
    def cancel_order(self, order_id: int) -> dict
    def cancel_all(self, symbol: str = None) -> dict

    # Market data (returns latest cached data or fetches)
    def get_order_book(self, symbol: str) -> dict
    def get_my_orders(self) -> list[dict]
    def get_portfolio(self) -> dict

    # Event callbacks
    def on_trade(self, callback: Callable) -> None
    def on_order_book_update(self, callback: Callable) -> None
    def on_order_update(self, callback: Callable) -> None
    def on_game_event(self, callback: Callable) -> None
```

The blocking operations use an internal `threading.Event` to wait for the server's response message that matches the `request_id`.

#### 6.3.3 BotRunner (`client/bot_runner.py`)

```python
class BotRunner:
    api: TradingAPI                   # Shared API instance (for in-process mode)
    _thread: threading.Thread | None  # In-process bot thread
    _process: subprocess.Popen | None # Subprocess bot process

    # --- In-process mode (shares terminal's WebSocket connection) ---
    def run_inprocess(self, bot_func: Callable, api: TradingAPI) -> None:
        """Run a Python function in a daemon thread, passing the existing TradingAPI."""

    # --- Subprocess mode (own WebSocket connection, same user_id) ---
    def run_python_script(self, script_path: str, host: str, port: int, username: str) -> None:
        """Execute a Python script in a subprocess. Passes connection details as env vars."""

    def run_executable(self, exe_path: str, host: str, port: int, username: str) -> None:
        """Execute an .exe in a subprocess. Passes connection details as env vars."""

    def stop(self) -> None:
        """Terminate the running bot (thread or subprocess)."""

    @property
    def is_running(self) -> bool
```

**Two bot execution modes:**

| Mode | How it connects | Use case |
|------|----------------|----------|
| **In-process** | Shares existing `TradingAPI` via threading | Simple Python functions; low latency |
| **Subprocess** | Establishes own WebSocket connection with same `username` | .exe or .py that must run in a separate process; server allows multiple connections per `user_id` |

Bot scripts can import `TradingAPI` directly and connect:

```python
# Example bot (scripts/demo_bot.py)
from client.api import TradingAPI

api = TradingAPI()
api.connect("localhost", 8765, username="BotUser")

book = api.get_order_book("STOCK_A")
best_bid = book["best_bid"]
best_ask = book["best_ask"]

if best_bid and best_ask:
    mid = (best_bid + best_ask) // 2
    api.submit_limit_order("STOCK_A", "BUY", mid - 1, 5)
    api.submit_limit_order("STOCK_A", "SELL", mid + 1, 5)
```

### 6.4 Excel UI

#### 6.4.1 ExcelTerminal (`excel_ui/terminal.py`)

Top-level controller for one user's Excel terminal.

```python
class ExcelTerminal:
    app: xlwings.App
    wb: xlwings.Book
    connector: ClientConnector
    ui_manager: UIManager
    bot_runner: BotRunner
    _poll_timer: Any                # Scheduled timer for queue polling

    def launch(self, username: str, host: str, port: int) -> None:
        """Open Excel workbook, start connector, begin polling."""

    def shutdown(self) -> None:
        """Disconnect, stop bot, close Excel."""

    def _poll_incoming(self) -> None:
        """Called every ~200ms: drain incoming_queue, update UI."""
```

#### 6.4.2 UIManager (`excel_ui/ui_manager.py`)

Responsible for all Excel cell operations.

```python
class UIManager:
    wb: xlwings.Book
    sheet: xlwings.Sheet

    def setup_layout(self, instruments: list[str]) -> None:
        """Create initial sheet layout: headers, formatting, buttons, dropdowns."""

    def update_order_book(self, snapshot: dict) -> None:
        """Write order book data to the order book region."""

    def update_my_orders(self, orders: list[dict]) -> None:
        """Write user's open orders to the orders region."""

    def update_trade_history(self, trades: list[dict]) -> None:
        """Write user's trade history to the trade history region."""

    def update_portfolio(self, portfolio: dict) -> None:
        """Write cash, positions, PnL to the portfolio region."""

    def update_status(self, connected: bool, game_state: str, remaining: float) -> None:
        """Update connection status, game state, timer display."""

    def update_recent_trades(self, trades: list[dict]) -> None:
        """Write recent global trades (trade tape) to the recent trades region."""

    def update_events(self, events: list[dict]) -> None:
        """Append game events/news to the event feed."""

    def update_bot_status(self, running: bool, info: str) -> None:
        """Update bot running status and info text."""

    def show_results(self, results: dict) -> None:
        """Display final game results and rankings."""

    # --- Read methods (for button handlers) ---
    def read_order_entry(self) -> dict:
        """Read Side/Type/Symbol/Price/Qty from order entry cells."""

    def read_connection_info(self) -> dict:
        """Read Server/Port/Username from connection cells."""

    def read_bot_path(self) -> str:
        """Read bot script path from bot panel cells."""
```

All update methods use batch writes (`range.value = [[...]]`) wrapped in `app.screen_updating = False/True` to avoid flickering.

#### 6.4.3 Layout

The Excel workbook uses a single sheet:

**Sheet "Trading"** — main interaction surface:

```
┌──────────────────────────────────────────────────────────────────────┐
│ A1:F3  CONNECTION PANEL                                              │
│ Server, Port, Username, Connect button, Status, Game state, Timer    │
├─────────────────────────────┬────────────────────────────────────────┤
│ A5:E5  INSTRUMENT SELECTOR  │ J1:M15  PORTFOLIO PANEL               │
│ Dropdown for 1-5 instruments│ Cash, positions, avg cost, PnL        │
├─────────────────────────────┤                                        │
│ A7:E22 ORDER BOOK           │                                        │
│ Bid Qty|Bid Price|Ask Price │                                        │
│ |Ask Qty (per price level)  ├────────────────────────────────────────┤
│                             │ J17:M25  BOT PANEL                     │
├─────────────────────────────┤ Script path, Start/Stop, Status, Log   │
│ A24:E27 ORDER ENTRY         │                                        │
│ Side, Type, Symbol, Price,  ├────────────────────────────────────────┤
│ Qty, Submit/CancelAll btns  │ J27:M35  GAME EVENTS / NEWS           │
├─────────────────────────────┤ Timestamped event feed                 │
│ A29:G40 MY OPEN ORDERS      │                                        │
│ ID|Sym|Side|Price|Qty|Status│                                        │
│ |Cancel button per row      │                                        │
├─────────────────────────────┤                                        │
│ A42:F52 MY TRADE HISTORY    │ O1:S22  RECENT TRADES (Global Tape)     │
│ Time|Sym|Side|Price|Qty     │ Time|Sym|Price|Qty|Aggressor           │
└─────────────────────────────┴────────────────────────────────────────┘
```

No additional system-managed sheets are required in the default terminal layout.

### 6.5 Admin Panel

The admin panel connects to the same exchange server as a special user (username = `config.admin_username`). On connection, the server recognizes this username and grants admin privileges (`is_admin=True`).

**Admin capabilities:**

| Action | Protocol Message | Effect |
|--------|-----------------|--------|
| Start game | `ADMIN_START_GAME` | Transition to RUNNING, start timer |
| Pause game | `ADMIN_PAUSE_GAME` | Halt trading, freeze timer |
| Resume game | `ADMIN_RESUME_GAME` | Resume trading, resume timer |
| Stop game | `ADMIN_STOP_GAME` | Force end, trigger settlement |
| Inject event | `ADMIN_INJECT_EVENT` | Broadcast text message to all users |
| View status | `ADMIN_GET_STATUS` | See all users, positions, open orders, PnL |

The admin panel supports both:

- **CLI mode** (`scripts/start_admin.py --cli`): direct text commands
- **Excel mode** (`scripts/start_admin.py`): one-sheet dashboard with:
  - Command cell (`START` / `PAUSE` / `RESUME` / `STOP` / `NEWS`)
  - News input cell
  - Live user table
  - Live recent-events table
  - State/timer area and legend

---

## 7. Communication Protocol

### 7.1 Transport

- **WebSocket** over TCP on `localhost:8765` (configurable)
- All messages are **JSON text frames**
- Connection is persistent for the duration of the session

### 7.2 Message Envelope

Every message follows this structure:

```json
{
  "type": "MESSAGE_TYPE_STRING",
  "payload": {},
  "timestamp": 1709500000.123,
  "request_id": "optional-uuid-for-request-response-correlation"
}
```

- `type`: One of the message types defined below
- `payload`: Message-specific data
- `timestamp`: Unix timestamp (float, seconds)
- `request_id`: Optional. Client includes it on requests; server echoes it back on the corresponding response. Used by TradingAPI for blocking request-response matching.

### 7.3 Client → Server Messages

#### `CONNECT`
Sent immediately after WebSocket connection opens. The client provides a `username` (display name). The server assigns a numeric `user_id`.
```json
{"type": "CONNECT", "payload": {"username": "Alice"}}
```

#### `SUBMIT_ORDER`
```json
{
  "type": "SUBMIT_ORDER",
  "payload": {
    "symbol": "STOCK_A",
    "side": "BUY",
    "order_type": "LIMIT",
    "price": 100,
    "quantity": 10
  },
  "request_id": "req-001"
}
```
For market orders, `price` is omitted or `null`.

#### `CANCEL_ORDER`
```json
{"type": "CANCEL_ORDER", "payload": {"order_id": 42}, "request_id": "req-002"}
```

#### `CANCEL_ALL`
```json
{"type": "CANCEL_ALL", "payload": {"symbol": "STOCK_A"}, "request_id": "req-003"}
```
If `symbol` is omitted, cancels across all instruments.

#### `GET_ORDER_BOOK`
```json
{"type": "GET_ORDER_BOOK", "payload": {"symbol": "STOCK_A"}, "request_id": "req-004"}
```

#### `GET_MY_ORDERS`
```json
{"type": "GET_MY_ORDERS", "payload": {}, "request_id": "req-005"}
```

#### `GET_PORTFOLIO`
```json
{"type": "GET_PORTFOLIO", "payload": {}, "request_id": "req-006"}
```

### 7.4 Server → Client Messages

#### `CONNECT_ACK`
Server responds with the assigned numeric `user_id` and public game configuration. Followed immediately by `INITIAL_SYNC` with full state snapshot.
```json
{
  "type": "CONNECT_ACK",
  "payload": {
    "status": "OK",
    "user_id": 1,
    "username": "Alice",
    "game_state": "WAITING",
    "instruments": [
      {"symbol": "STOCK_A", "description": "Tech Company"},
      {"symbol": "STOCK_B", "description": "Energy Company"}
    ],
    "config": {
      "initial_capital": 100000,
      "position_limit": 100,
      "order_size_limit": 50,
      "tick_size": 1,
      "lot_size": 1,
      "anonymous_orderbook": true,
      "min_price": 1,
      "max_price": 999999,
      "game_duration_seconds": 300
    }
  }
}
```

#### `INITIAL_SYNC`
Sent immediately after `CONNECT_ACK`. Provides a full state snapshot so reconnecting clients can restore state.
```json
{
  "type": "INITIAL_SYNC",
  "payload": {
    "order_books": {"STOCK_A": {...}, "STOCK_B": {...}},
    "portfolio": {"cash": 100000, "positions": {...}, ...},
    "open_orders": [...],
    "recent_trades": [...],
    "market_summaries": {"STOCK_A": {"last": null, "high": null, "low": null, "volume": 0}, ...},
    "remaining_seconds": 300.0
  }
}
```

#### `ORDER_ACK`
Immediate response to SUBMIT_ORDER.
```json
{
  "type": "ORDER_ACK",
  "payload": {
    "order_id": 42,
    "status": "OPEN",
    "message": "Order accepted"
  },
  "request_id": "req-001"
}
```
On rejection:
```json
{
  "type": "ORDER_ACK",
  "payload": {
    "order_id": null,
    "status": "REJECTED",
    "message": "Insufficient cash"
  },
  "request_id": "req-001"
}
```

#### `ORDER_UPDATE`
Sent when an order's fill status changes (immediate fills or later fills when a resting order gets matched).
```json
{
  "type": "ORDER_UPDATE",
  "payload": {
    "order_id": 42,
    "status": "PARTIALLY_FILLED",
    "filled_quantity": 5,
    "remaining_quantity": 5,
    "last_fill_price": 101,
    "last_fill_quantity": 5
  }
}
```

#### `CANCEL_ACK`
```json
{
  "type": "CANCEL_ACK",
  "payload": {"order_id": 42, "status": "CANCELLED", "message": "OK"},
  "request_id": "req-002"
}
```

#### `ORDER_BOOK_UPDATE`
Broadcast to all connected users whenever the book changes.
```json
{
  "type": "ORDER_BOOK_UPDATE",
  "payload": {
    "symbol": "STOCK_A",
    "bids": [
      {"price": 101, "total_quantity": 15, "orders": [{"order_id": 7, "quantity": 10}, {"order_id": 12, "quantity": 5}]},
      {"price": 100, "total_quantity": 20, "orders": [{"order_id": 3, "quantity": 20}]}
    ],
    "asks": [
      {"price": 102, "total_quantity": 8, "orders": [{"order_id": 9, "quantity": 8}]}
    ],
    "best_bid": 101,
    "best_ask": 102
  }
}
```

#### `TRADE`
Broadcast to all users when a trade occurs. When `anonymous_orderbook=false`, includes `buyer_name`/`seller_name` (display names, not numeric IDs).
```json
{
  "type": "TRADE",
  "payload": {
    "trade_id": 5,
    "symbol": "STOCK_A",
    "price": 101,
    "quantity": 10,
    "aggressor_side": "BUY",
    "buyer_name": "Alice",
    "seller_name": "Bob"
  }
}
```
When `anonymous_orderbook=true`, `buyer_name` and `seller_name` are omitted.

#### `PORTFOLIO_UPDATE`
Sent only to the specific user whose portfolio changed.
```json
{
  "type": "PORTFOLIO_UPDATE",
  "payload": {
    "cash": 98990,
    "available_cash": 93990,
    "positions": {
      "STOCK_A": {"quantity": 10, "avg_cost": 101.0, "unrealized_pnl": 0},
      "STOCK_B": {"quantity": 0, "avg_cost": 0.0, "unrealized_pnl": 0}
    },
    "realized_pnl": 0,
    "total_pnl": 0
  }
}
```

#### `GAME_EVENT`
Broadcast to all users.
```json
{
  "type": "GAME_EVENT",
  "payload": {
    "event_type": "NEWS",
    "message": "Breaking: Company A reports record earnings!",
    "remaining_seconds": 180.5
  }
}
```
Event types include: `"GAME_START"`, `"GAME_PAUSE"`, `"GAME_RESUME"`, `"GAME_END"`, `"NEWS"`, `"TIMER_UPDATE"`.

`TIMER_UPDATE` is broadcast every second during `RUNNING` state, carrying `remaining_seconds` so clients can display a live countdown.

#### `GAME_RESULT`
Broadcast to all users at settlement.
```json
{
  "type": "GAME_RESULT",
  "payload": {
    "settlement_prices": {"STOCK_A": 105, "STOCK_B": 50},
    "rankings": [
      {"rank": 1, "user_id": 1, "username": "Alice", "final_pnl": 2500, "cash": 97500, "positions": {"STOCK_A": 50}},
      {"rank": 2, "user_id": 2, "username": "Bob", "final_pnl": -500, "cash": 102000, "positions": {"STOCK_A": -25}},
      {"rank": 3, "user_id": 3, "username": "Charlie", "final_pnl": -2000, "cash": 100500, "positions": {"STOCK_A": -25}}
    ],
    "your_final_pnl": 2500,
    "your_rank": 1
  }
}
```

#### `ERROR`
```json
{
  "type": "ERROR",
  "payload": {"code": "INVALID_MESSAGE", "message": "Unknown message type"},
  "request_id": "req-xyz"
}
```

### 7.5 Admin Messages (Client → Server)

These are only accepted from connections where `username == config.admin_username` (i.e., `UserState.is_admin == True`).

| Type | Payload | Server Action |
|------|---------|---------------|
| `ADMIN_START_GAME` | `{}` | Start game, broadcast `GAME_EVENT(GAME_START)` |
| `ADMIN_PAUSE_GAME` | `{}` | Pause, broadcast `GAME_EVENT(GAME_PAUSE)` |
| `ADMIN_RESUME_GAME` | `{}` | Resume, broadcast `GAME_EVENT(GAME_RESUME)` |
| `ADMIN_STOP_GAME` | `{}` | Force end, settle, broadcast `GAME_RESULT` |
| `ADMIN_INJECT_EVENT` | `{"message": "..."}` | Broadcast `GAME_EVENT(NEWS)` to all users |
| `ADMIN_GET_STATUS` | `{}` | Reply with full system snapshot (all users, all books, all trades) |

---

## 8. Order Matching Logic

### 8.1 Price-Time Priority (FIFO)

The matching engine uses **price-time priority**, the standard algorithm for most exchanges:

1. **Price priority**: Better-priced orders match first (lower ask, higher bid)
2. **Time priority**: Among orders at the same price, the order that arrived first matches first (FIFO)

Since `order_id` is monotonically increasing, it serves as the time priority tiebreaker. Orders within the same price level are stored in a `deque` (FIFO).

### 8.2 Limit Order Matching

**LIMIT BUY at price P, quantity Q:**

```
trades = []
while Q > 0 AND best_ask exists AND best_ask.price <= P:
    resting = best_ask_order (first in FIFO at best ask price)
    fill_qty = min(Q, resting.remaining_quantity)
    fill_price = resting.price   # RESTING order's price

    Create Trade(price=fill_price, quantity=fill_qty, buyer=incoming, seller=resting)
    trades.append(trade)

    Update incoming: filled_quantity += fill_qty
    Update resting: filled_quantity += fill_qty

    If resting is fully filled:
        Remove resting from order book
        Set resting.status = FILLED
    Q -= fill_qty

If Q > 0:  # Remaining quantity rests in the book
    Add incoming order to bid book at price P
    incoming.status = OPEN (or PARTIALLY_FILLED if some was filled)
Else:
    incoming.status = FILLED

return trades
```

**LIMIT SELL at price P, quantity Q:** (symmetric)

```
while Q > 0 AND best_bid exists AND best_bid.price >= P:
    (match against bids, highest price first)
    fill_price = resting bid's price
    ...
If Q > 0: add to ask book at price P
```

### 8.3 Market Order Matching

**MARKET BUY, quantity Q:**

```
trades = []
while Q > 0 AND best_ask exists:
    resting = best_ask_order
    fill_qty = min(Q, resting.remaining_quantity)
    fill_price = resting.price

    Create Trade(...)
    trades.append(trade)
    ... (same update logic as limit)
    Q -= fill_qty

If trades is empty:
    incoming.status = REJECTED  # No liquidity
Elif Q > 0:
    incoming.status = PARTIALLY_FILLED  # Some filled, rest auto-cancelled
Else:
    incoming.status = FILLED
return trades
```

Market orders **never rest** in the order book. Unfilled portions are automatically cancelled.

### 8.4 Trade Price Determination

The execution price is always the **resting order's price** (the order already in the book), not the aggressor's price. This is standard practice:

| Scenario | Incoming | Resting | Trade Price |
|----------|----------|---------|-------------|
| Buy limit 105 hits ask at 102 | Limit Buy @ 105 | Limit Sell @ 102 | **102** |
| Sell limit 98 hits bid at 100 | Limit Sell @ 98 | Limit Buy @ 100 | **100** |
| Market buy hits ask at 102 | Market Buy | Limit Sell @ 102 | **102** |

### 8.5 Edge Cases

| Case | Behavior |
|------|----------|
| Market order, empty book | `REJECTED` — no trades |
| Market order, partial liquidity | Fill available portion, auto-cancel rest → `PARTIALLY_FILLED` |
| Limit order crosses spread entirely | Fills immediately against resting orders, nothing rests |
| Self-trade (user trades against own order) | Allowed in v1 (not prevented) |
| Multiple resting orders at same price | FIFO: oldest order fills first |
| Order exactly equals resting qty | Both become `FILLED` |

---

## 9. Game Mechanics

### 9.1 Game Lifecycle

1. **WAITING**: Exchange server starts. Admin and users connect. No trading yet. Users see the instrument list and game parameters.
2. **RUNNING**: Admin starts the game. Countdown timer begins. Users can submit/cancel orders. Order book updates are broadcast in real-time.
3. **PAUSED** (optional): Admin pauses. All order operations are rejected. Timer is frozen. Connections stay alive.
4. **SETTLING**: Game ends (timer or admin stop). All open orders are cancelled. Positions are settled at fair value. PnL and rankings are computed.
5. **FINISHED**: Results are broadcast. No further actions. Server can be shut down or reset for next game.

### 9.2 Cash Management

Each user starts with `initial_capital` (integer).

**Cash flows:**
- **Buy trade**: `cash -= trade_price × trade_quantity` (cash goes to seller)
- **Sell trade**: `cash += trade_price × trade_quantity` (cash received from buyer)

**Cash reservation** for open buy limit orders:
```
reserved_cash = Σ(order.price × order.remaining_quantity)  for all open buy limit orders
available_cash = cash - reserved_cash
```

New buy limit orders are validated against `available_cash`. When an order cancels or fills, the reservation is released. If a limit buy fills at a resting ask price lower than the limit price, the user pays less than reserved — the difference is automatically freed.

### 9.3 Position Tracking

Per-instrument, per-user:
- `quantity`: net position (+ = long, - = short)
- `total_cost`: accumulated cost basis of the current position
- `avg_cost`: `total_cost / abs(quantity)` (float, for display only)

**Opening trade** (increasing absolute position):
```
total_cost += trade_price × trade_qty
quantity += trade_qty (for buy) or -= trade_qty (for sell)
```

**Closing trade** (decreasing absolute position):
```
closed_qty = min(trade_qty, abs(current_position))
realized_pnl += (trade_price - avg_cost) × closed_qty   (for closing a long)
realized_pnl += (avg_cost - trade_price) × closed_qty   (for closing a short)
total_cost -= avg_cost × closed_qty   (reduce cost basis proportionally)
quantity changes toward zero
```

**Flipping** (e.g., long 10 → sell 15 → short 5): treated as a close of 10 + open of 5.

### 9.4 Settlement & PnL

When the game ends:

```
For each user:
    1. Cancel all open orders → release reserved cash
    2. For each instrument:
         unrealized_pnl_i = position_i × (fair_value_i - avg_cost_i)
    3. final_pnl = (cash + Σ(position_i × fair_value_i)) - initial_capital
       Equivalently: final_pnl = realized_pnl + Σ(unrealized_pnl_i)
    4. Assign ranking by final_pnl (descending)
```

**Zero-sum verification**: since every trade has a buyer and seller at the same price and quantity, and fair value settlement is symmetric, `Σ(all users' final_pnl) = 0`.

---

## 10. Configuration Reference

All game parameters are set in a `MarketConfig` object, typically loaded from a JSON file.

### 10.1 Example Configuration

```json
{
  "instruments": [
    {"symbol": "STOCK_A", "fair_value": 100, "description": "Tech Company"},
    {"symbol": "STOCK_B", "fair_value": 50, "description": "Energy Company"}
  ],
  "game_duration_seconds": 300,
  "initial_capital": 100000,
  "position_limit": 100,
  "order_size_limit": 50,
  "tick_size": 1,
  "lot_size": 1,
  "anonymous_orderbook": true,
  "min_price": 1,
  "max_price": 999999,
  "admin_username": "ADMIN",
  "host": "localhost",
  "port": 8765
}
```

### 10.2 Parameter Reference

| Parameter | Type | Default | Description |
|-----------|------|---------|-------------|
| `instruments` | `list[InstrumentConfig]` | *required* | 1–5 instruments. Each has `symbol`, `fair_value`, optional `description`. |
| `game_duration_seconds` | `int` | *required* | Game length in seconds. |
| `initial_capital` | `int` | *required* | Starting cash for each user. |
| `position_limit` | `int` | *required* | Max absolute position per instrument per user. |
| `order_size_limit` | `int` | *required* | Max quantity per single order. |
| `tick_size` | `int` | `1` | Minimum price increment. All prices must be divisible by this. |
| `lot_size` | `int` | `1` | Minimum quantity increment. All quantities must be divisible by this. |
| `anonymous_orderbook` | `bool` | `true` | If true, user IDs are hidden in order book broadcasts and trade broadcasts. |
| `min_price` | `int` | `1` | Minimum allowed order price. |
| `max_price` | `int` | `999999` | Maximum allowed order price. |
| `admin_username` | `str` | `"ADMIN"` | The username that gets admin/game-master privileges. |
| `host` | `str` | `"localhost"` | WebSocket server bind address. |
| `port` | `int` | `8765` | WebSocket server port. |

---

## 11. API Reference

### 11.1 TradingAPI (for bot developers)

```python
from client.api import TradingAPI

api = TradingAPI()
api.connect("localhost", 8765, username="MyBot")  # username, not user_id

# Submit a limit buy order
result = api.submit_limit_order("STOCK_A", "BUY", price=100, quantity=10)
# result: {"order_id": 42, "status": "OPEN", "message": "Order accepted"}

# Submit a market sell order
result = api.submit_market_order("STOCK_A", "SELL", quantity=5)
# result: {"order_id": 43, "status": "FILLED", "message": "..."}

# Cancel an order
result = api.cancel_order(42)
# result: {"order_id": 42, "status": "CANCELLED", "message": "OK"}

# Cancel all orders for a symbol
api.cancel_all("STOCK_A")

# Get order book
book = api.get_order_book("STOCK_A")
# book: {"bids": [...], "asks": [...], "best_bid": 99, "best_ask": 101}

# Get my portfolio
portfolio = api.get_portfolio()
# portfolio: {"cash": 99000, "positions": {"STOCK_A": {"quantity": 10, ...}}, ...}

# Register callbacks for real-time updates
api.on_trade(lambda t: print(f"Trade: {t['symbol']} @ {t['price']}"))
api.on_order_book_update(lambda b: print(f"Book updated: {b['symbol']}"))
api.on_order_update(lambda o: print(f"Order {o['order_id']}: {o['status']}"))
api.on_game_event(lambda e: print(f"Event: {e['message']}"))

# Disconnect when done
api.disconnect()
```

### 11.2 Excel UI Operations

| Excel Action | What Happens |
|-------------|--------------|
| Click **Connect** | Reads Server/Port/Username cells → connects to exchange |
| Click **Submit Order** | Reads Side/Type/Symbol/Price/Qty cells → sends SUBMIT_ORDER |
| Click **Cancel** (per row) | Reads order_id from that row → sends CANCEL_ORDER |
| Click **Cancel All** | Sends CANCEL_ALL |
| Click **Start Bot** | Reads script path → launches BotRunner |
| Click **Stop Bot** | Terminates bot subprocess |
| Select instrument dropdown | Switches displayed order book to selected instrument |

UI note: the sheet includes a stricter trading panel with action cells styled as buttons (`CONNECT`, `SUBMIT ORDER`, `CANCEL ALL`, `START BOT`, `STOP BOT`) and input constraints:
- `Side`: BUY/SELL dropdown
- `Type`: LIMIT/MARKET dropdown
- `Symbol`: instrument dropdown
- `Qty`: positive integer validation
- `Price`: positive integer validation (required for LIMIT, ignored for MARKET)

Styling note:
- Input cells use gray background and blue+bold text (including default example values).
- Hint/legend cells use pale yellow background + italic text.
- Grid-like dense borders are removed; each functional module is wrapped by a thick black border.
- Button mechanism (VBA command queue):
  - The workbook is saved as `mmg_terminal.xlsm` so it can hold VBA macros.
  - Each shape button has `OnAction = "MMG_<Action>"`, pointing to a VBA Sub embedded in the workbook's `MMGMacros` module.
  - On click, the VBA Sub reads cell values, validates them, and writes a `cmd_<timestamp>.json` file to `<workbook_dir>/__mmg_cmds/`.
  - The Python polling loop (`ExcelTerminal._poll_cmd_queue`) picks up the file within ~200 ms, executes the action, and deletes the file.
  - Per-row Cancel buttons in the My Orders table are named `MMG_CANCEL_<order_id>`; the VBA `MMG_CancelOrder` macro extracts the ID from `Application.Caller`.
  - Prerequisite: Excel macros must be enabled (click "Enable Macros" when the workbook opens). No xlwings add-in needed.
  - Fallback: active-cell click detection is still available as an ultimate last resort if macros are disabled.

#### 11.3 UI Style Spec (Source of Truth)

Use this checklist when validating visual consistency:

| Region / Cell | Type | Expected Style |
|---|---|---|
| User input cells (`B1`,`D1`,`B2`,`B5`,`B24`,`D24`,`B25`,`D25`,`F25`,`K17`) | Input | Gray background + blue/bold text |
| User hint area (`A4:F4`,`A27:F28`) | Hint | Pale yellow + italic |
| User display status (`D2`,`D3`,`F3`, books/tables/portfolio/events/trade tape panels) | Display | Light green background |
| User neutral labels (`E2`,`E3`) | Neutral | White background |
| User action anchors (`A3`,`A26`,`C26`,`J18`,`L18`) | Action | Shape button calling VBA macro (`MMG_Connect` etc.); active-cell fallback if macros disabled |
| My Orders Cancel column (`H30:H40`) | Action | Per-row shape buttons named `MMG_CANCEL_<id>` calling `MMG_CancelOrder` VBA macro |
| Admin command/news (`B5`,`B6`) | Input | Gray background; filled values blue+bold |
| Admin state row (`A7:C7`) | Display | Light green (`WAITING` also display, not input) |
| Admin hint area (`D5:E6`, legend hint block) | Hint | Pale yellow + italic |
| Module boundaries (both sheets) | Structure | Thick black outer border per module; user right panel uses `O:S` range |

---

## 12. Usage Guide

### 12.1 Starting the Exchange Server

```bash
python scripts/start_exchange.py --config path/to/game_config.json
```

The server will:
1. Load the configuration
2. Initialize Market instances for each instrument
3. Start the WebSocket server
4. Print `Exchange server started on ws://localhost:8765`
5. Wait for admin to start the game

### 12.2 Launching a User Terminal

```bash
python scripts/start_terminal.py --user Alice --host localhost --port 8765
```

This will:
1. Open a new Excel workbook from template
2. Connect to the exchange in the background
3. Display game status and instrument info
4. User can now prepare orders and wait for game start

### 12.3 Admin Operations

```bash
python scripts/start_admin.py --host localhost --port 8765
```

The admin panel opens with controls for:
- **Start Game**: begins the countdown
- **Pause/Resume**: halt and resume trading
- **Stop Game**: force end and settle
- **Inject Event**: type a message and broadcast to all users
- **Monitor**: view all user positions, PnL, open orders

Admin Excel input example:
- In `B5` (gray input cell), type command: `START` / `PAUSE` / `RESUME` / `STOP` / `NEWS`
- In `B6` (gray input cell), type event text (used when `B5=NEWS`)
- Example:
  1. `B5 = START`
  2. After game begins, `B6 = Fed surprise hike +50bps`
  3. `B5 = NEWS` to broadcast `B6`

### 12.4 End-to-End Demo Flow (Admin + 2 Users)

1. Start exchange server:
   ```bash
   python scripts/start_exchange.py --config examples/game_config.json
   ```
2. Launch admin panel:
   ```bash
   python scripts/start_admin.py --host localhost --port 8765
   ```
3. Launch two user terminals:
   ```bash
   python scripts/start_terminal.py --user Alice --host localhost --port 8765
   python scripts/start_terminal.py --user Bob --host localhost --port 8765
   ```
4. In each user Excel:
   - `Server=localhost`, `Port=8765`, `Username=Alice` or `Bob`, `Instrument=STOCK_A`
   - Click shape button `CONNECT`
5. In admin Excel:
   - Set `B5=START`
6. Trade test:
   - Alice: `BUY LIMIT STOCK_A 99 x 5`, click `SUBMIT ORDER`
   - Bob: `SELL LIMIT STOCK_A 99 x 5`, click `SUBMIT ORDER`
7. Verify:
   - User `Status` = `Connected`
   - Admin panel shows orders being matched and user positions updating
   - **Note**: User terminal live display (order book, my orders, portfolio) is currently not updating in real-time (known issue being debugged). Orders are successfully submitted and matched on the server side.

### 12.5 Writing a Trading Bot

Create a Python script that uses `TradingAPI`:

```python
"""Simple market-making bot."""
import time
from client.api import TradingAPI

api = TradingAPI()
api.connect("localhost", 8765, username="MMBot")

SYMBOL = "STOCK_A"
SPREAD = 2
SIZE = 5

while True:
    book = api.get_order_book(SYMBOL)
    if book["best_bid"] and book["best_ask"]:
        mid = (book["best_bid"] + book["best_ask"]) // 2
        api.cancel_all(SYMBOL)
        api.submit_limit_order(SYMBOL, "BUY", mid - SPREAD, SIZE)
        api.submit_limit_order(SYMBOL, "SELL", mid + SPREAD, SIZE)
    time.sleep(1)
```

To run from within Excel: enter the script path in the Bot Panel and click **Start Bot**.

---

## 13. Testing

### Unit Tests

```bash
python -m pytest tests/ -v
```

| Test File | Coverage |
|-----------|----------|
| `test_order_book.py` | Add, remove, best_bid/ask, snapshot, edge cases |
| `test_matching_engine.py` | Limit/market matching, partial fills, no liquidity, FIFO order |
| `test_user_manager.py` | Registration, validation, trade application, PnL, settlement |
| `test_protocol.py` | Message building, parsing, envelope format |
| `test_game_controller.py` | State transitions: start/pause/resume/stop, timer callback behavior |
| `test_event_logger.py` | Append-only event log queries and CSV export |
| `test_server_protocol_sync.py` | `INITIAL_SYNC` payload structure and open-order restoration |
| `test_terminal_connect.py` | Terminal reconnect path avoids nested relaunch and replaces API safely |

### Integration Tests

`test_integration.py` runs a full scenario:
1. Start exchange server in a background thread
2. Connect multiple simulated clients
3. Submit a sequence of orders
4. Verify matching, fills, portfolio updates, settlement

### Manual Testing Checklist

- [ ] Single user: submit limit, see it in order book
- [ ] Two users: crossing orders produce a trade
- [ ] Market order against existing limit
- [ ] Cancel order removes from book
- [ ] Position limit enforcement
- [ ] Cash reservation prevents over-commitment
- [ ] Game timer expires → settlement
- [ ] Admin inject event → appears in all terminals
- [ ] Bot connects and trades automatically
- [ ] Excel UI updates in real-time without freezing

---

## 14. Dependencies

### requirements.txt

```
websockets>=12.0
xlwings>=0.31.0
sortedcontainers>=2.4
```

### System Requirements

- **Python** ≥ 3.11
- **Microsoft Excel** (installed, for xlwings COM automation)
- **Windows** (xlwings COM works on Windows; macOS support is partial)
- **WSL/Linux server option**: supported for exchange server; use project virtualenv (`.venv`) for dependency isolation

Environment note:
- Server can run on Windows Python or WSL Python
- Excel user/admin terminals should run on Windows Python to access Excel COM

### Optional (Development)

```
pytest>=7.0
```
