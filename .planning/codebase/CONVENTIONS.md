# Coding Conventions

## Language & Version

**Python 3.12/3.13** with modern syntax features:
- Type hints throughout
- `from __future__ import annotations` for forward references
- Dataclasses for data models
- Union types with `|` syntax (e.g., `int | None`)
- Async/await patterns

## Naming Conventions

### Functions & Variables
**snake_case** for all functions, methods, and variables:
```python
def submit_order(self, order: Order) -> list[Trade]:
    remaining_quantity = order.quantity - order.filled_quantity
    best_ask_price = self.get_best_ask_price()
```

### Classes
**PascalCase** for all class names:
```python
class OrderBook:
class MatchingEngine:
class UserManager:
class ExchangeServer:
```

### Constants
**UPPER_CASE** for module-level constants:
```python
DEFAULT_HOST = "localhost"
DEFAULT_PORT = 8765
WS_MAX_MESSAGE_SIZE = 1_048_576
TIMER_BROADCAST_INTERVAL_S = 1.0
```

### Private Members
**Leading underscore** for private/internal methods and attributes:
```python
def _match_limit_order(self, book: OrderBook, order: Order) -> list[Trade]:
    """Internal matching logic."""

self._next_order_id: int = 1
self._pending: dict[str, tuple[threading.Event, list]] = {}
```

### Type Aliases
No explicit type aliases defined; inline type hints used throughout.

## Type Hints

### Comprehensive Annotations
All function signatures include type hints for parameters and return values:
```python
def add_order(self, order: Order) -> None:
    """Insert a resting order into the book at its price level."""

def remove_order(self, order_id: int) -> Order | None:
    """Remove an order by ID from the book."""

def get_snapshot(self, anonymous: bool = True) -> dict:
    """Return full order book snapshot."""
```

### Optional Types
Use `| None` syntax (not `Optional[T]`):
```python
price: int | None               # Limit price; None for MARKET orders
self.user_id: int | None = None
```

### Collection Types
Use built-in generics (Python 3.9+):
```python
self.bids: SortedDict[int, deque[Order]] = SortedDict()
self.orders_by_id: dict[int, Order] = {}
positions: dict[str, PositionInfo] = field(default_factory=dict)
```

### Callable Types
```python
on_game_end: Callable[[], Awaitable[None]]
on_timer_tick: Callable[[float], Awaitable[None]]
```

## Documentation Style

### Module Docstrings
Every module starts with a comprehensive docstring explaining purpose and key concepts:
```python
"""OrderBook: per-instrument sorted bid/ask book.

Data structure:
    bids: SortedDict[int, deque[Order]]  — price levels sorted ascending;
          iterate with reversed() to get highest-first (best bid).
    asks: SortedDict[int, deque[Order]]  — price levels sorted ascending;
          iterate forward for lowest-first (best ask).
    orders_by_id: dict[int, Order]       — O(1) lookup for cancel.

Each price level holds a deque of Orders in FIFO arrival order.
Empty price levels are removed immediately.
"""
```

### Function Docstrings
Functions include purpose, algorithm explanation, args, returns, and side effects:
```python
def process_order(self, book: OrderBook, order: Order) -> list[Trade]:
    """Match an incoming order against the book.

    Dispatch to limit or market matching based on order.order_type.
    After matching, if the order has remaining quantity and is a LIMIT order,
    it rests in the book. Market orders never rest.

    Args:
        book: The OrderBook for the order's instrument.
        order: The incoming order (freshly created, not yet in book).

    Returns:
        List of Trade objects produced by this order (may be empty).

    Side effects:
        - Modifies resting orders in the book (filled_quantity, status).
        - Removes fully filled resting orders from the book.
        - Adds the incoming order to the book if it rests (limit with remainder).
    """
```

### Algorithm Documentation
Complex algorithms include step-by-step "Logic:" sections:
```python
def _match_limit_order(self, book: OrderBook, order: Order) -> list[Trade]:
    """Match a limit order against the opposite side of the book.

    Algorithm (BUY side — SELL is symmetric):
        trades = []
        while order.remaining > 0:
            best_ask = book.get_best_ask()
            if best_ask is None or best_ask.price > order.price:
                break                          # no more matchable asks
            resting = best_ask order (first in FIFO at that price)
            fill_qty = min(order.remaining, resting.remaining)
            fill_price = resting.price         # RESTING order's price
            trade = _execute_match(order, resting, fill_price, fill_qty)
            trades.append(trade)
            if resting is fully filled:
                remove resting from book, set status FILLED
        if order.remaining > 0:
            add order to book (bid side)
            order.status = OPEN or PARTIALLY_FILLED
        else:
            order.status = FILLED
        return trades
    """
```

### Property Documentation
Properties include brief docstrings:
```python
@property
def remaining_quantity(self) -> int:
    return self.quantity - self.filled_quantity

@property
def available_cash(self) -> int:
    """Cash available for new buy orders = cash - reserved_cash."""
    return self.cash - self.reserved_cash
```

## Code Organization

### Module Structure
Standard section ordering within modules:
1. Module docstring
2. Imports (`from __future__` first, then stdlib, then third-party, then local)
3. Constants/globals
4. Classes
5. Module-level functions

### Class Structure
Standard section ordering within classes:
1. Class docstring
2. `__init__` method
3. Public methods (grouped by functionality with section comments)
4. Properties
5. Private/internal methods (prefixed with `_`)
6. Dunder methods (`__len__`, `__repr__`, etc.)

Example from `exchange/order_book.py`:
```python
class OrderBook:
    """Full-depth order book for a single instrument."""

    def __init__(self, symbol: str) -> None:
        # ...

    # ------------------------------------------------------------------
    # Mutators
    # ------------------------------------------------------------------

    def add_order(self, order: Order) -> None:
        # ...

    def remove_order(self, order_id: int) -> Order | None:
        # ...

    # ------------------------------------------------------------------
    # Queries
    # ------------------------------------------------------------------

    def get_best_bid_price(self) -> int | None:
        # ...

    # ------------------------------------------------------------------
    # Helpers
    # ------------------------------------------------------------------

    def get_all_orders_for_user(self, user_id: int) -> list[Order]:
        # ...

    def __len__(self) -> int:
        # ...
```

### Section Dividers
Use comment lines to separate logical sections:
```python
# ------------------------------------------------------------------
# Connection handling
# ------------------------------------------------------------------

# ==================================================================
# Server lifecycle
# ==================================================================
```

## Data Models

### Dataclasses
Use `@dataclass` for data-centric classes:
```python
from dataclasses import dataclass, field

@dataclass
class Order:
    """A single order in the system."""

    order_id: int
    user_id: int
    symbol: str
    side: OrderSide
    order_type: OrderType
    price: int | None
    quantity: int
    filled_quantity: int = 0
    status: OrderStatus = OrderStatus.OPEN
    timestamp: float = 0.0
```

### Enums
Use `str, Enum` for string-based enums (JSON serialization):
```python
from enum import Enum

class OrderSide(str, Enum):
    BUY = "BUY"
    SELL = "SELL"

class OrderType(str, Enum):
    LIMIT = "LIMIT"
    MARKET = "MARKET"
```

### Serialization
Provide `to_dict()` methods for protocol serialization:
```python
def to_dict(self, username: str | None = None) -> dict:
    """Serialize to dict for protocol messages."""
    d = {
        "order_id": self.order_id,
        "user_id": self.user_id,
        "symbol": self.symbol,
        "side": self.side.value,
        "order_type": self.order_type.value,
        # ...
    }
    if username is not None:
        d["username"] = username
    return d
```

## Error Handling

### Validation Pattern
Return `(bool, str)` tuples for validation:
```python
def validate_order(self, user_id: int, order: Order) -> tuple[bool, str]:
    """Validate an order before submission.

    Returns:
        (True, "") if valid, (False, reason) if invalid.
    """
    user = self.users.get(user_id)
    if user is None:
        return False, "User not found"

    if order.quantity <= 0:
        return False, "Quantity must be positive"

    # ... more checks

    return True, ""
```

### Exception Usage
Exceptions for exceptional conditions:
```python
if self.state != GameState.WAITING:
    raise RuntimeError(f"Cannot start from state {self.state.value}")

if self.connector is None:
    raise RuntimeError("Not connected")
```

### Logging
Use module-level loggers:
```python
import logging

logger = logging.getLogger("mmg.exchange")

logger.info("Starting exchange server at ws://%s:%s", host, port)
logger.error(f"[API] Callback error for {msg_type_raw}: {e}")
logger.exception("Connect click failed: %s", exc)
```

## Async/Await Patterns

### Async Functions
Use `async def` for coroutines:
```python
async def start_game(self) -> None:
    """Transition WAITING → RUNNING. Start the countdown timer."""
    if self.state != GameState.WAITING:
        raise RuntimeError(f"Cannot start from state {self.state.value}")
    self.state = GameState.RUNNING
    self._start_time = time.time()
    if self._timer_task is None or self._timer_task.done():
        self._timer_task = asyncio.create_task(self._timer_loop())
```

### Task Management
```python
self._timer_task = asyncio.create_task(self._timer_loop())

if self._timer_task and not self._timer_task.done():
    self._timer_task.cancel()
```

### Async Callbacks
```python
on_game_end: Callable[[], Awaitable[None]]

async def _on_game_end(self) -> None:
    """Callback invoked when game ends."""
    await self._broadcast_game_event("GAME_END", "Game has ended")
```

## Threading Patterns

### Background Threads
Use daemon threads for background tasks:
```python
self._thread = threading.Thread(
    target=self._thread_entry,
    daemon=True,
    name="mmg-client-connector"
)
self._thread.start()
```

### Thread-Safe Queues
```python
import queue

self.outgoing_queue: queue.Queue[str] = queue.Queue()
self.incoming_queue: queue.Queue[dict] = queue.Queue()

# Producer
self.outgoing_queue.put(message)

# Consumer
try:
    msg = self.incoming_queue.get_nowait()
except queue.Empty:
    pass
```

### Thread Events
```python
self._stop_event = threading.Event()

# Signal stop
self._stop_event.set()

# Check if stopped
if self._stop_event.is_set():
    break
```

## Import Organization

### Import Order
1. `from __future__ import annotations` (always first)
2. Standard library imports
3. Third-party imports
4. Local imports

Example from `exchange/matching_engine.py`:
```python
from __future__ import annotations

import time
from exchange.order import Order
from exchange.trade import Trade
from exchange.order_book import OrderBook
from common.enums import OrderSide, OrderType, OrderStatus
```

### Import Style
- Use explicit imports: `from module import Class` (not `import module`)
- Group related imports on separate lines
- No wildcard imports (`from module import *`)

## File Paths

All file paths referenced in code use forward slashes and are typically constructed with `pathlib.Path`:
```python
from pathlib import Path

path = Path(__file__).resolve().parent.parent
config_path = Path("examples/game_config.json")
```

## Configuration

### JSON Configuration
Game configuration stored in JSON files:
```python
@classmethod
def from_json(cls, path: str | Path) -> MarketConfig:
    """Load config from a JSON file."""
    with open(path, "r", encoding="utf-8") as f:
        data = json.load(f)
    return cls.from_dict(data)
```

### Constants Module
Shared constants in `common/config.py`:
```python
DEFAULT_HOST = "localhost"
DEFAULT_PORT = 8765
UI_POLL_INTERVAL_MS = 200
```

## Code Style Notes

### No Automated Formatting
- No black, isort, or autopep8 configuration
- Code appears manually formatted
- Consistent 4-space indentation
- Line length varies (no strict limit enforced)

### No Static Analysis
- No pylint, flake8, or mypy configuration files
- No pre-commit hooks
- Type hints present but not enforced by tooling

### Readability Focus
- Descriptive variable names over abbreviations
- Explicit over implicit
- Comments explain "why", code shows "how"
- Algorithm explanations in docstrings

## Example: Complete Module Pattern

See `exchange/order_book.py` for a canonical example following all conventions:
- Module docstring with data structure explanation
- Comprehensive type hints
- Section dividers for organization
- Detailed function docstrings with Logic sections
- Properties for computed values
- Helper methods marked private with `_`
