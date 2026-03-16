# Testing Strategy

## Testing Framework

**pytest >= 7.0** is the sole testing framework used across the project.

No additional testing tools configured:
- No coverage measurement (pytest-cov)
- No test configuration files (pytest.ini, tox.ini)
- No CI/CD pipelines
- No pre-commit hooks

## Test Organization

### Test Location
All tests are located in the `tests/` directory at project root:
```
tests/
├── __init__.py
├── test_order_book.py
├── test_matching_engine.py
├── test_user_manager.py
├── test_game_controller.py
├── test_protocol.py
├── test_event_logger.py
├── test_integration.py
├── test_server_protocol_sync.py
├── test_terminal_connect.py
└── test_vba_button.py
```

Additional test file at root:
- `test_message_flow.py` (standalone test)

### Naming Conventions
- Test files: `test_*.py`
- Test functions: `test_<description>()`
- Helper functions: `_<name>()` (private, not collected by pytest)

## Test Coverage by Component

### 1. Core Exchange Components

#### OrderBook (`tests/test_order_book.py`)
Tests the sorted bid/ask book data structure:
```python
def test_best_bid_ask_and_snapshot() -> None:
    """Verify best bid/ask calculation and snapshot generation."""
    book = OrderBook("STOCK_A")
    # Add orders at different price levels
    # Assert best_bid, best_ask, mid_price
    # Verify snapshot structure

def test_remove_and_user_filter() -> None:
    """Test order removal and user-specific filtering."""
    # Add orders for multiple users
    # Filter by user_id
    # Remove specific orders
    # Verify state consistency
```

**Coverage**: Best bid/ask calculation, order insertion/removal, user filtering, snapshot generation, anonymous mode.

#### MatchingEngine (`tests/test_matching_engine.py`)
Tests price-time priority matching logic:
```python
def test_limit_cross_matches_resting_price() -> None:
    """Verify trade price is always the resting order's price."""
    book = OrderBook("STOCK_A")
    engine = MatchingEngine()
    resting_ask = _limit(1, 10, OrderSide.SELL, 101, 5)
    book.add_order(resting_ask)

    incoming_buy = _limit(2, 11, OrderSide.BUY, 103, 5)
    trades = engine.process_order(book, incoming_buy)

    assert len(trades) == 1
    assert trades[0].price == 101  # Resting price, not 103
    assert incoming_buy.status == OrderStatus.FILLED

def test_market_order_partial_fill() -> None:
    """Market orders fill against available liquidity."""
    # Add limited liquidity
    # Submit market order for larger quantity
    # Verify partial fill, no resting order

def test_fifo_at_same_price_level() -> None:
    """Orders at same price level match in FIFO order."""
    # Add two orders at same price
    # Submit crossing order
    # Verify first order matched first
```

**Coverage**: Limit order matching, market order execution, FIFO priority, partial fills, price-time priority, order status transitions.

#### UserManager (`tests/test_user_manager.py`)
Tests user state, validation, and PnL calculation:
```python
def test_validate_limit_buy_with_cash_reservation() -> None:
    """Verify cash reservation for open buy limit orders."""
    um = UserManager(_cfg())
    u = um.register_user("Alice")
    o1 = Order(..., side=OrderSide.BUY, price=100, quantity=20)

    ok, _ = um.validate_order(u.user_id, o1)
    assert ok
    um.add_open_order(u.user_id, o1)
    assert u.reserved_cash == 2000
    assert u.available_cash == 8000

def test_apply_trade_updates_cash_and_position() -> None:
    """Trade application updates both parties' cash and positions."""
    # Create buyer and seller
    # Apply trade
    # Verify cash debited/credited
    # Verify position quantities

def test_settle_ranking_order() -> None:
    """Settlement ranks users by final capital."""
    # Create users with different capital
    # Call settle()
    # Verify ranking order
```

**Coverage**: User registration, order validation (cash, position limits, price bounds), cash reservation, trade application, position tracking, settlement ranking.

#### GameController (`tests/test_game_controller.py`)
Tests game state machine and timer:
```python
def test_game_controller_state_flow() -> None:
    """Verify state transitions: WAITING → RUNNING → PAUSED → RUNNING → FINISHED."""
    ended = {"count": 0}
    ticks: list[float] = []

    async def on_end() -> None:
        ended["count"] += 1

    async def on_tick(remaining: float) -> None:
        ticks.append(remaining)

    config = MarketConfig(game_duration_seconds=5, ...)
    gc = GameController(config=config, on_game_end=on_end, on_timer_tick=on_tick)

    async def _run() -> None:
        await gc.start_game()
        assert gc.state == GameState.RUNNING
        await gc.pause_game()
        assert gc.state == GameState.PAUSED
        await gc.resume_game()
        assert gc.state == GameState.RUNNING
        await gc.stop_game()
        assert gc.state == GameState.FINISHED

    asyncio.run(_run())
    assert ended["count"] == 1
```

**Coverage**: State transitions, timer callbacks, pause/resume logic, game end triggers.

#### EventLogger (`tests/test_event_logger.py`)
Tests audit log functionality:
```python
def test_event_logger_basic_and_export(tmp_path: Path) -> None:
    """Log entries and export to CSV."""
    logger = EventLogger()
    logger.log_order({"order_id": 1})
    logger.log_trade({"trade_id": 1})
    logger.log_cancel({"order_id": 1})
    logger.log_event("NEWS", "hello")

    all_entries = logger.get_all()
    assert len(all_entries) == 4

    trade_entries = logger.get_trades()
    assert len(trade_entries) == 1

    out = tmp_path / "events.csv"
    logger.export_csv(out)
    assert out.exists()
```

**Coverage**: Order/trade/cancel/event logging, filtering by type, CSV export.

### 2. Protocol & Communication

#### Protocol (`tests/test_protocol.py`)
Tests message serialization:
```python
def test_build_and_parse_roundtrip() -> None:
    """Build and parse message without data loss."""
    raw = build_message(
        MessageType.SUBMIT_ORDER,
        payload={"symbol": "STOCK_A", "side": "BUY", "quantity": 5},
        request_id="req-1",
    )
    msg_type, payload, ts, req_id = parse_message(raw)
    assert msg_type == MessageType.SUBMIT_ORDER
    assert payload["symbol"] == "STOCK_A"
    assert req_id == "req-1"
    assert isinstance(ts, float)

def test_initial_sync_message_type_exists() -> None:
    """Verify INITIAL_SYNC message type is defined."""
    raw = build_message(MessageType.INITIAL_SYNC, payload={"order_books": {}})
    msg_type, payload, _, _ = parse_message(raw)
    assert msg_type == MessageType.INITIAL_SYNC
```

**Coverage**: Message serialization/deserialization, request_id correlation, timestamp handling.

### 3. Integration Tests

#### Full Order Lifecycle (`tests/test_integration.py`)
Tests end-to-end order flow:
```python
def test_market_and_user_manager_integration_flow() -> None:
    """Complete flow: validate → submit → match → apply trade."""
    config = MarketConfig(instruments=[...], initial_capital=50_000)
    server = ExchangeServer(config)
    user_a = server.user_manager.register_user("Alice")
    user_b = server.user_manager.register_user("Bob")

    # Alice submits sell order
    ask = Order(..., user_id=user_a.user_id, side=OrderSide.SELL, price=101, quantity=5)
    ok, reason = server.user_manager.validate_order(user_a.user_id, ask)
    assert ok, reason
    server.markets["STOCK_A"].submit_order(ask)
    server.user_manager.add_open_order(user_a.user_id, ask)

    # Bob submits crossing buy order
    bid = Order(..., user_id=user_b.user_id, side=OrderSide.BUY, price=102, quantity=5)
    ok, reason = server.user_manager.validate_order(user_b.user_id, bid)
    assert ok, reason
    trades = server.markets["STOCK_A"].submit_order(bid)
    assert len(trades) == 1

    # Apply trade to both users
    server.user_manager.apply_trade(trades[0])
    assert user_b.positions["STOCK_A"].quantity == 5
    assert user_a.positions["STOCK_A"].quantity == -5
```

**Coverage**: Multi-component integration, order validation, matching, trade application, position updates.

#### Client-Server Communication (`tests/test_server_protocol_sync.py`)
Tests WebSocket message flow (file name suggests synchronization testing).

#### Terminal Connection (`tests/test_terminal_connect.py`)
Tests Excel terminal connection logic.

#### VBA Button Interaction (`tests/test_vba_button.py`)
Tests VBA button command file mechanism.

### 4. Message Flow (`test_message_flow.py`)
Standalone test for message routing and handling.

## Test Patterns & Conventions

### Helper Functions
Tests use private helper functions to create test objects:
```python
def _limit(order_id: int, user_id: int, side: OrderSide, price: int, qty: int) -> Order:
    """Create a limit order for testing."""
    return Order(
        order_id=order_id,
        user_id=user_id,
        symbol="STOCK_A",
        side=side,
        order_type=OrderType.LIMIT,
        price=price,
        quantity=qty,
    )

def _market(order_id: int, user_id: int, side: OrderSide, qty: int) -> Order:
    """Create a market order for testing."""
    return Order(
        order_id=order_id,
        user_id=user_id,
        symbol="STOCK_A",
        side=side,
        order_type=OrderType.MARKET,
        price=None,
        quantity=qty,
    )

def _cfg() -> MarketConfig:
    """Create a standard test configuration."""
    return MarketConfig(
        instruments=[InstrumentConfig(symbol="STOCK_A", fair_value=100)],
        initial_capital=10_000,
        order_size_limit=50,
        position_limit=100,
    )
```

### Descriptive Test Names
Test function names clearly describe what is being tested:
- `test_limit_cross_matches_resting_price()` - Specific behavior
- `test_market_order_partial_fill()` - Scenario being tested
- `test_fifo_at_same_price_level()` - Algorithm property
- `test_validate_limit_buy_with_cash_reservation()` - Feature under test

### Simple Assertions
Tests use straightforward assertions without complex matchers:
```python
assert len(trades) == 1
assert trades[0].price == 101
assert incoming_buy.status == OrderStatus.FILLED
assert user.reserved_cash == 2000
assert book.get_best_bid_price() == 101
```

### Async Test Pattern
Async tests use `asyncio.run()` wrapper:
```python
def test_game_controller_state_flow() -> None:
    async def _run() -> None:
        await gc.start_game()
        assert gc.state == GameState.RUNNING
        # ... more async operations

    asyncio.run(_run())
```

### Fixture Usage
Tests use pytest's `tmp_path` fixture for file operations:
```python
def test_event_logger_basic_and_export(tmp_path: Path) -> None:
    out = tmp_path / "events.csv"
    logger.export_csv(out)
    assert out.exists()
```

No custom fixtures defined; tests create objects directly in test functions.

## Test Execution

### Running Tests
```bash
# Run all tests
pytest

# Run specific test file
pytest tests/test_order_book.py

# Run specific test function
pytest tests/test_matching_engine.py::test_fifo_at_same_price_level

# Verbose output
pytest -v

# Show print statements
pytest -s
```

### No Configuration
No `pytest.ini`, `pyproject.toml`, or `setup.cfg` with pytest configuration.
Default pytest discovery and execution settings apply.

## Coverage Gaps

### Areas with Tests
- ✅ OrderBook operations (add, remove, best bid/ask, snapshot)
- ✅ MatchingEngine logic (limit/market orders, FIFO, partial fills)
- ✅ UserManager validation and PnL calculation
- ✅ GameController state machine
- ✅ Protocol message serialization
- ✅ EventLogger logging and export
- ✅ Integration: order lifecycle

### Areas without Visible Tests
- ❌ ExchangeServer WebSocket handling
- ❌ Market statistics tracking (high/low/volume)
- ❌ ClientConnector thread safety
- ❌ TradingAPI request-response correlation
- ❌ Excel UI components (UIManager, handlers)
- ❌ Admin panel functionality
- ❌ Bot runner execution
- ❌ Error handling and edge cases
- ❌ Configuration loading/validation
- ❌ Settlement PnL calculation details

### Missing Test Infrastructure
- ❌ Code coverage measurement
- ❌ Performance/load testing
- ❌ Continuous integration
- ❌ Test fixtures for common scenarios
- ❌ Mock objects for external dependencies
- ❌ Property-based testing (hypothesis)
- ❌ Mutation testing

## Test Quality Characteristics

### Strengths
1. **Clear test names** - Easy to understand what's being tested
2. **Focused tests** - Each test verifies one specific behavior
3. **Helper functions** - Reduce boilerplate in test setup
4. **Core logic coverage** - Critical components (order book, matching) are tested
5. **Integration tests** - Verify components work together

### Weaknesses
1. **No coverage metrics** - Unknown percentage of code tested
2. **Limited edge case testing** - Focus on happy paths
3. **No error scenario tests** - Missing validation failure tests
4. **No performance tests** - No benchmarks for order book operations
5. **Manual test execution** - No CI/CD automation
6. **Minimal async testing** - Only GameController has async tests
7. **No mocking** - Tests use real objects, not mocks/stubs

## Testing Best Practices Observed

### 1. Arrange-Act-Assert Pattern
Tests follow clear structure:
```python
def test_example() -> None:
    # Arrange: Set up test data
    book = OrderBook("STOCK_A")
    order = _limit(1, 10, OrderSide.BUY, 100, 5)

    # Act: Execute the operation
    book.add_order(order)

    # Assert: Verify the result
    assert len(book) == 1
    assert book.get_best_bid_price() == 100
```

### 2. Test Data Builders
Helper functions act as test data builders:
```python
def _limit(...) -> Order:  # Builder for limit orders
def _market(...) -> Order:  # Builder for market orders
def _cfg() -> MarketConfig:  # Builder for test config
```

### 3. Descriptive Assertions
Assertions include context when using `assert ok, reason` pattern:
```python
ok, reason = server.user_manager.validate_order(user_id, order)
assert ok, reason  # Reason provides context on failure
```

### 4. Type Hints in Tests
Test functions include return type hints (`-> None`):
```python
def test_best_bid_ask_and_snapshot() -> None:
def test_apply_trade_updates_cash_and_position() -> None:
```

## Recommendations for Improvement

### High Priority
1. **Add coverage measurement** - Install pytest-cov, set minimum coverage threshold
2. **Test error paths** - Add tests for validation failures, invalid inputs
3. **CI/CD integration** - Automate test execution on commits
4. **Mock external dependencies** - Use unittest.mock for WebSocket, Excel COM

### Medium Priority
5. **Expand async tests** - Test ExchangeServer WebSocket handlers
6. **Add performance tests** - Benchmark order book operations under load
7. **Test concurrency** - Verify thread safety in ClientConnector
8. **Property-based tests** - Use hypothesis for order book invariants

### Low Priority
9. **Test fixtures** - Create reusable fixtures for common scenarios
10. **Mutation testing** - Verify test suite quality with mutmut
11. **Integration test suite** - Separate fast unit tests from slow integration tests
12. **Documentation tests** - Use doctest for code examples in docstrings

## Running the Test Suite

### Prerequisites
```bash
pip install -r requirements.txt  # Includes pytest >= 7.0
```

### Execution
```bash
# From project root
pytest

# Expected output: All tests should pass
# No warnings or errors expected
```

### Test Count
Approximately **11 test files** with **20-30 test functions** total (exact count varies as tests are added).

---

**Last Updated**: 2026-03-16 (based on codebase analysis)
