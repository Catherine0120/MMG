# Technical Concerns & Issues

**Last Updated**: 2026-03-16
**Status**: 48 tests passing, 1 critical bug active

---

## 🔴 Critical Issues

### 1. User Terminal Display Not Syncing After Game Start
**Severity**: HIGH | **Status**: ACTIVE | **Ref**: MEMORY_BANK.md §10.2

**Description**: After the game starts, the Excel terminal's live display stops updating. Order book, game state, my orders, my trades, and global trades all remain stale.

**Impact**: Users cannot see real-time market data during active trading, making the system unusable for its primary purpose.

**Affected Files**:
- `excel_ui/terminal.py` - Polling loop and callback handlers
- `client/connector.py` - WebSocket message reception
- `client/api.py` - Message routing to callbacks

**Root Cause**: Likely a threading/callback registration issue where messages are received but not propagated to the UI update mechanism.

**Priority**: Must fix before production use.

---

## 🟠 Security Concerns

### 2. No Authentication or Authorization
**Severity**: HIGH | **Type**: Security

**Description**: The system operates on a full-trust model with no authentication. Admin privileges are determined solely by matching a username string.

**Issues**:
- Any user can claim to be admin by using `admin_username` from config
- No password, token, or cryptographic verification
- No session management or user verification

**Affected Files**:
- `exchange/server.py` - Admin command handling (lines 200-250)
- `common/config.py` - Admin username constant

**Recommendation**: Implement at least basic authentication (shared secret, API key) before multi-machine deployment.

---

### 3. Arbitrary Code Execution via Bot Scripts
**Severity**: HIGH | **Type**: Security

**Description**: Bot runner executes arbitrary Python scripts with no sandboxing, validation, or resource limits.

**Issues**:
- `BotRunner` in `client/bot_runner.py` uses `subprocess.Popen` to run user-provided scripts
- No code inspection, whitelisting, or safety checks
- Bots run with full system privileges of the user
- No CPU/memory/network limits

**Affected Files**:
- `client/bot_runner.py` - Bot execution logic
- `excel_ui/terminal.py` - Bot start handler (line 580)

**Recommendation**: Document security model clearly. For untrusted environments, implement sandboxing (containers, restricted Python environments).

---

### 4. Unencrypted WebSocket Communication
**Severity**: MEDIUM | **Type**: Security

**Description**: All communication uses `ws://` instead of `wss://`, transmitting data in plaintext.

**Issues**:
- No TLS/SSL encryption
- Vulnerable to eavesdropping and MITM attacks
- Trade data, positions, and PnL exposed on network

**Affected Files**:
- `exchange/server.py` - WebSocket server setup (line 79)
- `client/connector.py` - Client connection (line 120)

**Recommendation**: Add TLS support for production deployment, especially if moving beyond localhost.

---

### 5. No Rate Limiting or DoS Protection
**Severity**: MEDIUM | **Type**: Security

**Description**: Server has no rate limiting, message throttling, or flood protection.

**Issues**:
- Malicious client can flood server with orders/cancels
- No per-user message rate limits
- No connection limits per IP
- Could cause server performance degradation or crash

**Affected Files**:
- `exchange/server.py` - Message handling loop (lines 100-150)

**Recommendation**: Implement per-user rate limits and connection throttling.

---

## 🟡 Reliability & Robustness

### 6. No Automatic Reconnection Logic
**Severity**: MEDIUM | **Type**: Reliability

**Description**: Client connector does not automatically reconnect on WebSocket disconnection.

**Issues**:
- Network hiccup causes permanent disconnect
- User must manually restart terminal
- No exponential backoff or retry logic
- Lost connection during active game is unrecoverable

**Affected Files**:
- `client/connector.py` - Connection management (lines 54-85)

**Recommendation**: Implement auto-reconnect with exponential backoff and state resync.

---

### 7. No State Persistence or Recovery
**Severity**: MEDIUM | **Type**: Reliability

**Description**: All game state is in-memory only. Server restart loses all data.

**Issues**:
- No database or file-based persistence
- Can't recover from server crash mid-game
- No audit trail or game history
- Settlement results lost if server crashes during settlement

**Affected Files**:
- `exchange/server.py` - All state management
- `exchange/event_logger.py` - Event logging (in-memory only)

**Recommendation**: Add optional persistence layer (SQLite, JSON files) for game state and event log.

---

### 8. Hard-Coded Timeouts May Be Insufficient
**Severity**: LOW | **Type**: Reliability

**Description**: Request timeouts are hard-coded (5s for most operations, 8s for connect) and may be too short under load.

**Issues**:
- `TradingAPI._send_and_wait()` uses 5s timeout (line 296)
- `TradingAPI.connect()` uses 8s timeout (line 69)
- No adaptive timeout based on network conditions
- Timeout failures provide poor error messages

**Affected Files**:
- `client/api.py` - Timeout constants (lines 69, 296)

**Recommendation**: Make timeouts configurable and provide better timeout error messages.

---

### 9. Excel COM Threading Fragility
**Severity**: MEDIUM | **Type**: Reliability

**Description**: Excel COM operations require specific threading model (`pythoncom.CoInitialize()`), which is fragile and error-prone.

**Issues**:
- COM calls must happen on COM-initialized thread
- Mixing asyncio, daemon threads, and COM threads is complex
- Excel crashes can leave zombie processes
- Screen updating toggle can cause Excel to freeze if not restored

**Affected Files**:
- `excel_ui/terminal.py` - COM thread management (lines 300-350)
- `excel_ui/ui_manager.py` - Excel COM calls throughout

**Recommendation**: Add robust error handling and cleanup for COM operations. Consider alternative UI (web-based) for cross-platform support.

---

## 🟡 Performance Issues

### 10. Polling-Based UI Updates (200ms)
**Severity**: MEDIUM | **Type**: Performance

**Description**: Excel terminal polls for updates every 200ms instead of using event-driven updates.

**Issues**:
- Wastes CPU cycles when no updates available
- 200ms latency for UI updates
- Scales poorly with multiple terminals
- `UI_POLL_INTERVAL_MS = 200` in `common/config.py`

**Affected Files**:
- `excel_ui/terminal.py` - Polling loop (lines 300-400)
- `common/config.py` - Poll interval constant (line 17)

**Recommendation**: Consider event-driven updates or adaptive polling (faster when active, slower when idle).

---

### 11. No Message Batching
**Severity**: LOW | **Type**: Performance

**Description**: Each order book update, trade, or portfolio change triggers a separate Excel write operation.

**Issues**:
- Frequent COM calls to Excel are expensive
- Screen flicker even with `screen_updating = False`
- Could batch multiple updates into single Excel write

**Affected Files**:
- `excel_ui/ui_manager.py` - Individual update methods (lines 400-800)

**Recommendation**: Implement update batching to reduce COM call frequency.

---

### 12. Synchronous Blocking API Calls
**Severity**: LOW | **Type**: Performance

**Description**: `TradingAPI` uses blocking waits with threading.Event for request-response correlation.

**Issues**:
- Blocks calling thread until response arrives
- Can't pipeline multiple requests
- Timeout failures waste time waiting

**Affected Files**:
- `client/api.py` - `_send_and_wait()` method (lines 276-300)

**Recommendation**: Consider async API or request pipelining for bot performance.

---

## 🟡 Data Integrity & Correctness

### 13. Mixed Integer/Float Arithmetic in PnL
**Severity**: MEDIUM | **Type**: Data Integrity

**Description**: Prices are integers, but PnL calculations use floats, creating potential precision issues.

**Issues**:
- `UserState.to_portfolio_dict()` calculates unrealized PnL as float (line 79)
- `_update_position()` uses `int(round(...))` for realized PnL (line 409)
- Rounding errors could accumulate over many trades
- Inconsistent representation (int vs float)

**Affected Files**:
- `exchange/user_manager.py` - PnL calculations (lines 62-90, 380-426)

**Recommendation**: Use consistent decimal arithmetic (e.g., Python's `decimal.Decimal`) or document precision limits.

---

### 14. Race Conditions with Multiple Connections Per User
**Severity**: MEDIUM | **Type**: Data Integrity

**Description**: System allows multiple WebSocket connections per user (for bot support), but state updates may not be atomic.

**Issues**:
- `connections: dict[int, list[WS]]` allows multiple connections (server.py line 55)
- Portfolio updates broadcast to all connections
- No locking around user state modifications
- Bot and Excel terminal could see inconsistent state

**Affected Files**:
- `exchange/server.py` - Connection management (lines 55-56, 500-550)
- `exchange/user_manager.py` - State modifications (no locking)

**Recommendation**: Document concurrency model. Consider adding locks for user state modifications if needed.

---

### 15. No Idempotency for Messages
**Severity**: LOW | **Type**: Data Integrity

**Description**: Duplicate messages (e.g., due to network retry) could cause double-execution.

**Issues**:
- No message deduplication
- No sequence numbers or nonces
- Order submission could be processed twice
- Cancel requests could fail if order already cancelled

**Affected Files**:
- `exchange/server.py` - Message handlers (lines 200-400)
- `common/protocol.py` - Protocol definition (no sequence numbers)

**Recommendation**: Add message sequence numbers or request IDs for deduplication.

---

## 🟡 Code Quality & Maintainability

### 16. Large, Complex Files
**Severity**: LOW | **Type**: Code Quality

**Description**: Several files exceed 700+ lines with mixed concerns.

**Issues**:
- `excel_ui/ui_manager.py`: 947 lines (layout + VBA generation + cell I/O)
- `excel_ui/terminal.py`: 715 lines (lifecycle + polling + handlers + bot management)
- `exchange/server.py`: 865 lines (WebSocket + routing + game logic + broadcasting)

**Recommendation**: Refactor into smaller, focused modules. Separate concerns (e.g., VBA generation, layout, cell I/O).

---

### 17. Global State in Handlers
**Severity**: LOW | **Type**: Code Quality

**Description**: `excel_ui/handlers.py` uses a global `_terminal` variable for handler access.

**Issues**:
- Global mutable state is error-prone
- Not thread-safe (though handlers run on main thread)
- Difficult to test in isolation
- Prevents multiple terminal instances in same process

**Affected Files**:
- `excel_ui/handlers.py` - Global `_terminal` variable (lines 23-29)

**Recommendation**: Use dependency injection or context manager pattern instead of global state.

---

### 18. VBA Command Queue File-Based IPC
**Severity**: MEDIUM | **Type**: Code Quality

**Description**: Button clicks write JSON files to `__mmg_cmds/` directory, which Python polls and deletes.

**Issues**:
- File I/O is slow and fragile
- Race conditions if multiple buttons clicked rapidly
- Orphaned files if Python crashes
- Directory clutter
- Not cross-platform (path handling)

**Affected Files**:
- `excel_ui/ui_manager.py` - VBA code generation (lines 700-850)
- `excel_ui/terminal.py` - Command queue polling (lines 600-650)

**Recommendation**: This is a workaround for xlwings limitations. Document clearly. Consider alternative IPC (named pipes, COM events).

---

### 19. Inconsistent Error Handling
**Severity**: LOW | **Type**: Code Quality

**Description**: Some functions raise exceptions, others return None, and error messages lack context.

**Issues**:
- `OrderBook.remove_order()` returns None on failure (line 71)
- `UserManager.validate_order()` raises ValueError (line 150)
- Error messages like "Invalid order" don't specify what's invalid
- No error codes or structured error responses

**Affected Files**:
- Throughout codebase

**Recommendation**: Standardize error handling. Use custom exception types. Provide detailed error messages.

---

### 20. Magic Numbers and Hard-Coded Constants
**Severity**: LOW | **Type**: Code Quality

**Description**: Many constants are hard-coded in files rather than centralized in config.

**Issues**:
- Excel cell addresses hard-coded in `ui_manager.py` (lines 56-80)
- Color RGB tuples defined in `ui_manager.py` (lines 29-36)
- VBA macro names scattered across file (lines 38-44)
- Timeout values in `api.py` (lines 69, 296)

**Affected Files**:
- `excel_ui/ui_manager.py` - Cell addresses, colors, VBA names
- `client/api.py` - Timeout constants

**Recommendation**: Centralize all configuration in `common/config.py` or separate config file.

---

## 🟢 Missing Features & Incomplete Implementations

### 21. No Order Modification Support
**Severity**: LOW | **Type**: Missing Feature

**Description**: Users can only cancel and resubmit orders, not modify price/quantity in place.

**Impact**: Poor UX for adjusting orders. Loses queue priority on modification.

**Recommendation**: Add order modification message type and handler.

---

### 22. Limited Order Types
**Severity**: LOW | **Type**: Missing Feature

**Description**: Only LIMIT and MARKET orders supported. No IOC, FOK, stop-loss, or iceberg orders.

**Affected Files**:
- `common/enums.py` - OrderType enum (only LIMIT, MARKET, CANCEL)
- `exchange/matching_engine.py` - Only handles LIMIT and MARKET

**Recommendation**: Document as design decision. Add advanced order types if needed for educational scenarios.

---

### 23. No Historical Data or Replay
**Severity**: LOW | **Type**: Missing Feature

**Description**: No way to review past games, replay trades, or analyze historical performance.

**Issues**:
- Event logger stores events in memory only
- No export functionality
- Can't review game after settlement
- No learning/analysis tools for students

**Affected Files**:
- `exchange/event_logger.py` - In-memory only storage

**Recommendation**: Add CSV/JSON export for game events and settlement results.

---

### 24. No Real-Time Performance Metrics
**Severity**: LOW | **Type**: Missing Feature

**Description**: No latency tracking, throughput metrics, or health monitoring.

**Issues**:
- Can't measure order-to-trade latency
- No visibility into server performance
- No alerts for degraded performance
- Difficult to diagnose performance issues

**Recommendation**: Add optional metrics collection (Prometheus, statsd) for production monitoring.

---

### 25. Anonymous Orderbook Not Fully Tested
**Severity**: LOW | **Type**: Incomplete

**Description**: `anonymous_orderbook` config option exists but may have edge cases.

**Issues**:
- Feature implemented in `order_book.py` (line 180)
- Not extensively tested in integration tests
- Unclear if all message types respect anonymity

**Affected Files**:
- `exchange/order_book.py` - `to_dict()` method (line 180)
- `common/models.py` - MarketConfig (anonymous_orderbook field)

**Recommendation**: Add comprehensive tests for anonymous mode.

---

## 🟢 Platform & Deployment Concerns

### 26. Windows-Only Platform Lock-In
**Severity**: MEDIUM | **Type**: Platform

**Description**: System requires Windows + Excel + xlwings + pywin32, preventing cross-platform use.

**Issues**:
- Can't run on macOS or Linux
- Requires Microsoft Excel license
- xlwings has platform-specific behavior
- COM automation is Windows-only

**Affected Files**:
- `excel_ui/` - Entire module depends on xlwings/COM
- `requirements.txt` - xlwings, pywin32 dependencies

**Recommendation**: Document platform requirements clearly. Consider web-based UI for cross-platform support.

---

### 27. Excel Version Compatibility Unknown
**Severity**: LOW | **Type**: Platform

**Description**: Unclear which Excel versions are supported and tested.

**Issues**:
- VBA compatibility varies across Excel versions
- xlwings behavior differs between Excel 2016/2019/365
- Macro security settings vary
- No documented minimum Excel version

**Recommendation**: Test and document supported Excel versions.

---

### 28. Macro Security Requirement
**Severity**: LOW | **Type**: Platform

**Description**: Users must enable macros to use the terminal, which may be blocked by IT policies.

**Issues**:
- `.xlsm` format requires macro-enabled Excel
- Corporate environments often block macros
- Security warning on every workbook open
- Users may not know how to enable macros

**Affected Files**:
- `excel_ui/terminal.py` - Saves as .xlsm (line 200)
- `excel_ui/ui_manager.py` - VBA code injection (lines 700-850)

**Recommendation**: Provide clear documentation on enabling macros. Consider macro-free alternative.

---

## 📊 Testing Gaps

### 29. No Automated Excel UI Tests
**Severity**: MEDIUM | **Type**: Testing

**Description**: Excel UI components are not covered by automated tests.

**Issues**:
- `excel_ui/` modules have no test coverage
- Manual testing only
- Regression risk on UI changes
- Difficult to test COM interactions

**Affected Files**:
- `tests/` - No tests for excel_ui module

**Recommendation**: Add integration tests using xlwings test fixtures or mock COM objects.

---

### 30. Limited Error Path Testing
**Severity**: LOW | **Type**: Testing

**Description**: Tests focus on happy paths; error conditions are under-tested.

**Issues**:
- Few tests for invalid inputs
- Network failure scenarios not tested
- Timeout handling not tested
- Edge cases (e.g., zero quantity, negative price) may be missed

**Recommendation**: Add negative test cases and error injection tests.

---

## 📝 Documentation & Observability

### 31. Generic Error Messages
**Severity**: LOW | **Type**: Observability

**Description**: Error messages lack context and actionable information.

**Issues**:
- "Invalid order" doesn't specify what's invalid
- "Connection failed" doesn't explain why
- No error codes for programmatic handling
- Stack traces not always logged

**Recommendation**: Improve error messages with specific details and suggested fixes.

---

### 32. Debug Code in Production
**Severity**: LOW | **Type**: Code Quality

**Description**: `test_message_flow.py` exists in root directory with debug logging enabled.

**Issues**:
- Test script in production codebase
- `logging.DEBUG` level hard-coded (line 9)
- Could be accidentally run

**Affected Files**:
- `test_message_flow.py` - Debug test script

**Recommendation**: Move to `tests/` directory or remove from production.

---

## Summary Statistics

- **Critical Issues**: 1 (active bug)
- **High Severity**: 4 (security concerns)
- **Medium Severity**: 10 (reliability, performance, data integrity)
- **Low Severity**: 17 (code quality, missing features, testing)

**Total Concerns**: 32

**Immediate Action Required**:
1. Fix user terminal display sync bug (#1)
2. Document security model and limitations (#2, #3, #4)
3. Add reconnection logic (#6)
4. Improve error handling and messages (#19, #31)

**Recommended for Phase 2**:
- State persistence (#7)
- Authentication system (#2)
- Web-based UI for cross-platform support (#26)
- Comprehensive error path testing (#30)
