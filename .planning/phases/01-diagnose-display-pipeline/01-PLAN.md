# Plan 1: Instrument Display Pipeline with Diagnostic Logging

**Wave:** 2
**Depends on:** 02-PLAN
**Requirement:** DISP-05

## Objective

Add structured DEBUG-level logging at all 5 pipeline boundaries to enable evidence collection during diagnostic testing.

## Success Criteria

- [ ] WebSocket receive logging added to `connector._receive_loop()` with message type and payload size
- [ ] Queue operation logging added with queue depth tracking for `incoming_queue`
- [ ] Message handler logging added to `handlers.handle_message()` with invocation and state updates
- [ ] Cache update logging added to `terminal._poll_incoming()` after handler execution
- [ ] COM write logging added to `ui_manager` methods with cell ranges and values
- [ ] Logging configured to write to `mmg_debug.log` with timestamps
- [ ] All logs use structured format: `[COMPONENT] Event: details`

## Prompt

Instrument the display pipeline with diagnostic logging to enable root cause analysis.

**Context:**
The display pipeline has 5 key boundaries where data flows:
1. WebSocket receive in `client/connector.py:_receive_loop()`
2. Queue operations on `incoming_queue` (put/get)
3. Message handling in `excel_ui/handlers.py:handle_message()`
4. Cache updates in `excel_ui/terminal.py:_poll_incoming()`
5. COM writes in `excel_ui/ui_manager.py` methods

**Tasks:**

1. **Configure logging infrastructure:**
   - Read `client/connector.py`, `excel_ui/terminal.py`, `excel_ui/handlers.py`, `excel_ui/ui_manager.py`
   - Add logging configuration to write DEBUG level to `mmg_debug.log` with timestamps
   - Keep console output at INFO level for user feedback
   - Use structured format: `[COMPONENT] Event: details`

2. **Instrument WebSocket boundary:**
   - In `client/connector.py:_receive_loop()`, add DEBUG log when message received:
     - Log message type (from JSON)
     - Log payload size
     - Example: `[CONNECTOR] Received message: type=order_book_update, size=1234 bytes`

3. **Instrument queue operations:**
   - In `client/connector.py` where `incoming_queue.put()` is called, log queue depth after put
   - In `excel_ui/terminal.py:_poll_incoming()` where `incoming_queue.get()` is called, log queue depth before get
   - Example: `[CONNECTOR] Queue put: depth=5 after put`
   - Example: `[TERMINAL] Queue get: depth=4 before get`

4. **Instrument message handlers:**
   - In `excel_ui/handlers.py:handle_message()`, add DEBUG log at handler invocation:
     - Log handler name
     - Log key state changes (e.g., order book symbol, game state value)
     - Example: `[HANDLERS] Handling order_book_update: symbol=AAPL, bids=10, asks=8`

5. **Instrument cache updates:**
   - In `excel_ui/terminal.py:_poll_incoming()`, after handler execution, log cache state changes:
     - Log which cached attribute was updated
     - Log new value (truncate if large)
     - Example: `[TERMINAL] Cache updated: game_state=TRADING, remaining_seconds=120.5`

6. **Instrument COM writes:**
   - In `excel_ui/ui_manager.py` methods (`update_order_book`, `update_game_state`, etc.), add DEBUG log before COM write:
     - Log method name
     - Log cell range being written
     - Log value being written (truncate if large)
     - Example: `[UI_MANAGER] COM write: update_order_book(AAPL), range=B10:C20, bids=10, asks=8`

**Verification:**
- Run `python -m pytest tests/ -v --tb=short` to ensure no syntax errors
- Manually inspect each instrumented file to verify logging statements are present
- Check that `mmg_debug.log` configuration is added (file handler with DEBUG level)

**Files to modify:**
- `client/connector.py`
- `excel_ui/terminal.py`
- `excel_ui/handlers.py`
- `excel_ui/ui_manager.py`

## Validation

This plan satisfies DISP-05 validation criteria:
- **Boundary instrumentation:** All 5 pipeline boundaries have structured logging
- **Evidence collection:** Logs written to `mmg_debug.log` with timestamps for post-mortem analysis
- **Structured format:** Consistent `[COMPONENT] Event: details` format enables parsing

Verification steps:
1. Grep for `logger.debug` in each of the 4 files to confirm logging statements exist
2. Check that logging configuration includes file handler for `mmg_debug.log`
3. Verify no syntax errors with pytest run

## Notes

- Do NOT add breakpoints or interactive debugging—preserve real-time threading behavior
- Keep log messages concise to avoid overwhelming output during high-frequency updates
- Queue depth logging helps identify backpressure or starvation issues
- COM write logging must happen BEFORE the actual xlwings call to capture intent even if write fails
