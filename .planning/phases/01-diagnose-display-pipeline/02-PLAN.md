# Plan 2: Create Test Harness and Execute Diagnostic Tests

**Wave:** 1
**Depends on:** None
**Requirement:** DISP-05

## Objective

Build test infrastructure for display pipeline verification and execute diagnostic test sequence to collect evidence following hypothesis testing order.

## Success Criteria

- [ ] `tests/test_display_pipeline.py` created with integration tests for each pipeline stage
- [ ] `tests/conftest.py` updated with fixtures for mock WebSocket and queue inspection
- [ ] Diagnostic tests execute in hypothesis order: WebSocket → cache → COM → layout
- [ ] Log evidence collected in `mmg_debug.log` for each test scenario
- [ ] Test output identifies which pipeline stage(s) fail
- [ ] All tests pass or fail with clear diagnostic output

## Prompt

Create test infrastructure and execute diagnostic tests to identify the display pipeline failure point.

**Context:**
Phase 1 uses sequential hypothesis testing to isolate the failure:
1. WebSocket callbacks not firing
2. Python caches empty
3. COM write failures
4. Layout not initialized

Each hypothesis depends on the previous one passing. Tests must verify each stage independently.

**Tasks:**

1. **Create test fixtures:**
   - Read `tests/conftest.py` (if exists) or create it
   - Add fixture `mock_websocket_server` that simulates server sending order book updates
   - Add fixture `queue_inspector` that can check queue depth and contents without blocking
   - Add fixture `mock_excel_sheet` that simulates xlwings sheet object for COM write testing
   - Example fixtures:
     ```python
     @pytest.fixture
     def mock_websocket_server():
         """Simulates WebSocket server sending messages."""
         # Return mock that can send test messages

     @pytest.fixture
     def queue_inspector():
         """Inspects queue state without blocking."""
         # Return helper that can check queue.qsize() and peek
     ```

2. **Create display pipeline integration tests:**
   - Create `tests/test_display_pipeline.py`
   - Import necessary modules: `client.connector`, `excel_ui.terminal`, `excel_ui.handlers`, `excel_ui.ui_manager`
   - Create test class `TestDisplayPipeline`

3. **Test Hypothesis 1: WebSocket callbacks firing**
   - Test: `test_websocket_receives_messages`
   - Setup: Create connector with mock WebSocket server
   - Action: Send test order book update message
   - Assert: Message appears in `incoming_queue` within 200ms
   - Check logs: Verify `[CONNECTOR] Received message` appears in `mmg_debug.log`

4. **Test Hypothesis 2: Python caches populate**
   - Test: `test_cache_updates_from_queue`
   - Setup: Create terminal with pre-populated `incoming_queue`
   - Action: Call `terminal._poll_incoming()` once
   - Assert: `terminal.order_books` contains expected data
   - Check logs: Verify `[TERMINAL] Cache updated` appears in `mmg_debug.log`

5. **Test Hypothesis 3: COM writes execute**
   - Test: `test_com_writes_execute`
   - Setup: Create ui_manager with mock Excel sheet
   - Action: Call `ui_manager.update_order_book()` with test data
   - Assert: Mock sheet received write calls with correct ranges and values
   - Check logs: Verify `[UI_MANAGER] COM write` appears in `mmg_debug.log`

6. **Test Hypothesis 4: Layout initialized**
   - Test: `test_layout_setup_before_writes`
   - Setup: Create ui_manager without calling `setup_layout()`
   - Action: Call `ui_manager.update_order_book()`
   - Assert: Method returns early or logs warning (no crash)
   - Check logs: Verify graceful handling when sheet is None

7. **Execute diagnostic test sequence:**
   - Run: `pytest tests/test_display_pipeline.py -v --tb=short`
   - Capture output showing which tests pass/fail
   - Collect `mmg_debug.log` contents after test run
   - Document which hypothesis test failed first (if any)

**Verification:**
- All tests are discoverable by pytest
- Tests execute in dependency order (hypothesis 1 → 2 → 3 → 4)
- Each test produces clear pass/fail output
- Log file `mmg_debug.log` contains evidence from each test
- No tests hang or timeout (use pytest timeout if needed)

**Files to create:**
- `tests/test_display_pipeline.py`
- `tests/conftest.py` (or update if exists)

**Commands to run:**
```bash
# Run diagnostic test suite
pytest tests/test_display_pipeline.py -v --tb=short

# Inspect log evidence
cat mmg_debug.log | grep -E "\[CONNECTOR\]|\[TERMINAL\]|\[HANDLERS\]|\[UI_MANAGER\]"
```

## Validation

This plan satisfies DISP-05 validation criteria:
- **Pipeline verification:** Tests verify each stage: WebSocket → queue → handlers → cache → COM
- **Hypothesis testing:** Sequential test execution follows dependency order from CONTEXT.md
- **Evidence collection:** Log output provides proof of where pipeline breaks

Verification steps:
1. Run `pytest tests/test_display_pipeline.py -v` and confirm all tests execute
2. Check `mmg_debug.log` exists and contains structured log entries
3. Verify test output clearly identifies which stage fails (if any)
4. Confirm no test hangs or times out

## Notes

- Tests should use mocking to avoid requiring actual Excel or WebSocket server
- Queue inspection must be non-blocking to avoid deadlocks in tests
- If all tests pass but display still fails, the issue is likely in threading/timing (race condition)
- Log evidence is critical—preserve `mmg_debug.log` for analysis in Plan 3
- Consider adding `pytest-timeout` if tests might hang on threading issues
