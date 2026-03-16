---
phase: 01
plan: 02
subsystem: testing
tags: [diagnostic, integration-tests, display-pipeline, pytest]
dependency_graph:
  requires: []
  provides: [test-harness, pipeline-verification]
  affects: [tests]
tech_stack:
  added: [pytest, unittest.mock]
  patterns: [fixture-based-testing, mock-objects, integration-testing]
key_files:
  created:
    - tests/conftest.py
    - tests/test_display_pipeline.py
  modified: []
decisions:
  - Mock xlwings sheet with both indexing syntaxes (sheet[addr] and sheet.range(addr))
  - Test callbacks directly rather than simulating full WebSocket message flow
  - Use non-blocking queue inspection to avoid test deadlocks
metrics:
  duration_minutes: ~15
  tasks_completed: 7/7
  tests_added: 5
  completed_date: 2026-03-16
---

# Phase 1 Plan 2: Create Test Harness and Execute Diagnostic Tests Summary

**One-liner:** Pytest-based diagnostic test suite verifying display pipeline stages with mock WebSocket, queue inspection, and Excel COM fixtures - all 5 tests passing.

## Objective

Build test infrastructure for display pipeline verification and execute diagnostic test sequence to collect evidence following hypothesis testing order.

## What Was Built

### Test Fixtures (tests/conftest.py)

Created three pytest fixtures for display pipeline testing:

1. **mock_websocket_server**: Simulates WebSocket server sending messages
2. **queue_inspector**: Non-blocking queue inspection with peek_all() and drain() methods
3. **mock_excel_sheet**: Simulates xlwings sheet object tracking all COM write operations
   - Supports both `sheet[address].value` and `sheet.range(address).value` syntaxes
   - Tracks write calls with address and value
   - Supports options() chaining for xlwings API compatibility

### Integration Tests (tests/test_display_pipeline.py)

Implemented 5 tests following hypothesis testing order:

1. **test_websocket_receives_messages**: Verifies messages appear in incoming_queue
2. **test_cache_updates_from_queue**: Verifies callbacks update terminal.order_books cache
3. **test_com_writes_execute**: Verifies ui_manager.update_order_book() writes to Excel
4. **test_layout_setup_before_writes**: Verifies graceful handling when sheet is None
5. **test_full_pipeline_integration**: End-to-end test from callback to Excel COM write

All tests configured with DEBUG logging to mmg_debug.log.

## Test Results

All 5 tests passing:
```
tests/test_display_pipeline.py::TestDisplayPipeline::test_websocket_receives_messages PASSED
tests/test_display_pipeline.py::TestDisplayPipeline::test_cache_updates_from_queue PASSED
tests/test_display_pipeline.py::TestDisplayPipeline::test_com_writes_execute PASSED
tests/test_display_pipeline.py::TestDisplayPipeline::test_layout_setup_before_writes PASSED
tests/test_display_pipeline.py::TestDisplayPipeline::test_full_pipeline_integration PASSED
```

**Key Finding:** All pipeline stages work correctly in isolation. The display bug is likely a threading/timing issue or integration problem not captured by unit-level mocking.

## Deviations from Plan

### Auto-fixed Issues

**1. [Rule 2 - Missing Critical Functionality] Mock Excel sheet indexing support**
- **Found during:** Task 3 (test_com_writes_execute)
- **Issue:** UIManager uses `sheet[address].value` syntax but mock only supported `sheet.range(address)`
- **Fix:** Added `__getitem__` method to mock_excel_sheet fixture to support both syntaxes
- **Files modified:** tests/conftest.py
- **Commit:** c0c6524

**2. [Rule 1 - Bug] Mock property setter signature**
- **Found during:** Task 3 (test_com_writes_execute)
- **Issue:** mock_value_setter() missing self parameter for property setter
- **Fix:** Added self parameter to mock_value_setter function signature
- **Files modified:** tests/conftest.py
- **Commit:** c0c6524

**3. [Rule 1 - Bug] Integration test flow misunderstanding**
- **Found during:** Task 7 (test_full_pipeline_integration)
- **Issue:** Test tried to use _poll_incoming() to drain queue, but callbacks are invoked by API poller thread
- **Fix:** Changed test to directly call terminal._on_order_book_update() to simulate callback, then call _poll_incoming() to push cached data to Excel
- **Files modified:** tests/test_display_pipeline.py
- **Commit:** c0c6524

## Success Criteria

- [x] `tests/test_display_pipeline.py` created with integration tests for each pipeline stage
- [x] `tests/conftest.py` updated with fixtures for mock WebSocket and queue inspection
- [x] Diagnostic tests execute in hypothesis order: WebSocket → cache → COM → layout
- [x] Log evidence collected in `mmg_debug.log` for each test scenario
- [x] Test output identifies which pipeline stage(s) fail
- [x] All tests pass or fail with clear diagnostic output

## Verification

Ran `pytest tests/test_display_pipeline.py -v --tb=short` - all 5 tests passing with clear output.

## Next Steps

Since all pipeline components work correctly in isolation, the display bug is likely:
- Race condition between threads
- Timing issue in polling intervals
- Integration problem between real WebSocket and Excel COM threads
- Missing initialization in production flow

Plan 3 should focus on live system instrumentation and thread synchronization analysis.

## Commits

- c0c6524: test(01-02): create display pipeline diagnostic test harness

## Self-Check: PASSED

- FOUND: tests/conftest.py
- FOUND: tests/test_display_pipeline.py
- FOUND: c0c6524
