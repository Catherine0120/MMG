---
phase: 02
phase_name: Fix Display Synchronization
wave: 1
depends_on: [phase-01]
requirements: [DISP-01, DISP-02, DISP-03, DISP-04, DISP-06, DISP-07]
---

# Phase 2: Fix Display Synchronization

**Wave:** 1
**Depends on:** Phase 1 (diagnostic complete)
**Requirements:** DISP-01, DISP-02, DISP-03, DISP-04, DISP-06, DISP-07

## Objective

Fix COM threading initialization in terminal.py to restore live display updates for all panels (order book, game state, my orders, trades) by ensuring thread-local xlwings objects are created successfully and fatal errors propagate instead of being silently caught.

## Success Criteria

- [ ] Thread-local COM initialization succeeds in `_poll_loop()` without fallback to main-thread objects
- [ ] Exception handling in `_poll_incoming()` allows fatal COM errors to propagate
- [ ] Startup self-test verifies first COM write succeeds within 1 second
- [ ] Order book updates appear in Excel within 100ms (DISP-01)
- [ ] Game state panel updates correctly (DISP-02)
- [ ] My Orders panel shows active orders (DISP-03)
- [ ] Trades panel displays matched trades (DISP-04)
- [ ] Manual test document created with detailed verification steps
- [ ] Manual testing confirms all display panels work end-to-end

## Tasks

### Task 1: Fix COM Threading Initialization (DISP-06)

**File:** `excel_ui/terminal.py`
**Lines:** 241-264 (in `_poll_loop()` method)

**Current problem:**
- `pythoncom.CoInitialize()` exception is caught and ignored (line 244)
- Thread-local xlwings object creation exception is caught (line 262-264)
- Fallback to `self.ui_manager` (line 264) uses wrong-thread objects
- This causes RPC_E_WRONG_THREAD exceptions on all COM writes

**Changes required:**

1. **Make COM initialization mandatory** (lines 241-246):
   - Remove broad `except Exception` that swallows CoInitialize failures
   - Add specific exception handling for expected cases only
   - If CoInitialize fails unexpectedly, log CRITICAL error and raise
   - Example approach:
     ```python
     try:
         import pythoncom
         pythoncom.CoInitialize()
         logger.info("[POLL] COM initialized on polling thread")
     except ImportError:
         logger.critical("[POLL] pythoncom not available - cannot initialize COM")
         raise
     except Exception as exc:
         # CoInitialize can return S_FALSE if already initialized, which is OK
         # But other failures are fatal
         logger.critical(f"[POLL] COM initialization failed: {exc}")
         raise
     ```

2. **Make thread-local xlwings object creation mandatory** (lines 247-264):
   - Remove fallback to `self.ui_manager` at line 264
   - If thread-local object creation fails, log CRITICAL error and raise
   - Verify `self._workbook_path` is set before attempting reconnection
   - Example approach:
     ```python
     if not self._workbook_path:
         logger.critical("[POLL] No workbook path available - cannot create thread-local objects")
         raise RuntimeError("Workbook path not set before polling started")

     try:
         import xlwings as xw
         thread_wb = xw.Book(self._workbook_path)
         safe_user = self._safe_username()
         cmd_subdir = f"__mmg_cmds_{safe_user}"
         thread_ui_manager = UIManager(thread_wb, cmd_subdir=cmd_subdir)
         logger.info("[POLL] Thread-local xlwings objects created successfully")
     except Exception as exc:
         logger.critical(f"[POLL] Failed to create thread-local xlwings objects: {exc}")
         raise
     ```

3. **Update variable usage** (lines 265-278):
   - Ensure `thread_ui_manager` is used (not `ui_mgr` variable)
   - Verify all references in `_poll_incoming()` use the thread-local object

**Acceptance:**
- [ ] `pythoncom.CoInitialize()` failures raise exception instead of being caught
- [ ] Thread-local xlwings object creation failures raise exception instead of falling back
- [ ] No references to `self.ui_manager` remain in `_poll_loop()` or `_poll_incoming()`
- [ ] Logging confirms successful COM initialization and object creation

---

### Task 2: Improve Exception Handling in _poll_incoming (DISP-07)

**File:** `excel_ui/terminal.py`
**Lines:** 366-367 (in `_poll_incoming()` method)

**Current problem:**
- Broad `except Exception` catches all errors including fatal COM threading errors
- All exceptions are logged but polling continues
- This masks the root cause when COM writes fail

**Changes required:**

1. **Add specific exception handling before broad catch** (around line 366):
   - Catch `pywintypes.com_error` specifically for COM errors
   - Check for `RPC_E_WRONG_THREAD` error code (0x8001010E)
   - If fatal COM error detected, log CRITICAL and re-raise
   - Example approach:
     ```python
     except Exception as exc:
         # Check if this is a fatal COM threading error
         if hasattr(exc, 'hresult') and exc.hresult == -2147417842:  # RPC_E_WRONG_THREAD
             logger.critical(f"[POLL] Fatal COM threading error: {exc}")
             raise
         # Other exceptions are logged but don't stop polling
         logger.error(f"[POLL] Error updating UI: {exc}", exc_info=True)
     ```

2. **Add error counter for monitoring** (new instance variable):
   - Track consecutive COM write failures
   - If >10 consecutive failures, log WARNING about potential threading issue
   - Reset counter on successful write

**Acceptance:**
- [ ] Fatal COM threading errors propagate instead of being caught
- [ ] Transient errors are still caught and logged
- [ ] Error counter tracks consecutive failures
- [ ] Logging distinguishes between fatal and transient errors

---

### Task 3: Add Startup Self-Test (DISP-06, DISP-07)

**File:** `excel_ui/terminal.py`
**Lines:** Add new method after `_poll_loop()` definition

**Purpose:**
- Verify display pipeline works immediately after launch
- Fail fast if COM threading is broken
- Provide clear error message to user

**Changes required:**

1. **Add `_verify_display_pipeline()` method**:
   - Called once at start of `_poll_loop()` after COM initialization
   - Attempts a test COM write to Excel
   - Waits up to 1 second for write to succeed
   - Raises exception if write fails
   - Example approach:
     ```python
     def _verify_display_pipeline(self, ui_mgr):
         """Verify display pipeline works by testing a COM write."""
         logger.info("[POLL] Verifying display pipeline...")
         try:
             # Test write to a status cell
             test_value = f"Display pipeline verified at {time.time()}"
             ui_mgr.sheet.range("A1").value = test_value
             logger.info("[POLL] Display pipeline verification PASSED")
             return True
         except Exception as exc:
             logger.critical(f"[POLL] Display pipeline verification FAILED: {exc}")
             raise RuntimeError(f"Display pipeline broken: {exc}")
     ```

2. **Call verification in `_poll_loop()`** (after line 264):
   - After thread-local objects created successfully
   - Before entering main polling loop
   - If verification fails, exception propagates and thread stops

**Acceptance:**
- [ ] `_verify_display_pipeline()` method added
- [ ] Method called after COM initialization in `_poll_loop()`
- [ ] Test COM write succeeds within 1 second
- [ ] Failure raises exception with clear error message
- [ ] Logging confirms verification passed

---

### Task 4: Create Manual Test Document (DISP-01, DISP-02, DISP-03, DISP-04)

**File:** `.planning/phases/02-fix-display-synchronization/02-MANUAL-TEST.md`

**Purpose:**
- Provide detailed step-by-step verification for all display panels
- Enable reproducible testing by user
- Document expected results with example values
- Include basic troubleshooting guidance
- **This document will be used by the user (Catherine) in Task 5 to verify step-by-step that the debugging was successful**

**Content structure:**

1. **Prerequisites section**:
   - Environment setup (Python, Excel, exchange server)
   - Test data preparation
   - Log file locations

2. **Test Case 1: Order Book Display (DISP-01)**:
   - Setup: Launch terminal, connect to server
   - Steps: Submit order, verify order book updates
   - Expected: Cell references with example values (e.g., "Cell C10 should show 99.50")
   - Pass/Fail: Binary criteria

3. **Test Case 2: Game State Display (DISP-02)**:
   - Setup: Connect to server
   - Steps: Verify game state cells update
   - Expected: Status, time, round number with example values
   - Pass/Fail: Binary criteria

4. **Test Case 3: My Orders Panel (DISP-03)**:
   - Setup: Submit test order
   - Steps: Verify order appears in My Orders panel
   - Expected: Order ID, side, price, quantity with example values
   - Pass/Fail: Binary criteria

5. **Test Case 4: Trades Panel (DISP-04)**:
   - Setup: Submit order that matches
   - Steps: Verify trade appears in Trades panel
   - Expected: Trade ID, price, quantity with example values
   - Pass/Fail: Binary criteria

6. **Troubleshooting section**:
   - Common issue: Display frozen
     - Check: mmg_debug.log for RPC_E_WRONG_THREAD errors
     - Action: Restart terminal
   - Common issue: Buttons don't work
     - Check: __mmg_cmds/ folder exists
     - Action: Check file permissions
   - Log file locations: mmg_debug.log, Excel VBA debug output

**Detail level** (per CONTEXT.md decisions):
- Detailed step-by-step with explicit actions
- Cell references for all expected results
- Example values using test data
- Binary pass/fail criteria
- Basic troubleshooting guidance

**Acceptance:**
- [ ] Manual test document created at specified path
- [ ] All 4 test cases documented (order book, game state, my orders, trades)
- [ ] Each test case has: Setup, Steps, Expected Results, Pass/Fail
- [ ] Expected results include cell references and example values
- [ ] Troubleshooting section includes log file locations and common errors
- [ ] Document follows detailed step-by-step format per CONTEXT.md

---

### Task 5: Manual Testing and Verification

**Owner:** User (Catherine)

**Prerequisites:**
- Tasks 1-3 complete (code changes implemented)
- Exchange server running
- Manual test document created (Task 4)

**Purpose:**
This is the final verification step where you (the user) will use the manual test document (02-MANUAL-TEST.md) to verify step-by-step that the display synchronization bug has been successfully fixed. The manual test document provides detailed instructions for you to follow and confirm that all display panels now update correctly.

**Process:**

1. **Execute all test cases from 02-MANUAL-TEST.md**:
   - Follow step-by-step instructions exactly as written
   - Record pass/fail for each test case
   - Capture screenshots of failures (if any)
   - Check mmg_debug.log for errors

2. **Verify all requirements are met**:
   - DISP-01: Order book updates within 100ms
   - DISP-02: Game state updates correctly
   - DISP-03: My Orders panel shows active orders
   - DISP-04: Trades panel displays matched trades
   - DISP-06: Threading model works correctly
   - DISP-07: Error handling captures failures

3. **Document your test results**:
   - Create test results summary
   - Include any failures or issues found
   - Attach relevant log excerpts
   - Note any deviations from expected behavior

**Acceptance:**
- [ ] You have executed all 4 test cases from 02-MANUAL-TEST.md
- [ ] All test cases PASS
- [ ] No RPC_E_WRONG_THREAD errors in logs
- [ ] Display updates appear within 100ms
- [ ] You have documented test results confirming debugging success

---

## Risk Assessment

**High Risk:**
- **COM initialization may fail in production**: If pythoncom or xlwings unavailable
  - Mitigation: Add clear error messages, fail fast with actionable guidance
  - Fallback: Add detailed error messages pointing to mmg_debug.log

**Medium Risk:**
- **Breaking existing functionality**: Removing exception handlers may expose new errors
  - Mitigation: Manual testing covers all major workflows
  - Fallback: Keep broad exception handler but add specific checks for fatal errors first

**Low Risk:**
- **Performance regression**: Additional logging may slow down polling loop
  - Mitigation: Use DEBUG level logging, can be disabled in production
  - Fallback: Remove verbose logging after verification

## Notes

- **Root cause confirmed**: Phase 1 identified thread-local object creation failure with fallback to wrong-thread objects
- **Fix approach**: Remove dangerous fallback, make COM initialization mandatory, let fatal errors propagate
- **Testing strategy**: Manual testing required because unit tests with mocks don't capture COM threading issues
- **Documentation**: Manual test document provides reproducible verification for all display requirements
- **Logging**: Existing instrumentation from Phase 1 will help verify fix works correctly

## Dependencies

- Phase 1 complete (diagnostic analysis done)
- Excel + Python environment available for manual testing
- Exchange server can be launched for integration testing
- xlwings and pythoncom libraries installed

---

### Critical Files for Implementation

- `excel_ui/terminal.py` - Core fix location: COM threading initialization (lines 241-264) and exception handling (lines 366-367)
- `excel_ui/ui_manager.py` - Understanding COM write operations for self-test design
- `.planning/phases/02-fix-display-synchronization/02-MANUAL-TEST.md` - Manual test document to create
- `client/connector.py` - Context for WebSocket threading model
- `excel_ui/handlers.py` - Context for message handling flow
