---
phase: 02
phase_name: Fix Display Synchronization
created: 2026-03-16
requirements: [DISP-01, DISP-02, DISP-03, DISP-04, DISP-06, DISP-07]
dependencies: [phase-01]
---

# Phase 2 Context: Fix Display Synchronization

## Objective

Repair broken display pipeline and restore live updates to Excel terminal. Fix COM threading initialization failure identified in Phase 1, implement proper error handling, and verify all display panels update correctly.

## Prior Context from Phase 1

### Root Cause (from 01-SUMMARY.md)

**Failure point**: `excel_ui/terminal.py` lines 241-264 (COM initialization), 366-367 (exception swallowing)

**Failure mode**: Thread-local xlwings object creation fails → fallback to main-thread objects → RPC_E_WRONG_THREAD exceptions → all COM writes fail silently

**Key code evidence** (terminal.py:232-235):
```python
"""COM must be initialised on every thread that calls into Excel.  Without
this the xlwings cell-write calls in _poll_incoming raise silently (all
errors are swallowed by the try/except in that method), producing the
symptom of buttons working (pure file/WebSocket I/O) while the display
never updates."""
```

### Phase 1 Recommendations

1. **Ensure thread-local COM initialization succeeds**:
   - Add explicit error handling for `pythoncom.CoInitialize()`
   - Verify thread-local xlwings object creation
   - Remove dangerous fallback to `self.ui_manager` (line 264)

2. **Improve exception handling in _poll_incoming**:
   - Don't catch all exceptions with broad `except Exception`
   - Let COM threading errors propagate to _poll_loop
   - Add retry logic for transient COM errors only

3. **Add startup self-test**:
   - Verify first COM write succeeds after _poll_loop starts
   - Show error dialog to user if first write fails

### Threading Model (from 01-CONTEXT.md)

- **Main thread**: Initial Excel COM setup, creates `self.ui_manager`
- **Daemon polling thread**: Runs `_poll_loop()`, must create thread-local COM context
- **WebSocket thread**: Asyncio event loop, updates Python caches only (no COM)

**COM threading rules**:
- COM objects are apartment-threaded
- Objects created on Thread A cannot be used from Thread B
- Violation raises `RPC_E_WRONG_THREAD` or causes silent failures

## Code Context

### Critical Files

**excel_ui/terminal.py**
- Lines 230-278: `_poll_loop()` method with COM initialization
- Lines 241-264: Thread-local xlwings object creation with fallback (NEEDS FIX)
- Lines 279-377: `_poll_incoming()` method with broad exception handling (NEEDS FIX)
- Lines 62-69: Cached state for UI refresh (game_state, order_books, my_orders, portfolio, recent_trades)

**excel_ui/ui_manager.py**
- All Excel cell read/write operations
- Methods: `update_game_state()`, `update_order_book()`, `update_my_orders()`, `update_portfolio()`, `update_recent_trades()`
- Batch-updating cells with new data
- Screen updating toggling to minimize flickering

**excel_ui/handlers.py**
- Button click handlers (on_connect_click, on_submit_order_click, etc.)
- Global terminal reference set by ExcelTerminal.launch()

**client/connector.py**
- WebSocket client in daemon thread
- Thread-safe queues: outgoing_queue (main → WS), incoming_queue (WS → main)
- Lines 202-227: `_receive_loop()` with message logging

### Display Pipeline Flow

```
WebSocket message arrives
  ↓
connector.py: _receive_loop() puts message in incoming_queue
  ↓
terminal.py: _poll_incoming() reads from incoming_queue
  ↓
terminal.py: Updates Python cache (self.order_books, self.my_orders, etc.)
  ↓
terminal.py: Calls ui_mgr.update_*() methods
  ↓
ui_manager.py: Writes to Excel cells via xlwings COM
  ↓
Excel display updates
```

**Failure occurs at**: ui_mgr.update_*() calls when using wrong-thread COM objects

### VBA Command Queue (Working Correctly)

Buttons work because they use file I/O, not COM:
1. VBA writes JSON command file to `__mmg_cmds_{user}/` directory
2. `_poll_commands()` reads JSON files (pure file I/O)
3. Handlers execute (may use COM, but on correct thread context)

## Implementation Decisions

### Manual Test Documentation Scope

**Deliverable**: Detailed manual test document for verifying display pipeline fix

**Detail level**: Detailed step-by-step
- Explicit actions with cell references
- Example: "Click Connect button → Wait for status cell B2 to show 'Connected' → Enter BUY in cell E5 → Enter 100 in F5..."
- Prevents operator error, ensures reproducible testing

**Expected results**: Example values using test data
- Concrete examples: "Order book cell C10 should show 99.50 (your bid)"
- Uses specific test data for verification
- Makes pass/fail determination clear

**Pass/fail criteria**: Binary (simple yes/no)
- "PASS if order book updates, FAIL if frozen"
- Simple criteria for each test case
- No timing requirements or detailed failure categorization

**Troubleshooting guidance**: Basic troubleshooting
- Include common issues and where to look
- Example: "If display frozen, check mmg_debug.log for RPC_E_WRONG_THREAD errors"
- Example: "If buttons don't work, check __mmg_cmds/ folder exists"
- Log file locations and error patterns

**Test coverage**: All display panels (per ROADMAP deliverables)
- Order book updates (DISP-01)
- Game state updates (DISP-02)
- My Orders panel (DISP-03)
- Trades panel (DISP-04)

**Document format**: Markdown file in `.planning/phases/02-fix-display-synchronization/`
- Filename: `02-MANUAL-TEST.md`
- Sections: Prerequisites, Test Cases, Troubleshooting
- Each test case: Setup → Steps → Expected Results → Pass/Fail

### COM Initialization Fix Strategy (Inherited from Phase 1)

**Approach**: Fail-fast over silent fallback
- Remove fallback to `self.ui_manager` on thread-local object creation failure
- Log critical error and stop polling thread if COM initialization fails
- Better to fail visibly than silently break display

**Error handling**: Explicit validation
- Don't catch and ignore `pythoncom.CoInitialize()` exceptions
- Verify `xw.Book(self._workbook_path)` succeeds
- Test that `thread_ui_manager.sheet` is accessible

### Exception Handling Boundaries (Inherited from Phase 1)

**Current problem**: Broad `except Exception` at terminal.py:366-367 swallows all errors

**Fix approach**: Let COM threading errors propagate
- Remove broad exception handler in `_poll_incoming()`
- Let fatal errors (RPC_E_WRONG_THREAD) propagate to `_poll_loop()`
- Add specific handlers for transient COM errors only (if needed)

### Startup Verification (Inherited from Phase 1)

**Approach**: Self-test after _poll_loop starts
- Verify first COM write succeeds within 1 second of launch
- Log success: "Display pipeline verified"
- If verification fails: Log critical error, show user feedback

**User feedback**: Log file only (no blocking dialogs)
- Write clear error messages to mmg_debug.log
- User can check log if display doesn't update
- Avoid blocking Excel launch with error dialogs

## Deferred Ideas

None - scope is well-defined by Phase 1 root cause analysis.

## Success Criteria

- [ ] COM threading initialization fixed (no fallback to wrong-thread objects)
- [ ] Exception handling improved (fatal errors propagate, not swallowed)
- [ ] Startup self-test verifies display pipeline works
- [ ] All display panels update correctly (order book, game state, my orders, trades)
- [ ] Manual test document created with detailed steps
- [ ] Manual testing confirms all display panels work end-to-end

---

*Context created: 2026-03-16*
*Ready for planning*
