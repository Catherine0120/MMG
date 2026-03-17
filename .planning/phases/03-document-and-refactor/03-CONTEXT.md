# Phase 3: Document and Refactor - Context

**Gathered:** 2026-03-16
**Status:** Ready for planning
**Source:** Manual testing failure analysis + original Phase 3 objectives

<domain>
## Phase Boundary

Phase 3 was originally scoped as documentation and refactoring work (QUAL-01 through QUAL-05). However, manual testing of Phase 2's implementation revealed a critical regression bug that prevents the display synchronization fix from working. Phase 3 must now address:

1. **Fix Phase 2 Regression Bug** - Startup self-test has incorrect function call signature
2. **Complete Manual Testing** - Verify all display panels work end-to-end
3. **Original Documentation Objectives** - Threading model docs, inline comments, best practices

This phase delivers a fully working and documented display pipeline.

</domain>

<decisions>
## Implementation Decisions

### Phase 2 Regression Bug (CRITICAL)

**Problem Found:**
During manual testing following `.planning/phases/02-fix-display-synchronization/02-MANUAL-TEST.md`, the terminal failed to start with:
```
TypeError: UIManager.update_connection_status() missing 2 required positional arguments: 'user_id' and 'username'
```

**Root Cause:**
- File: `excel_ui/terminal.py`, line 278
- Current code: `thread_ui_manager.update_connection_status("TESTING")`
- Expected signature: `update_connection_status(connected: bool, user_id: int | None, username: str | None)`
- The startup self-test passes 1 argument but the function requires 3

**Impact:**
- Startup self-test fails immediately with TypeError
- Polling thread never starts
- No display updates occur (explains both user-reported issues)
- All manual test cases fail at Test Case 5 (startup self-test)

**Solution (LOCKED):**
Fix line 278 in `excel_ui/terminal.py` to call:
```python
thread_ui_manager.update_connection_status(True, self._user_id, self._username)
```

This matches the correct usage pattern seen at lines 133 and 155 in the same file.

### Manual Testing Completion (REQUIRED)

After fixing the regression bug, complete all 9 test cases from `02-MANUAL-TEST.md`:
- TC1: Order Book Updates (DISP-01)
- TC2: Game State Panel Updates (DISP-02)
- TC3: My Orders Panel (DISP-03)
- TC4: Trades Panel (DISP-04)
- TC5: Startup Self-Test (DISP-06)
- TC6: Fatal Error Propagation (DISP-07)
- TC7: Connection Status Updates (regression)
- TC8: Bot Status Panel (regression)
- TC9: Update Latency (performance)

Document test results in the manual test document.

### Threading Model Documentation (QUAL-01)

Create comprehensive documentation explaining:
- COM threading requirements in Windows/Excel
- Why thread-local xlwings objects are necessary
- How the polling thread initializes COM
- Thread boundaries and responsibilities
- Common pitfalls and how to avoid them

**Format:** Markdown document in `.planning/docs/` or inline in code

### Display Pipeline Documentation (QUAL-02, QUAL-03)

Document the complete display update flow:
- WebSocket message reception
- Python cache updates
- Polling thread COM writes
- Error handling at each stage
- Best practices for COM writes

**Format:** Architecture document with diagrams (text-based)

### Inline Comments (QUAL-04)

Add inline comments to critical code paths:
- `excel_ui/terminal.py` lines 228-283 (COM initialization and startup self-test)
- `excel_ui/terminal.py` lines 364-374 (exception handling in polling loop)
- Any other COM write locations
- Threading-sensitive code sections

**Style:** Explain WHY, not WHAT. Focus on threading constraints and COM requirements.

### Debug Logging Enhancement (QUAL-05)

Review and enhance existing debug logging:
- Ensure all COM writes are logged with `[POLL]` prefix
- Add timing information for performance analysis
- Log thread IDs for debugging threading issues
- Ensure error paths are fully logged

**Note:** Phase 1 already added instrumentation. This task reviews and completes it.

### Claude's Discretion

- Documentation format and location (markdown files vs inline vs both)
- Level of detail in architecture diagrams
- Whether to create a separate troubleshooting guide
- Whether to add type hints or additional validation

</decisions>

<canonical_refs>
## Canonical References

**Downstream agents MUST read these before planning or implementing.**

### Phase 2 Implementation
- `.planning/phases/02-fix-display-synchronization/02-02-SUMMARY.md` — Phase 2 Plan 2 implementation details
- `.planning/phases/02-fix-display-synchronization/02-MANUAL-TEST.md` — Manual testing procedures

### Phase 1 Diagnostic Work
- `.planning/phases/01-diagnose-display-pipeline/01-SUMMARY.md` — Phase 1 Plan 3 root cause analysis
- `.planning/phases/01-diagnose-display-pipeline/01-02-SUMMARY.md` — Phase 1 Plan 2 diagnostic tests

### Requirements
- `.planning/REQUIREMENTS.md` — All DISP and QUAL requirements
- `.planning/ROADMAP.md` — Phase 3 objectives and dependencies

### Implementation Files
- `excel_ui/terminal.py` — Terminal class with COM threading and polling loop
- `excel_ui/ui_manager.py` — UIManager class with update_connection_status signature

### Debug Logs
- `mmg_debug.log` — Contains TypeError from startup self-test failure (lines 51-56)

</canonical_refs>

<specifics>
## Specific Ideas

### Test Results Documentation

User reported two specific failures during manual testing:
1. "User interface inputs cannot synchronize to admin interface" - Orders submitted in Alice terminal don't appear in admin
2. "User interface cannot display server information" - Alice terminal shows no order book or game state updates

Both failures trace to the same root cause: polling thread never starts due to startup self-test TypeError.

### Testing Procedure Used

User followed this sequence:
```bash
python scripts/start_exchange.py --config examples/game_config.json
python scripts/start_terminal.py --user Alice --host localhost --port 8765
python scripts/start_admin.py --host localhost --port 8765
```

Then: Admin inputs START → Alice submits order → No response/display

### Expected vs Actual Behavior

**Expected (from Phase 2 Plan 2):**
- Console shows: `[POLL] COM initialized on polling thread`
- Console shows: `[POLL] Thread-local xlwings objects created successfully`
- Console shows: `[POLL] Startup self-test PASSED: COM write succeeded in X.XXXs`
- Display updates appear in Excel

**Actual:**
- Console shows TypeError at startup self-test
- Polling thread crashes
- No display updates occur

### Correct Function Usage Pattern

From `excel_ui/terminal.py`:
- Line 133: `self.ui_manager.update_connection_status(False, None, username)`
- Line 155: `self.ui_manager.update_connection_status(True, self._user_id, username)`
- Line 278 (BROKEN): `thread_ui_manager.update_connection_status("TESTING")`

The fix should use the same pattern as line 155 since we're testing a successful connection.

</specifics>

<deferred>
## Deferred Ideas

The following remain out of scope for Phase 3:

- Performance optimization (PERF-01, PERF-02, PERF-03) - deferred to v2
- Enhanced features (FEAT-01 through FEAT-04) - deferred to v2
- Automated integration tests for COM threading - unit tests cannot capture COM issues
- Refactoring beyond what's needed for clarity - keep changes minimal

</deferred>

---

*Phase: 03-document-and-refactor*
*Context gathered: 2026-03-16 via manual testing failure analysis*
