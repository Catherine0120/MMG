# Plan 3: Analyze Evidence and Document Root Cause

**Wave:** 3
**Depends on:** 01-PLAN, 02-PLAN
**Requirement:** DISP-05

## Objective

Analyze diagnostic test results and log evidence to identify the specific failure point, document root cause with reproducible steps, and create diagnostic report for Phase 2.

## Success Criteria

- [ ] Log evidence from `mmg_debug.log` analyzed to identify failure point
- [ ] Specific failure location documented: file, function, and line number
- [ ] Causal explanation documented: why the failure occurs (threading, race condition, exception, etc.)
- [ ] Reproducible steps documented: exact sequence to trigger the bug
- [ ] `01-SUMMARY.md` created with complete diagnostic report
- [ ] Report includes log excerpts as evidence
- [ ] Report ready for Phase 2 fix implementation

## Prompt

Analyze diagnostic evidence and create comprehensive root cause report.

**Context:**
Plans 1 and 2 have instrumented the pipeline and executed diagnostic tests. Now we need to analyze the evidence to pinpoint exactly where and why the display pipeline fails.

**Tasks:**

1. **Review test results:**
   - Read the output from `pytest tests/test_display_pipeline.py -v --tb=short`
   - Identify which hypothesis test failed first:
     - If `test_websocket_receives_messages` failed: WebSocket callbacks not firing
     - If `test_cache_updates_from_queue` failed: Cache population broken
     - If `test_com_writes_execute` failed: COM writes failing
     - If `test_layout_setup_before_writes` failed: Layout not initialized
     - If all passed: Issue is timing/threading related (race condition)

2. **Analyze log evidence:**
   - Read `mmg_debug.log` completely
   - Extract log sequences for each pipeline stage:
     - `[CONNECTOR]` entries: WebSocket message receipt
     - `[TERMINAL]` entries: Queue operations and cache updates
     - `[HANDLERS]` entries: Message handler invocations
     - `[UI_MANAGER]` entries: COM write attempts
   - Look for:
     - Missing log entries (stage never executed)
     - Error messages or exceptions
     - Timing gaps (long delays between stages)
     - Queue depth anomalies (backpressure or starvation)

3. **Identify failure point:**
   - Determine exact location:
     - File path (e.g., `excel_ui/terminal.py`)
     - Function name (e.g., `_poll_incoming`)
     - Line number (if exception occurred)
   - Determine failure mode:
     - Exception raised (what type, what message)
     - Silent failure (code path not executed)
     - Race condition (timing-dependent failure)
     - Threading issue (COM access from wrong thread)

4. **Document causal explanation:**
   - Explain WHY the failure occurs:
     - If WebSocket: Is asyncio event loop not running? Connection dropped?
     - If cache: Is handler not being called? Handler exception swallowed?
     - If COM: Is xlwings raising exception? Sheet object None? Wrong thread?
     - If layout: Is `setup_layout()` not called before first write?
   - Reference specific code patterns that cause the issue
   - Explain how threading model contributes (if applicable)

5. **Create reproducible steps:**
   - Document exact sequence to trigger the bug:
     1. Start MMG terminal with `python -m excel_ui.terminal`
     2. Connect to server at `ws://localhost:8765`
     3. Server sends order book update message
     4. Observe: [specific failure behavior]
   - Include any timing requirements (e.g., "fails only on first message")
   - Include any environment requirements (e.g., "fails only on Windows")

6. **Create diagnostic report:**
   - Create `.planning/phases/01-diagnose-display-pipeline/01-SUMMARY.md`
   - Use this structure:
     ```markdown
     # Phase 1 Diagnostic Report: Display Pipeline

     **Date:** 2026-03-16
     **Status:** Complete
     **Root Cause Identified:** [Yes/No]

     ## Executive Summary

     [One paragraph: what failed, where, and why]

     ## Failure Point

     - **File:** [path]
     - **Function:** [name]
     - **Line:** [number if known]
     - **Failure Mode:** [exception/silent/race/threading]

     ## Root Cause

     [Detailed explanation of WHY the failure occurs]

     ## Evidence

     ### Test Results

     [Paste relevant pytest output]

     ### Log Evidence

     [Paste relevant log excerpts from mmg_debug.log]

     ## Reproducible Steps

     1. [Step 1]
     2. [Step 2]
     3. [Observe: failure behavior]

     ## Hypothesis Testing Results

     - [ ] Hypothesis 1 (WebSocket callbacks): [Pass/Fail]
     - [ ] Hypothesis 2 (Cache population): [Pass/Fail]
     - [ ] Hypothesis 3 (COM writes): [Pass/Fail]
     - [ ] Hypothesis 4 (Layout initialization): [Pass/Fail]

     ## Recommendations for Phase 2

     [Specific fix recommendations based on root cause]

     ## Appendix: Full Logs

     [Optional: full mmg_debug.log contents if needed]
     ```

7. **Verify report completeness:**
   - Check that all 4 success criteria from CONTEXT.md are met:
     - ✓ Reproducible steps
     - ✓ Specific failure point
     - ✓ Causal explanation
     - ✓ Evidence
   - Ensure report is actionable for Phase 2 (fix implementation)

**Verification:**
- `01-SUMMARY.md` exists in `.planning/phases/01-diagnose-display-pipeline/`
- Report contains all required sections
- Evidence (logs and test output) is included
- Root cause explanation is clear and specific
- Reproducible steps are complete

**Files to create:**
- `.planning/phases/01-diagnose-display-pipeline/01-SUMMARY.md`

**Files to read:**
- `mmg_debug.log` (generated by Plan 2)
- Test output from `pytest tests/test_display_pipeline.py -v`

## Validation

This plan satisfies DISP-05 validation criteria:
- **Pipeline verified:** Complete analysis of WebSocket → Python cache → Excel COM writes
- **Root cause identified:** Specific failure point documented with evidence
- **Phase complete:** Diagnostic report ready for Phase 2 fix implementation

Verification steps:
1. Read `01-SUMMARY.md` and confirm all sections are complete
2. Verify evidence section includes actual log excerpts (not placeholders)
3. Verify reproducible steps are specific and actionable
4. Verify recommendations for Phase 2 are concrete and based on root cause

## Notes

- If root cause is NOT identified after analysis, document what is known and what remains unclear
- If multiple failure points exist, prioritize by severity and document all
- If issue is timing-dependent (race condition), document the timing window and conditions
- The diagnostic report is the primary deliverable for Phase 1—it must be comprehensive
- Phase 2 planning depends on this report, so accuracy is critical
