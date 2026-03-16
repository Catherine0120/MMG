# Phase 1: Diagnose Display Pipeline — Context

**Created:** 2026-03-16
**Phase Goal:** Identify root cause of display synchronization failure

## Decisions

### Diagnostic Instrumentation Strategy

**Decision:** Comprehensive instrumentation at pipeline boundaries

Add structured logging at each stage of the display pipeline:
1. WebSocket receive: Log message type and payload size in `connector._receive_loop()`
2. Queue operations: Log queue depth when putting/getting from `incoming_queue`
3. Message handling: Log handler invocation and state updates in `handlers.handle_message()`
4. Cached state: Log state changes after handler execution in `terminal._poll_incoming()`
5. COM writes: Log cell ranges and values before `ui_manager` methods write to Excel

**Rationale:** Boundary logging provides visibility into data flow without overwhelming logs. Each stage can be verified independently.

### Evidence Collection Approach

**Decision:** Log-based evidence collection with structured output

Use Python logging with DEBUG level to capture pipeline activity:
- Structured log format: `[COMPONENT] Event: details`
- Log to file: `mmg_debug.log` with timestamps
- Console output: INFO level for user feedback
- No breakpoints during initial diagnosis (preserve real-time behavior)

**Rationale:** Logs preserve timing information and can be analyzed post-mortem. Breakpoints would disrupt threading and polling behavior, potentially masking the bug.

### Hypothesis Testing Order

**Decision:** Sequential testing in dependency order

Test hypotheses in this sequence:
1. **WebSocket callbacks not firing** — Verify `connector._receive_loop()` receives messages
2. **Python caches empty** — Verify `terminal` cached state updates after handlers
3. **COM write failures** — Verify `ui_manager` methods execute without exceptions
4. **Layout not initialized** — Verify `ui_manager.setup_layout()` completes before writes

**Rationale:** Each hypothesis depends on the previous one. If callbacks don't fire, caches can't populate. If caches are empty, COM writes have nothing to display. Testing out of order risks false positives.

### Success Criteria

**Decision:** Root cause documented with reproduction steps

Diagnosis is complete when we have:
1. **Reproducible steps** — Exact sequence to trigger the bug
2. **Specific failure point** — File, function, and line where pipeline breaks
3. **Causal explanation** — Why the failure occurs (threading issue, race condition, exception, etc.)
4. **Evidence** — Log excerpts or test output proving the diagnosis

**Output:** Diagnostic report in `01-SUMMARY.md` with findings ready for Phase 2 fix implementation.

## Code Context

### Display Pipeline Architecture

**Flow:** WebSocket → incoming_queue → _poll_incoming() → handlers → cached state → COM writes

**Key Files:**
- [client/connector.py](client/connector.py) — WebSocket client, runs in daemon thread
- [excel_ui/terminal.py](excel_ui/terminal.py) — Top-level controller with cached state
- [excel_ui/handlers.py](excel_ui/handlers.py) — Message handlers (not button handlers)
- [excel_ui/ui_manager.py](excel_ui/ui_manager.py) — Excel COM write operations

**Threading Model:**
- **Main thread:** Initial Excel COM setup only
- **Daemon polling thread:** Runs `_poll_loop()`, makes all COM writes via xlwings
- **Daemon WebSocket thread:** Runs asyncio event loop, no COM access

**Thread-Safe Communication:**
```python
# connector.py
self.outgoing_queue: queue.Queue[str] = queue.Queue()  # main → WS
self.incoming_queue: queue.Queue[dict] = queue.Queue()  # WS → main
```

**Cached State (terminal.py):**
```python
self.game_state: str = "WAITING"
self.remaining_seconds: float = 0.0
self.order_books: dict[str, dict] = {}
self.my_orders: list[dict] = []
self.portfolio: dict = {}
self.recent_trades: list[dict] = []
```

**Polling Loop (terminal.py:_poll_loop):**
- Runs every `UI_POLL_INTERVAL_MS` (default: 100ms)
- Calls `_poll_incoming()` to drain queue and update UI
- Daemon thread ensures it doesn't block main thread

**COM Write Pattern (ui_manager.py):**
```python
def update_order_book(self, symbol: str, bids: list, asks: list) -> None:
    if self.sheet is None:
        return
    try:
        self.sheet.book.app.screen_updating = False
        # ... batch cell writes ...
    finally:
        self.sheet.book.app.screen_updating = True
```

### Known Constraints

1. **COM writes must happen on main thread** — xlwings limitation
2. **WebSocket runs in separate thread** — asyncio event loop requirement
3. **Queue-based communication** — Only thread-safe way to pass data
4. **Polling interval** — 100ms latency between queue put and UI update

### Reusable Assets

**Existing Test Infrastructure:**
- 48 passing tests for matching engine in `tests/`
- Test fixtures for order book scenarios
- Mock WebSocket client for integration tests

**Logging Infrastructure:**
- Python `logging` module already configured
- Logger instances: `mmg.connector`, `mmg.terminal`, `mmg.handlers`, `mmg.ui_manager`
- Current level: INFO (needs DEBUG for diagnosis)

**Debug Utilities:**
- VBA command queue mechanism for triggering actions
- Excel cell-based status display for user feedback

## Deferred Ideas

None captured during this phase discussion.

---
*Context finalized: 2026-03-16*
