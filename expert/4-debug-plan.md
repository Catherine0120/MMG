# Debug Plan: UI Lag & Button Response Issues

**Date**: 2026-03-17
**Status**: Active Investigation
**Priority**: P0 (blocks end-to-end testing)

---

## Problem Summary

**Symptoms**:
1. Timer updates every ~5 seconds (should be 1 second)
2. Submit Order button intermittently unresponsive
3. COM errors in my_orders/portfolio refresh
4. Apparent correlation: `price=100` works, `price=200` fails (likely timing artifact)

**Root Cause Hypothesis**:
UI main thread / polling daemon thread is severely blocked (~80% event loss). This is NOT a price-specific bug, but a **timing-based failure** where button clicks during blocked periods appear to fail.

---

## Technical Context

### Current Threading Architecture

```
User Terminal Process:

  Main thread (startup only):
    - xw.App(), setup Excel layout, inject VBA, save .xlsm, connect
    - After launch(): sleeps in `while True: sleep(1)`

  Daemon thread -- Polling loop (_poll_loop):
    - Calls pythoncom.CoInitialize() at thread start  <-- COM-safe
    - Every ~100 ms: reads VBA command files (_poll_cmd_queue)
    - Every ~100 ms: pushes Python caches to Excel cells (_poll_incoming)
    - Handles layout rebuild when new instruments arrive (_layout_dirty flag)

  Daemon thread -- WebSocket / asyncio:
    - Receives server messages, updates Python-side caches ONLY
    - Callbacks: _on_order_book_update, _on_order_update, _on_trade, etc.
    - NEVER calls Excel COM (wrong thread / no COM initialization)

Key invariant: All Excel COM calls happen exclusively on the polling daemon thread.
               WebSocket callbacks only update Python dicts/lists.
```

### Recent Fix (10.4) - Snapshot Architecture

- High-frequency state (`connection_status`, `game_status`, `order_book`) → `self._ui_snapshot` (atomic dict)
- Low-frequency state (`my_orders`, `portfolio`, `recent_trades`, `game_events`) → queue
- Urgent flags for state transitions

**Problem**: Despite this optimization, severe blocking persists.

---

## Phase 1: Diagnostic Instrumentation

### 1.1 Confirm Price vs Timing Hypothesis

**Goal**: Determine if failure is price-specific or timing-based.

**Method**:
```
Test matrix (10 trials each):
  - price=100, qty=10  (5 trials)
  - price=200, qty=10  (5 trials)
  - price=100, qty=10  (5 trials)
  - price=200, qty=10  (5 trials)

Record for each trial:
  - Timestamp of button click
  - Timer display value at click time
  - Whether cmd file was created (check __mmg_cmds_<user>/)
  - Whether server received order (server log)
  - Whether UI updated (order book / my orders)
```

**Expected outcome**: If timing-based, failures will cluster during periods of UI lag regardless of price.

### 1.2 VBA Instrumentation

**File**: `excel_ui/ui_manager.py` → `_inject_vba_module()`

**Add to `MMG_SubmitOrder` macro**:
```vba
Sub MMG_SubmitOrder()
    On Error GoTo ErrorHandler

    Dim priceVal As String
    priceVal = Range("D25").Value

    ' DIAGNOSTIC: Log actual read value
    Open CMD_DIR & "\debug_price_" & Format(Now, "yyyymmdd_hhnnss") & ".txt" For Output As #1
    Print #1, "Price read: " & priceVal
    Close #1

    ' ... rest of existing code ...

ErrorHandler:
    Open CMD_DIR & "\debug_error_" & Format(Now, "yyyymmdd_hhnnss") & ".txt" For Output As #2
    Print #2, "Error: " & Err.Description
    Close #2
End Sub
```

**Expected outcome**: Confirm whether VBA reads correct value from D25, or if Excel state is inconsistent.

### 1.3 Chain Breakpoint Logging

**Add timestamps at each stage**:

1. **VBA** (`MMG_SubmitOrder`): Write timestamp to cmd file payload
2. **Terminal** (`_poll_cmd_queue`): Log when cmd file is read
3. **Terminal** (`_execute_vba_command`): Log dispatch to `do_submit_order`
4. **API** (`TradingAPI.submit_limit_order`): Log outgoing WebSocket message
5. **Server** (`_handle_submit_order`): Log incoming order with user_id

**Implementation**:
```python
# terminal.py _poll_cmd_queue
logger.info(f"[CMD_QUEUE] Read {cmd_file.name} at {time.time():.3f}")

# terminal.py _execute_vba_command
logger.info(f"[DISPATCH] {cmd_data['cmd']} at {time.time():.3f}")

# api.py submit_limit_order
logger.info(f"[API_SEND] SUBMIT_ORDER {symbol} {side} {price}x{quantity} at {time.time():.3f}")

# server.py _handle_submit_order
logger.info(f"[SERVER_RECV] SUBMIT_ORDER from user_id={user_id} at {time.time():.3f}")
```

**Expected outcome**: Identify which stage is dropping or delaying messages.

---

## Phase 2: Identify Blocking Source

### 2.1 Profile COM Write Performance

**Goal**: Measure actual time spent in Excel COM operations.

**Method**:
```python
# terminal.py _poll_incoming or _consume_ui_events

import time

def _consume_ui_events(self):
    start = time.perf_counter()

    # ... existing COM writes ...

    elapsed = time.perf_counter() - start
    if elapsed > 0.05:  # >50ms is concerning
        logger.warning(f"[PERF] _consume_ui_events took {elapsed*1000:.1f}ms")
```

**Expected outcome**: Identify if individual COM writes are taking >100ms, causing queue backpressure.

### 2.2 Investigate COM Errors

**Current symptom**: "my_orders / portfolio 区域存在 COM 报错"

**Method**:
```python
# terminal.py or ui_manager.py - wrap all COM writes

try:
    self.sheet.range("J5:M15").value = portfolio_data
except Exception as e:
    logger.error(f"[COM_ERROR] Portfolio update failed: {e}", exc_info=True)
    # Continue execution - don't crash the poll loop
```

**Expected outcome**: Capture specific COM error types (e.g., `pywintypes.com_error`, timeout, access violation).

### 2.3 Monitor Queue Depth

**Goal**: Detect queue backpressure.

**Method**:
```python
# terminal.py _poll_loop

def _poll_loop(self):
    pythoncom.CoInitialize()

    while self._running:
        queue_size = self._incoming_queue.qsize()
        if queue_size > 10:
            logger.warning(f"[QUEUE] Backpressure detected: {queue_size} pending events")

        # ... existing poll logic ...
```

**Expected outcome**: Confirm if queue is growing unbounded during lag periods.

---

## Phase 3: Solution Strategies

### Strategy A: Reduce COM Write Frequency (Quick Win)

**Rationale**: If COM writes are the bottleneck, reduce frequency.

**Implementation**:
```python
# terminal.py _poll_loop

POLL_INTERVAL_MS = 200  # Increase from 100ms to 200ms
CMD_POLL_INTERVAL_MS = 50  # Keep command queue responsive

last_ui_update = 0
last_cmd_check = 0

while self._running:
    now = time.time()

    # Check command queue frequently (button responsiveness)
    if now - last_cmd_check >= CMD_POLL_INTERVAL_MS / 1000:
        self._poll_cmd_queue()
        last_cmd_check = now

    # Update UI less frequently (reduce COM load)
    if now - last_ui_update >= POLL_INTERVAL_MS / 1000:
        self._consume_ui_events()
        last_ui_update = now

    time.sleep(0.01)  # 10ms sleep to avoid busy-wait
```

**Trade-off**: Slightly slower UI updates, but more responsive buttons.

### Strategy B: Batch COM Writes (Medium Effort)

**Rationale**: Reduce number of COM calls by batching multiple updates.

**Implementation**:
```python
# ui_manager.py - add batch update method

def batch_update(self, updates: dict):
    """
    updates = {
        "game_status": {"state": "RUNNING", "remaining": 120.5},
        "order_book": {...},
        "portfolio": {...}
    }
    """
    with self.app.screen_updating = False:
        if "game_status" in updates:
            self._update_game_status(updates["game_status"])
        if "order_book" in updates:
            self._update_order_book(updates["order_book"])
        if "portfolio" in updates:
            self._update_portfolio(updates["portfolio"])
    # Single screen refresh at end
```

**Trade-off**: More complex code, but fewer COM round-trips.

### Strategy C: Separate Input Region from Display Region (High Impact)

**Rationale**: Prevent UI refresh from overwriting user input.

**Current layout issue**: If D25 (price input) is being refreshed by `_consume_ui_events`, user input can be lost.

**Implementation**:
1. **Audit all COM writes** in `ui_manager.py` to ensure NO write touches input cells:
   - B1, D1 (server, port)
   - B2 (username)
   - B5 (instrument selector)
   - B24, D24 (side, type)
   - B25, D25, F25 (symbol, price, qty)

2. **Add input cell protection**:
```python
# ui_manager.py setup_layout

# Mark input cells as "locked=False" and protect sheet
input_cells = ["B1", "D1", "B2", "B5", "B24", "D24", "B25", "D25", "F25"]
for cell in input_cells:
    self.sheet.range(cell).api.Locked = False

self.sheet.api.Protect(
    DrawingObjects=False,
    Contents=True,
    Scenarios=False,
    UserInterfaceOnly=True  # Allow VBA to write
)
```

**Expected outcome**: User input cannot be overwritten by Python COM writes.

### Strategy D: Async COM Writes (High Effort, High Risk)

**Rationale**: Offload COM writes to avoid blocking the poll loop.

**Implementation**: Use `pythoncom.CoInitialize()` in a separate thread pool for COM writes.

**Trade-off**: Complex threading, potential race conditions, not recommended unless A/B/C fail.

---

## Phase 4: Validation

### 4.1 Success Criteria

After implementing fixes:
1. Timer updates every 1 second (±0.2s tolerance)
2. Submit Order button responds within 500ms (cmd file created)
3. No COM errors in logs during 5-minute test
4. 20/20 successful order submissions at various prices (100, 150, 200, 250)

### 4.2 Regression Testing

Run existing test suite:
```bash
python -m pytest tests/ -q
```

Ensure 48 tests still pass.

---

## Recommended Execution Order

1. **Phase 1.1-1.3** (Diagnostics): Gather data to confirm hypothesis (~30 min)
2. **Phase 2.1-2.3** (Profiling): Identify bottleneck (~30 min)
3. **Phase 3.A** (Quick win): Reduce poll frequency, test (~15 min)
4. **Phase 3.C** (High impact): Protect input cells, test (~30 min)
5. **Phase 3.B** (If needed): Batch COM writes (~1 hour)
6. **Phase 4** (Validation): Full E2E test (~30 min)

**Total estimated effort**: 3-4 hours

---

## Open Questions

1. **Excel version**: Which version of Excel is being used? Older versions have slower COM performance.
2. **Screen updating**: Is `app.screen_updating = False` being used consistently around all COM writes?
3. **Calculation mode**: Is Excel in automatic calculation mode? If yes, each write may trigger recalc.
4. **Other add-ins**: Are other Excel add-ins running that could interfere with COM?

---

## References

- `MEMORY_BANK.md` §3.6 (Threading Model)
- `MEMORY_BANK.md` §10.4 (Timer Drift Fix)
- `MEMORY_BANK.md` §10.5 (Current Issue)
- `expert/4-debug-slow-sync.txt` (Debug Report)
- `excel_ui/terminal.py` (_poll_loop implementation)
- `excel_ui/ui_manager.py` (COM write methods)
