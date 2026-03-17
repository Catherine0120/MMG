# COM Threading Bug - Solution A Implementation Plan

**Date**: 2026-03-16
**Solution**: Queue-Based Architecture
**Status**: Ready for Implementation

---

## Problem Summary

**Error**: `pywintypes.com_error: (-2147417842, '应用程序调用一个已为另一线程整理的接口。', None, None)`

**Root Cause**:
- `UIManager` created on main thread with cached `self.sheet` (Excel COM object)
- `_poll_loop()` daemon thread calls `ui_manager.update_*()` methods
- These methods access `self.sheet` from wrong thread → RPC_E_WRONG_THREAD

**Current Architecture**:
```
Main Thread: Excel setup → sleep forever
Daemon Thread (_poll_loop): VBA commands + UI updates (COM calls) ← WRONG
Daemon Thread (WebSocket): Network only, updates Python caches ← OK
```

**Target Architecture**:
```
Main Thread: Excel setup → consume UI event queue → perform COM calls ← CORRECT
Daemon Thread (_poll_loop): VBA commands + enqueue UI events (no COM) ← CORRECT
Daemon Thread (WebSocket): Network only, updates Python caches ← OK (unchanged)
```

---

## Implementation Steps

### Step 1: Add UI Event Queue to Terminal

**File**: `excel_ui/terminal.py`

**Changes**:

1. Add queue import and instance variable in `__init__`:
```python
import queue

class Terminal:
    def __init__(self):
        # ... existing code ...
        self.ui_event_queue: queue.Queue = queue.Queue()
```

2. Modify `_poll_incoming()` to enqueue events instead of calling UI methods:

**Before** (lines ~308-350):
```python
def _poll_incoming(self) -> None:
    try:
        ui_mgr.update_connection_status(
            self._is_connected, self._user_id, self._username
        )
        # ... more direct UI calls ...
```

**After**:
```python
def _poll_incoming(self) -> None:
    """Enqueue UI update events (no COM calls)."""
    try:
        # Connection status
        self.ui_event_queue.put({
            "type": "connection_status",
            "connected": self._is_connected,
            "user_id": self._user_id,
            "username": self._username
        })

        # Game state
        if self.game_state is not None:
            self.ui_event_queue.put({
                "type": "game_state",
                "state": self.game_state
            })

        # Order books
        if self.order_books:
            self.ui_event_queue.put({
                "type": "order_books",
                "books": self.order_books.copy()
            })

        # My orders
        if self.my_orders is not None:
            self.ui_event_queue.put({
                "type": "my_orders",
                "orders": self.my_orders.copy()
            })

        # Portfolio
        if self.portfolio is not None:
            self.ui_event_queue.put({
                "type": "portfolio",
                "portfolio": self.portfolio.copy()
            })

        # Trades
        if self.trades:
            self.ui_event_queue.put({
                "type": "trades",
                "trades": self.trades.copy()
            })

    except Exception as e:
        logger.error(f"[POLL] Error enqueuing UI events: {e}")
```

**Key Changes**:
- No `ui_mgr.update_*()` calls
- All state pushed to queue as dict events
- Use `.copy()` for mutable objects to avoid cross-thread data races

---

### Step 2: Create UI Event Consumer in Main Thread

**File**: `excel_ui/terminal.py`

**Changes**:

1. Add new method `_consume_ui_events()`:
```python
def _consume_ui_events(self) -> None:
    """Drain UI event queue and perform Excel COM operations.

    Called from main thread only. Processes all pending events.
    """
    processed = 0
    while processed < 50:  # Limit per cycle to avoid blocking
        try:
            event = self.ui_event_queue.get_nowait()
        except queue.Empty:
            break

        try:
            event_type = event.get("type")

            if event_type == "connection_status":
                self.ui_manager.update_connection_status(
                    event["connected"],
                    event["user_id"],
                    event["username"]
                )

            elif event_type == "game_state":
                self.ui_manager.update_game_state(event["state"])

            elif event_type == "order_books":
                self.ui_manager.update_order_book(event["books"])

            elif event_type == "my_orders":
                self.ui_manager.update_my_orders(event["orders"])

            elif event_type == "portfolio":
                self.ui_manager.update_portfolio(event["portfolio"])

            elif event_type == "trades":
                self.ui_manager.update_trades(event["trades"])

            else:
                logger.warning(f"[UI] Unknown event type: {event_type}")

        except Exception as e:
            logger.error(f"[UI] Error processing event {event_type}: {e}")
            import traceback
            traceback.print_exc()

        processed += 1
```

2. Modify `launch()` to replace passive sleep with active event loop:

**Before** (lines ~250-260):
```python
def launch(self, username: str, host: str, port: int) -> None:
    # ... setup code ...

    logger.info("[TERMINAL] Entering main loop (Ctrl+C to exit)")
    try:
        while True:
            time.sleep(1)
    except KeyboardInterrupt:
        logger.info("[TERMINAL] Shutting down...")
```

**After**:
```python
def launch(self, username: str, host: str, port: int) -> None:
    # ... setup code ...

    logger.info("[TERMINAL] Entering main UI event loop (Ctrl+C to exit)")
    try:
        while True:
            self._consume_ui_events()
            time.sleep(0.1)  # 100ms cycle, responsive to UI updates
    except KeyboardInterrupt:
        logger.info("[TERMINAL] Shutting down...")
```

**Key Changes**:
- Main thread now actively consumes UI events every 100ms
- All Excel COM operations happen in main thread
- Responsive enough for real-time game updates

---

### Step 3: Verify Threading Model

**No code changes needed** - just verification:

1. **Main Thread** (`launch()` loop):
   - Creates `UIManager` with cached `self.sheet` ✓
   - Consumes `ui_event_queue` ✓
   - Calls `ui_manager.update_*()` methods ✓
   - All Excel COM operations ✓

2. **Daemon Thread** (`_poll_loop()`):
   - Calls `pythoncom.CoInitialize()` (for VBA file operations) ✓
   - Calls `_poll_cmd_queue()` (reads JSON files) ✓
   - Calls `_poll_incoming()` (enqueues events, no COM) ✓
   - No Excel COM operations ✓

3. **Daemon Thread** (WebSocket in `ClientConnector`):
   - Updates Python caches only ✓
   - No Excel COM operations ✓

---

## Testing Plan

### Phase 1: Verify No COM Errors

1. Start server: `python -m exchange.server`
2. Start user terminal: `python -m excel_ui.terminal Alice`
3. Check logs for:
   - ✓ No `RPC_E_WRONG_THREAD` errors
   - ✓ `[UI] Processing event: connection_status` messages
   - ✓ Excel cells updating correctly

### Phase 2: Verify Live Display

1. Start game from admin terminal
2. Submit orders via Excel buttons
3. Verify in Excel:
   - ✓ Game state changes from "WAITING" to "RUNNING"
   - ✓ Order book shows live bids/asks
   - ✓ "My Orders" table populates
   - ✓ Portfolio updates with positions
   - ✓ Trades table shows matched trades

### Phase 3: Stress Test

1. Submit rapid orders (10+ in quick succession)
2. Verify:
   - ✓ No queue overflow
   - ✓ All updates appear in Excel
   - ✓ No lag or freezing

---

## Rollback Plan

If Solution A causes issues:

1. Revert changes to `terminal.py`
2. Try Solution B (thread-local COM re-acquisition)
3. Modify `ui_manager.py` instead:
   - Store `workbook_name` and `sheet_name` strings
   - Each method re-acquires: `xw.Book(name).sheets[sheet_name]`

---

## Code Diff Summary

**Files Modified**: 1
- `excel_ui/terminal.py` (~100 lines changed)

**Files Unchanged**:
- `excel_ui/ui_manager.py` (no changes needed)
- `client/connector.py` (already correct)

**New Dependencies**: None (uses stdlib `queue`)

---

## Implementation Checklist

- [ ] Add `self.ui_event_queue = queue.Queue()` to `Terminal.__init__`
- [ ] Rewrite `_poll_incoming()` to enqueue events (no UI calls)
- [ ] Add `_consume_ui_events()` method
- [ ] Modify `launch()` main loop to call `_consume_ui_events()`
- [ ] Test: no COM errors
- [ ] Test: live display updates
- [ ] Test: stress test with rapid orders
- [ ] Update MEMORY_BANK.md with solution

---

## Expected Outcome

After implementation:
- ✓ No `RPC_E_WRONG_THREAD` errors
- ✓ User terminal live display syncs correctly
- ✓ Orders, trades, portfolio all update in real-time
- ✓ Clean threading model: all COM in main thread
- ✓ Scalable architecture for future features

**Estimated Implementation Time**: 30 minutes
**Risk Level**: Low (standard queue pattern)
