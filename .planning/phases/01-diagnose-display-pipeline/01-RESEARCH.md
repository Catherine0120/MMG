# Phase 1: Diagnose Display Pipeline - Research

**Researched:** 2026-03-16
**Domain:** Multi-threaded Python debugging with WebSocket/asyncio and Excel COM automation
**Confidence:** HIGH

## Summary

Phase 1 requires diagnosing a display synchronization failure in a multi-threaded Python application that bridges WebSocket communication with Excel COM automation. The architecture uses daemon threads for WebSocket I/O and UI polling, with queue-based communication to maintain thread safety around xlwings COM operations.

The diagnostic challenge involves instrumenting a pipeline with three distinct threading contexts: (1) asyncio event loop in WebSocket thread, (2) queue-based message passing, and (3) COM writes in polling thread. The key constraint is xlwings' requirement that COM objects cannot be passed between threads—all Excel operations must fully qualify references within the thread function.

**Primary recommendation:** Use structured logging at pipeline boundaries with DEBUG level, verify each stage independently in dependency order (WebSocket → queue → handlers → cache → COM), and avoid breakpoints that would disrupt timing-dependent threading behavior.

## User Constraints (from CONTEXT.md)

### Locked Decisions

**Diagnostic Instrumentation Strategy:** Comprehensive instrumentation at pipeline boundaries

Add structured logging at each stage of the display pipeline:
1. WebSocket receive: Log message type and payload size in `connector._receive_loop()`
2. Queue operations: Log queue depth when putting/getting from `incoming_queue`
3. Message handling: Log handler invocation and state updates in `handlers.handle_message()`
4. Cached state: Log state changes after handler execution in `terminal._poll_incoming()`
5. COM writes: Log cell ranges and values before `ui_manager` methods write to Excel

**Rationale:** Boundary logging provides visibility into data flow without overwhelming logs. Each stage can be verified independently.

**Evidence Collection Approach:** Log-based evidence collection with structured output

Use Python logging with DEBUG level to capture pipeline activity:
- Structured log format: `[COMPONENT] Event: details`
- Log to file: `mmg_debug.log` with timestamps
- Console output: INFO level for user feedback
- No breakpoints during initial diagnosis (preserve real-time behavior)

**Rationale:** Logs preserve timing information and can be analyzed post-mortem. Breakpoints would disrupt threading and polling behavior, potentially masking the bug.

**Hypothesis Testing Order:** Sequential testing in dependency order

Test hypotheses in this sequence:
1. **WebSocket callbacks not firing** — Verify `connector._receive_loop()` receives messages
2. **Python caches empty** — Verify `terminal` cached state updates after handlers
3. **COM write failures** — Verify `ui_manager` methods execute without exceptions
4. **Layout not initialized** — Verify `ui_manager.setup_layout()` completes before writes

**Rationale:** Each hypothesis depends on the previous one. If callbacks don't fire, caches can't populate. If caches are empty, COM writes have nothing to display. Testing out of order risks false positives.

**Success Criteria:** Root cause documented with reproduction steps

Diagnosis is complete when we have:
1. **Reproducible steps** — Exact sequence to trigger the bug
2. **Specific failure point** — File, function, and line where pipeline breaks
3. **Causal explanation** — Why the failure occurs (threading issue, race condition, exception, etc.)
4. **Evidence** — Log excerpts or test output proving the diagnosis

**Output:** Diagnostic report in `01-SUMMARY.md` with findings ready for Phase 2 fix implementation.

### Claude's Discretion

None specified—all diagnostic approach decisions are locked.

### Deferred Ideas (OUT OF SCOPE)

None captured during phase discussion.

## Phase Requirements

| ID | Description | Research Support |
|----|-------------|-----------------|
| DISP-05 | Display pipeline verified: WebSocket → Python cache → Excel COM writes | Threading model, logging instrumentation, queue debugging patterns, xlwings constraints |

## Standard Stack

### Core
| Library | Version | Purpose | Why Standard |
|---------|---------|---------|--------------|
| websockets | 16.0 | Async WebSocket client/server | Built on asyncio, production-ready, excellent debugging support |
| xlwings | 0.33.15 | Excel COM automation from Python | Industry standard for Python-Excel integration, active maintenance |
| pytest | 9.0.2 | Testing framework | De facto standard for Python testing, excellent fixture support |
| logging (stdlib) | 3.x | Structured logging | Built-in, thread-safe, configurable handlers and formatters |
| queue (stdlib) | 3.x | Thread-safe queues | Built-in, proven thread synchronization primitive |

### Supporting
| Library | Version | Purpose | When to Use |
|---------|---------|---------|-------------|
| asyncio (stdlib) | 3.x | Async event loop | Required for websockets library |
| threading (stdlib) | 3.x | Daemon thread management | Required for polling loop and WebSocket thread |
| json (stdlib) | 3.x | Message serialization | WebSocket protocol uses JSON |

### Alternatives Considered
| Instead of | Could Use | Tradeoff |
|------------|-----------|----------|
| websockets | aiohttp WebSocket | More features but heavier, unnecessary for simple client |
| xlwings | pywin32 COM | Lower-level control but much more complex API |
| pytest | unittest | Built-in but less expressive, weaker fixture system |

**Installation:**
```bash
pip install websockets==16.0 xlwings==0.33.15 pytest==9.0.2
```

**Version verification:** Confirmed against PyPI on 2026-03-16. All versions are current stable releases.

## Architecture Patterns

### Recommended Project Structure
```
mmg/
├── client/              # WebSocket client (daemon thread)
├── excel_ui/            # Excel COM operations (main/polling thread)
│   ├── terminal.py      # Top-level controller with cached state
│   ├── handlers.py      # Message handlers
│   └── ui_manager.py    # COM write operations
├── tests/               # Test suite
└── logs/                # Debug logs (mmg_debug.log)
```

### Pattern 1: Queue-Based Thread Communication
**What:** Use `queue.Queue` for thread-safe message passing between WebSocket thread and polling thread
**When to use:** Any time data crosses thread boundaries in Python
**Example:**
```python
# Source: Python stdlib documentation + xlwings threading constraints
import queue
import threading

class Connector:
    def __init__(self):
        self.incoming_queue: queue.Queue[dict] = queue.Queue()
        self.outgoing_queue: queue.Queue[str] = queue.Queue()

    def _receive_loop(self):
        # WebSocket thread: put messages into queue
        async for raw in ws:
            parsed = json.loads(raw)
            self.incoming_queue.put(parsed)

class Terminal:
    def _poll_incoming(self):
        # Polling thread: drain queue and update state
        while not self.connector.incoming_queue.empty():
            msg = self.connector.incoming_queue.get()
            self._handle_message(msg)
```

### Pattern 2: Fully Qualified COM References in Threads
**What:** Never pass xlwings objects between threads; fully qualify all references within thread function
**When to use:** Any xlwings COM operation in a daemon thread
**Example:**
```python
# Source: xlwings documentation - Threading section
# WRONG: Passing xlwings object to thread
def worker(sheet):
    sheet.range("A1").value = "Hello"  # Will fail

# CORRECT: Fully qualify within thread
def worker():
    import xlwings as xw
    wb = xw.Book("MyBook.xlsx")
    wb.sheets["Sheet1"].range("A1").value = "Hello"
```

### Pattern 3: Boundary Logging for Multi-Threaded Pipelines
**What:** Log at each stage transition with component prefix and structured format
**When to use:** Debugging data flow across threads
**Example:**
```python
# Source: Python logging best practices
import logging

logger = logging.getLogger("mmg.connector")

async def _receive_loop(self):
    async for raw in ws:
        parsed = json.loads(raw)
        msg_type = parsed.get("type", "UNKNOWN")
        logger.debug(f"[CONNECTOR] Received: {msg_type}, size: {len(raw)} bytes")
        self.incoming_queue.put(parsed)
        logger.debug(f"[CONNECTOR] Queue depth: {self.incoming_queue.qsize()}")
```

### Pattern 4: COM Write Batching with Screen Updates Disabled
**What:** Disable Excel screen updates during batch writes, re-enable in finally block
**When to use:** All xlwings COM write operations
**Example:**
```python
# Source: xlwings performance best practices
def update_order_book(self, symbol: str, bids: list, asks: list):
    if self.sheet is None:
        return
    try:
        self.sheet.book.app.screen_updating = False
        # Batch cell writes here
        self.sheet.range("A1:A10").value = [[b] for b in bids]
    finally:
        self.sheet.book.app.screen_updating = True
```

### Anti-Patterns to Avoid
- **Passing xlwings objects to threads:** Violates COM apartment model, causes crashes
- **Breakpoints in timing-critical code:** Disrupts threading behavior, masks race conditions
- **Synchronous blocking in asyncio:** Blocks event loop, prevents WebSocket message processing
- **Excessive logging in hot paths:** DEBUG logging in 100ms polling loop can impact performance

## Don't Hand-Roll

| Problem | Don't Build | Use Instead | Why |
|---------|-------------|-------------|-----|
| Thread-safe message passing | Custom locks/conditions | `queue.Queue` | Handles all edge cases (full queue, empty queue, thread safety) |
| Async WebSocket client | Raw socket + select/poll | `websockets` library | Handles framing, ping/pong, close handshake, reconnection |
| Structured logging | Print statements with timestamps | `logging` module | Thread-safe, configurable levels, multiple handlers, filtering |
| Excel COM automation | Direct pywin32 COM calls | `xlwings` | Abstracts COM complexity, handles object lifetime, Pythonic API |
| Test fixtures for threads | Manual thread setup/teardown | pytest fixtures with `@pytest.fixture` | Automatic cleanup, dependency injection, scope management |

**Key insight:** Multi-threaded debugging is deceptively complex. Race conditions are non-deterministic, timing-dependent, and easily masked by instrumentation. Use proven primitives (Queue, logging) rather than custom synchronization.

## Common Pitfalls

### Pitfall 1: xlwings Objects Crossing Thread Boundaries
**What goes wrong:** Passing xlwings Sheet/Range objects to daemon threads causes COM errors or silent failures
**Why it happens:** Windows COM apartment model requires objects stay in creating thread
**How to avoid:** Fully qualify all xlwings references within thread function—never pass objects as parameters
**Warning signs:** `pywintypes.com_error`, silent failures where COM writes don't appear, Excel crashes

### Pitfall 2: Breakpoints Masking Race Conditions
**What goes wrong:** Bug disappears when debugger attached, reappears in normal execution
**Why it happens:** Breakpoints alter timing, allowing race conditions to resolve differently
**How to avoid:** Use log-based debugging for timing-critical code, analyze logs post-mortem
**Warning signs:** "Works in debugger, fails in production," non-deterministic failures

### Pitfall 3: Queue.empty() Race Condition
**What goes wrong:** Checking `queue.empty()` before `queue.get()` can still raise `queue.Empty` exception
**Why it happens:** Another thread can drain queue between empty() check and get() call
**How to avoid:** Use `get_nowait()` with try/except, or use blocking `get()` with timeout
**Warning signs:** Intermittent `queue.Empty` exceptions despite empty() check

### Pitfall 4: Asyncio Blocking Operations
**What goes wrong:** Calling blocking functions (time.sleep, requests.get) in async functions freezes event loop
**Why it happens:** Asyncio is cooperative—blocking calls prevent other coroutines from running
**How to avoid:** Use async equivalents (asyncio.sleep, aiohttp) or run blocking code in executor
**Warning signs:** WebSocket stops receiving messages, entire application freezes

### Pitfall 5: Logger Configuration in Multi-Threaded Context
**What goes wrong:** Multiple threads configuring logging simultaneously causes lost messages or duplicate handlers
**Why it happens:** logging.basicConfig() is not thread-safe for initial configuration
**How to avoid:** Configure logging once in main thread before starting daemon threads
**Warning signs:** Missing log messages, duplicate log entries, handler accumulation

### Pitfall 6: Daemon Thread Abrupt Termination
**What goes wrong:** Main thread exits before daemon threads finish cleanup, causing resource leaks
**Why it happens:** Python doesn't wait for daemon threads—they're killed when main exits
**How to avoid:** Use proper shutdown signals (Event, Queue sentinel) and join() with timeout
**Warning signs:** Incomplete logs, unclosed WebSocket connections, Excel COM objects not released

## Code Examples

Verified patterns from official sources and project codebase:

### Multi-Threaded Logging Configuration
```python
# Source: Python logging documentation + threading best practices
import logging
import sys

def setup_logging(debug: bool = False):
    """Configure logging once in main thread before starting daemons."""
    level = logging.DEBUG if debug else logging.INFO

    # File handler for DEBUG level
    file_handler = logging.FileHandler("mmg_debug.log", mode="w")
    file_handler.setLevel(logging.DEBUG)
    file_handler.setFormatter(
        logging.Formatter("%(asctime)s [%(threadName)s] %(name)s - %(message)s")
    )

    # Console handler for INFO level
    console_handler = logging.StreamHandler(sys.stdout)
    console_handler.setLevel(logging.INFO)
    console_handler.setFormatter(
        logging.Formatter("%(levelname)s: %(message)s")
    )

    # Root logger configuration
    root_logger = logging.getLogger()
    root_logger.setLevel(logging.DEBUG)
    root_logger.addHandler(file_handler)
    root_logger.addHandler(console_handler)
```

### Queue Debugging with Depth Logging
```python
# Source: Python queue documentation + debugging best practices
import logging
import queue

logger = logging.getLogger("mmg.connector")

def safe_queue_drain(q: queue.Queue, handler_func):
    """Drain queue with depth logging for debugging."""
    processed = 0
    initial_depth = q.qsize()

    logger.debug(f"[QUEUE] Starting drain, depth: {initial_depth}")

    while True:
        try:
            item = q.get_nowait()
            handler_func(item)
            processed += 1
        except queue.Empty:
            break

    logger.debug(f"[QUEUE] Drained {processed} items, remaining: {q.qsize()}")
    return processed
```

### Asyncio WebSocket with Structured Logging
```python
# Source: websockets library documentation
import asyncio
import logging
import websockets

logger = logging.getLogger("mmg.connector")

async def _receive_loop(self, uri: str):
    """WebSocket receive loop with boundary logging."""
    try:
        async with websockets.connect(uri) as ws:
            logger.info(f"[CONNECTOR] Connected to {uri}")

            async for raw in ws:
                try:
                    parsed = json.loads(raw)
                    msg_type = parsed.get("type", "UNKNOWN")
                    logger.debug(f"[CONNECTOR] Received: {msg_type}, size: {len(raw)}")

                    self.incoming_queue.put(parsed)
                    logger.debug(f"[CONNECTOR] Queue depth: {self.incoming_queue.qsize()}")

                except json.JSONDecodeError as e:
                    logger.error(f"[CONNECTOR] JSON decode failed: {e}")

    except websockets.exceptions.ConnectionClosed as e:
        logger.warning(f"[CONNECTOR] Connection closed: {e}")
    except Exception as e:
        logger.error(f"[CONNECTOR] Unexpected error: {e}", exc_info=True)
```

### xlwings COM Write with Error Handling
```python
# Source: xlwings documentation + project codebase
import logging
import xlwings as xw

logger = logging.getLogger("mmg.ui_manager")

def update_order_book(self, symbol: str, bids: list, asks: list):
    """Update Excel order book with comprehensive logging."""
    if self.sheet is None:
        logger.warning("[UI_MANAGER] Sheet not initialized, skipping update")
        return

    try:
        logger.debug(f"[UI_MANAGER] Updating {symbol}: {len(bids)} bids, {len(asks)} asks")

        self.sheet.book.app.screen_updating = False

        # Write bids
        bid_range = f"A2:C{len(bids)+1}"
        self.sheet.range(bid_range).value = bids
        logger.debug(f"[UI_MANAGER] Wrote bids to {bid_range}")

        # Write asks
        ask_range = f"E2:G{len(asks)+1}"
        self.sheet.range(ask_range).value = asks
        logger.debug(f"[UI_MANAGER] Wrote asks to {ask_range}")

    except Exception as e:
        logger.error(f"[UI_MANAGER] COM write failed: {e}", exc_info=True)
    finally:
        self.sheet.book.app.screen_updating = True
```

### Pytest Fixture for Multi-Threaded Testing
```python
# Source: pytest documentation + threading best practices
import pytest
import threading
import queue
import time

@pytest.fixture
def message_queue():
    """Provide a fresh queue for each test."""
    q = queue.Queue()
    yield q
    # Cleanup: drain queue to prevent resource leaks
    while not q.empty():
        try:
            q.get_nowait()
        except queue.Empty:
            break

@pytest.fixture
def daemon_thread():
    """Provide a daemon thread that cleans up properly."""
    threads = []

    def start_daemon(target, *args, **kwargs):
        t = threading.Thread(target=target, args=args, kwargs=kwargs, daemon=True)
        t.start()
        threads.append(t)
        return t

    yield start_daemon

    # Cleanup: wait for threads with timeout
    for t in threads:
        t.join(timeout=1.0)
        if t.is_alive():
            pytest.fail(f"Thread {t.name} did not terminate")
```

## State of the Art

| Old Approach | Current Approach | When Changed | Impact |
|--------------|------------------|--------------|--------|
| websockets 10.x | websockets 16.0 | 2024-2025 | Better asyncio integration, improved error messages |
| xlwings 0.27.x | xlwings 0.33.15 | 2023-2025 | Better COM error handling, improved thread safety docs |
| Manual thread management | threading.Event for shutdown | Python 3.8+ | Cleaner shutdown, no busy-wait loops |
| Print debugging | structured logging | Industry standard | Thread-safe, filterable, persistent logs |

**Deprecated/outdated:**
- **asyncore/asynchat:** Removed in Python 3.12, use asyncio instead
- **Thread.setDaemon():** Deprecated, use `daemon=True` in Thread constructor
- **logging.warn():** Deprecated, use `logging.warning()` instead

## Open Questions

1. **Does the polling loop actually call _poll_incoming()?**
   - What we know: `_poll_loop()` runs every 100ms in daemon thread
   - What's unclear: Whether loop is actually executing or silently failing
   - Recommendation: Add heartbeat log in `_poll_loop()` to verify execution

2. **Are WebSocket messages arriving but not being queued?**
   - What we know: `_receive_loop()` should put messages in `incoming_queue`
   - What's unclear: Whether asyncio event loop is running properly
   - Recommendation: Log queue.put() operations and verify qsize() increases

3. **Is COM write failing silently due to threading violation?**
   - What we know: xlwings requires COM operations in specific thread
   - What's unclear: Whether polling thread is properly configured for COM
   - Recommendation: Wrap all COM writes in try/except with exc_info=True logging

4. **Does ui_manager.setup_layout() complete before first write?**
   - What we know: Layout initialization must happen before writes
   - What's unclear: Whether initialization is synchronous or has race condition
   - Recommendation: Add completion flag and verify in update methods

## Validation Architecture

**Note:** `workflow.nyquist_validation` not found in `.planning/config.json`—treating as enabled (default behavior).

### Test Framework
| Property | Value |
|----------|-------|
| Framework | pytest 9.0.2 |
| Config file | none — see Wave 0 |
| Quick run command | `pytest tests/test_display_pipeline.py -x -v` |
| Full suite command | `pytest tests/ -v` |

### Phase Requirements → Test Map
| Req ID | Behavior | Test Type | Automated Command | File Exists? |
|--------|----------|-----------|-------------------|-------------|
| DISP-05 | WebSocket receives messages and queues them | unit | `pytest tests/test_connector.py::test_receive_queues_message -x` | ❌ Wave 0 |
| DISP-05 | Polling loop drains queue and calls handlers | unit | `pytest tests/test_terminal.py::test_poll_drains_queue -x` | ❌ Wave 0 |
| DISP-05 | Handlers update cached state correctly | unit | `pytest tests/test_handlers.py::test_handler_updates_cache -x` | ❌ Wave 0 |
| DISP-05 | COM writes execute without exceptions | integration | `pytest tests/test_ui_manager.py::test_com_write_succeeds -x` | ❌ Wave 0 |
| DISP-05 | End-to-end: message → cache → COM | integration | `pytest tests/test_display_pipeline.py::test_e2e_pipeline -x` | ❌ Wave 0 |

### Sampling Rate
- **Per task commit:** `pytest tests/test_display_pipeline.py -x -v` (< 30 seconds)
- **Per wave merge:** `pytest tests/ -v` (full suite)
- **Phase gate:** Full suite green before `/gsd:verify-work`

### Wave 0 Gaps
- [ ] `tests/test_connector.py` — covers WebSocket receive and queue operations
- [ ] `tests/test_terminal.py` — covers polling loop and queue draining
- [ ] `tests/test_handlers.py` — covers message handler state updates
- [ ] `tests/test_ui_manager.py` — covers COM write operations (may need mocking)
- [ ] `tests/test_display_pipeline.py` — end-to-end integration test
- [ ] `tests/conftest.py` — shared fixtures (message_queue, daemon_thread, mock_websocket)
- [ ] `pytest.ini` — configuration for test discovery and logging

## Sources

### Primary (HIGH confidence)
- xlwings documentation - Threading section: https://docs.xlwings.org/en/stable/threading.html
- Python logging documentation: https://docs.python.org/3/library/logging.html
- Python queue documentation: https://docs.python.org/3/library/queue.html
- websockets library documentation: https://websockets.readthedocs.io/
- pytest documentation: https://docs.pytest.org/

### Secondary (MEDIUM confidence)
- Project codebase: client/connector.py, excel_ui/terminal.py, excel_ui/handlers.py, excel_ui/ui_manager.py
- requirements.txt: websockets>=12.0, xlwings>=0.31.0, pytest>=7.0
- CONTEXT.md: User decisions on instrumentation strategy and hypothesis testing order

### Tertiary (LOW confidence)
- None—all findings verified against official documentation or project code

## Metadata

**Confidence breakdown:**
- Standard stack: HIGH - All versions verified against PyPI, official documentation reviewed
- Architecture: HIGH - Patterns verified in xlwings docs and Python stdlib documentation
- Pitfalls: HIGH - Based on official xlwings threading constraints and Python logging best practices
- Validation: MEDIUM - Test infrastructure needs to be created, but patterns are standard pytest

**Research date:** 2026-03-16
**Valid until:** 2026-04-16 (30 days—stable domain, mature libraries)
