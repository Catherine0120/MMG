# Market Making Game (MMG)

## What This Is

A multi-user real-time trading simulation where players compete as market makers on a simulated exchange. Players submit orders via Excel UI, the Python exchange server matches orders using price-time priority, and live market data streams back to Excel terminals via WebSocket.

## Core Value

Players must see real-time order book and trade updates in their Excel terminal — without live display sync, the game is unplayable.

## Requirements

### Validated

- ✓ WebSocket communication (JSON over TCP) — v1.0
- ✓ Excel UI with xlwings COM automation — v1.0
- ✓ Python asyncio exchange server — v1.0
- ✓ VBA macros for button interactions — v1.0
- ✓ Price-time priority (FIFO) matching engine — v1.0
- ✓ Order submission and matching logic — v1.0 (48 passing tests)
- ✓ Threading model (Main/Daemon/WebSocket threads) — v1.0

### Active

- [ ] **P0 BUG**: Fix user terminal live display synchronization
  - Order book not updating after game starts
  - Game state not updating in Excel cells
  - My orders panel not refreshing
  - Trades panel not showing matched trades
  - Root cause: Display pipeline broken (WebSocket → Python cache → Excel COM writes)

- [ ] Refactor codebase for maintainability
  - Improve threading model clarity
  - Enhance error handling in display pipeline
  - Document COM write patterns

### Out of Scope

- Multi-asset trading — single asset sufficient for v1
- Historical data replay — focus on live game
- Advanced order types — limit orders sufficient
- Web-based UI — Excel is the platform

## Context

**Current State:**
- Core game mechanics working: orders submit, match, and execute correctly
- 48 passing tests confirm matching engine logic
- VBA buttons functional for user interactions
- Critical bug blocking gameplay: display pipeline not syncing

**Technical Environment:**
- Python 3.x with asyncio for exchange server
- Excel with xlwings for COM automation
- WebSocket protocol for real-time communication
- Threading: Main (Excel COM), Daemon (polling), Daemon (WebSocket/asyncio)

**Known Issue (P0):**
Display pipeline broken between WebSocket callbacks and Excel COM writes. Orders successfully reach server and match, but Excel cells don't update. Four hypotheses documented:
1. WebSocket callbacks not firing
2. Python caches empty despite callbacks
3. COM write failures (silent or exception)
4. Layout not initialized before writes

## Constraints

- **Platform**: Excel + Python — game designed for Excel UI, cannot change platform
- **Threading**: COM writes must happen on main thread — xlwings limitation
- **Real-time**: Sub-second latency required — players need immediate feedback
- **Compatibility**: Windows-only — xlwings COM automation requires Windows

## Key Decisions

| Decision | Rationale | Outcome |
|----------|-----------|---------|
| WebSocket over HTTP polling | Real-time updates require push, not pull | ✓ Good — low latency achieved |
| xlwings for Excel integration | Mature library with COM automation support | ⚠️ Revisit — threading constraints causing display issues |
| Price-time priority matching | Standard exchange algorithm, well-tested | ✓ Good — 48 tests passing |
| Cache-then-poll display model | WebSocket callbacks cache, polling thread writes to Excel | ⚠️ Revisit — pipeline broken, needs debugging |

---
*Last updated: 2026-03-16 after GSD initialization*
