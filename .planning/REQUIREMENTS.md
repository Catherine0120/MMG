# Requirements: Market Making Game (MMG)

**Defined:** 2026-03-16
**Core Value:** Players must see real-time order book and trade updates in their Excel terminal

## v1 Requirements

Requirements for fixing P0 bug and ensuring game playability.

### Display Synchronization (P0 - Critical)

- [x] **DISP-01**: Order book updates appear in Excel within 100ms of server state change
- [x] **DISP-02**: Game state (time, round, status) updates in Excel cells
- [x] **DISP-03**: My Orders panel shows all active orders for current player
- [x] **DISP-04**: Trades panel displays matched trades with correct details
- [x] **DISP-05**: Display pipeline verified: WebSocket → Python cache → Excel COM writes
- [x] **DISP-06**: Threading model ensures COM writes happen on main thread
- [x] **DISP-07**: Error handling captures and logs display pipeline failures

### Core Game Mechanics (Validated - Already Working)

- [x] **CORE-01**: Exchange server accepts WebSocket connections from multiple clients
- [x] **CORE-02**: Players can submit limit orders via Excel UI
- [x] **CORE-03**: Matching engine executes price-time priority (FIFO) algorithm
- [x] **CORE-04**: Orders match correctly across all test scenarios (48 passing tests)
- [x] **CORE-05**: VBA buttons trigger order submission actions
- [x] **CORE-06**: WebSocket protocol handles JSON message exchange
- [x] **CORE-07**: Server maintains order book state correctly

### Code Quality (Refactoring)

- [ ] **QUAL-01**: Threading model documented with clear responsibilities per thread
- [ ] **QUAL-02**: Display pipeline code has comprehensive error handling
- [ ] **QUAL-03**: COM write patterns documented with best practices
- [ ] **QUAL-04**: Critical code paths have inline comments explaining threading constraints
- [ ] **QUAL-05**: Debug logging added to display pipeline for troubleshooting

## v2 Requirements

Deferred to future releases after P0 bug resolved.

### Performance Optimization

- **PERF-01**: Reduce display latency below 50ms
- **PERF-02**: Optimize polling frequency for battery efficiency
- **PERF-03**: Batch COM writes to reduce thread synchronization overhead

### Enhanced Features

- **FEAT-01**: Support multiple asset types
- **FEAT-02**: Add market orders (currently limit-only)
- **FEAT-03**: Historical trade replay functionality
- **FEAT-04**: Player statistics dashboard

## Out of Scope

| Feature | Reason |
|---------|--------|
| Web-based UI | Excel is the platform, xlwings integration is core |
| Cross-platform support | xlwings COM requires Windows |
| Real-time charting | Focus on order book, not visualization |
| Advanced order types (stop-loss, iceberg) | Limit orders sufficient for v1 |
| Multi-game server | Single game instance sufficient |

## Traceability

Populated during roadmap creation.

| Requirement | Phase | Status |
|-------------|-------|--------|
| DISP-01 | TBD | Complete |
| DISP-02 | TBD | Complete |
| DISP-03 | TBD | Complete |
| DISP-04 | TBD | Complete |
| DISP-05 | TBD | Complete |
| DISP-06 | TBD | Complete |
| DISP-07 | TBD | Complete |
| QUAL-01 | TBD | Pending |
| QUAL-02 | TBD | Pending |
| QUAL-03 | TBD | Pending |
| QUAL-04 | TBD | Pending |
| QUAL-05 | TBD | Pending |

**Coverage:**
- v1 requirements: 12 total (7 display, 5 quality)
- Validated requirements: 7 (core mechanics)
- Mapped to phases: 0 (awaiting roadmap)
- Unmapped: 12 ⚠️

---
*Requirements defined: 2026-03-16*
*Last updated: 2026-03-16 after initial definition*
