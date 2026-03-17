# Roadmap: Market Making Game v1.1

**Created:** 2026-03-16
**Core Value:** Players must see real-time order book and trade updates in their Excel terminal

## Milestone: v1.1 - Display Pipeline Fix

**Goal:** Resolve P0 display synchronization bug and improve code maintainability

**Success Criteria:**
- Order book updates appear in Excel within 100ms
- All display panels (game state, my orders, trades) sync correctly
- Display pipeline fully documented and error-handled
- Zero display-related failures in manual testing

---

## Phase 1: Diagnose Display Pipeline

**Objective:** Identify root cause of display synchronization failure

**Requirements Covered:**
- DISP-05: Display pipeline verified: WebSocket → Python cache → Excel COM writes

**Deliverables:**
- Debug report identifying exact failure point in pipeline
- Test harness for reproducing display sync issue
- Instrumented code with logging at each pipeline stage

**Estimated Plans:** 2-3
- Instrument WebSocket callbacks with logging
- Verify Python cache population
- Test COM write execution and error capture

**Dependencies:** None

**Status:** Complete ✓

---

## Phase 2: Fix Display Synchronization

**Objective:** Repair broken display pipeline and restore live updates

**Requirements Covered:**
- DISP-01: Order book updates appear in Excel within 100ms
- DISP-02: Game state updates in Excel cells
- DISP-03: My Orders panel shows active orders
- DISP-04: Trades panel displays matched trades
- DISP-06: Threading model ensures COM writes on main thread
- DISP-07: Error handling captures display pipeline failures

**Deliverables:**
- Working display pipeline with all panels updating
- Error handling for COM write failures
- Threading fixes ensuring main-thread COM writes
- Manual test verification of all display panels

**Estimated Plans:** 2-3
- Fix WebSocket callback → cache flow
- Fix cache → COM write flow
- Add error handling and recovery

**Dependencies:** Phase 1 (diagnosis complete)

**Status:** Pending

---

## Phase 3: Document and Refactor

**Objective:** Improve code maintainability and prevent future display issues

**Requirements Covered:**
- QUAL-01: Threading model documented
- QUAL-02: Display pipeline has comprehensive error handling
- QUAL-03: COM write patterns documented
- QUAL-04: Critical code paths have inline comments
- QUAL-05: Debug logging added to display pipeline

**Deliverables:**
- Threading model documentation
- Display pipeline architecture doc
- Inline comments on critical paths
- Best practices guide for COM writes
- Debug logging framework

**Estimated Plans:** 2

Plans:
- [ ] 03-01-PLAN.md — Fix Phase 2 regression and complete manual testing
- [ ] 03-02-PLAN.md — Document threading model and COM write patterns
- [ ] 03-03-PLAN.md — Add inline comments and debug logging

**Dependencies:** Phase 2 (fix complete)

**Status:** Pending

---

## Phase Summary

| Phase | Focus | Requirements | Plans | Status |
|-------|-------|--------------|-------|--------|
| 1 | Diagnose | DISP-05 | 3/3 | Complete ✓ |
| 2 | Fix | DISP-01,02,03,04,06,07 | 2-3 | Pending |
| 3 | Document | QUAL-01,02,03,04,05 | 2 | Pending |

**Total:** 3 phases, 6-8 plans estimated

---

## Requirements Coverage

| Requirement | Phase | Notes |
|-------------|-------|-------|
| DISP-01 | 2 | Order book updates |
| DISP-02 | 2 | Game state updates |
| DISP-03 | 2 | My Orders panel |
| DISP-04 | 2 | Trades panel |
| DISP-05 | 1 | Pipeline verification |
| DISP-06 | 2 | Threading model fix |
| DISP-07 | 2 | Error handling |
| QUAL-01 | 3 | Threading docs |
| QUAL-02 | 3 | Error handling docs |
| QUAL-03 | 3 | COM write docs |
| QUAL-04 | 3 | Inline comments |
| QUAL-05 | 3 | Debug logging |

**Coverage:** 12/12 requirements mapped (100%)

---

## Out of Scope for v1.1

- Performance optimization (v2)
- Enhanced features (v2)
- Multi-asset support (v2)

---

*Roadmap created: 2026-03-16*
*Last updated: 2026-03-16 after initial creation*
