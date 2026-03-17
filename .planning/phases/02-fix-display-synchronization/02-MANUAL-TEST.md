# Manual Test Document: Display Synchronization Fix

**Phase:** 02 - Fix Display Synchronization
**Plan:** 02-PLAN.md
**Date:** 2026-03-16
**Requirements:** DISP-01, DISP-02, DISP-03, DISP-04, DISP-06, DISP-07

## Overview

This document provides step-by-step manual testing procedures to verify that the COM threading fix resolves all display synchronization issues. Manual testing is required because unit tests with mocks cannot capture COM threading problems.

## Prerequisites

- [ ] Python environment with xlwings and pythoncom installed
- [ ] Excel installed and accessible
- [ ] Exchange server can be launched
- [ ] Terminal workbook available
- [ ] Code changes from Phase 2 Plan 2 applied

## Test Environment Setup

### 1. Launch Exchange Server

```bash
cd "D:\Desktop\Catherine\6 Princeton University\Quant Lab\MMG"
python scripts/start_exchange.py --config examples/game_config.json
```

**Expected output:**
- Server starts on default port (check console for port number)
- No errors in console

**If port 8765 is already in use:**
```bash
# Find and kill the existing process
netstat -ano | findstr :8765
taskkill /PID <PID> /F
```

### 2. Launch Terminal

```bash
cd "D:\Desktop\Catherine\6 Princeton University\Quant Lab\MMG"
python scripts/start_terminal.py --user Alice
```

**Note:** You can use any username (e.g., Alice, Bob, Trader1). Optional: `--host localhost --port 8765` if using non-default settings.

**Expected output:**
- Excel opens with MMG terminal workbook
- Console shows: `[POLL] COM initialized on polling thread`
- Console shows: `[POLL] Thread-local xlwings objects created successfully`
- Console shows: `[POLL] Startup self-test PASSED: COM write succeeded in X.XXXs`
- No `RPC_E_WRONG_THREAD` errors in console

**CRITICAL:** If startup self-test fails, STOP. The fix did not work.

## Test Cases

### Test Case 1: Order Book Updates (DISP-01)

**Requirement:** Order book updates appear in Excel within 100ms

**Steps:**
1. Verify terminal is connected to exchange (connection status shows "CONNECTED")
2. Observe the Order Book panel in Excel
3. Submit a limit order using the terminal interface
4. Measure time from order submission to order book update

**Expected Results:**
- [ ] Order appears in order book panel immediately (< 100ms perceived delay)
- [ ] Order book shows correct price level
- [ ] Order book shows correct quantity
- [ ] Console shows: `[POLL] Writing order book update` (from Phase 1 instrumentation)
- [ ] No `RPC_E_WRONG_THREAD` errors in console

**Pass Criteria:** Order book updates within 100ms with no COM errors

---

### Test Case 2: Game State Panel Updates (DISP-02)

**Requirement:** Game state panel updates correctly

**Steps:**
1. Verify terminal is connected to exchange
2. Observe the Game State panel in Excel
3. Wait for game state changes (round transitions, time updates, etc.)
4. Verify panel reflects current game state

**Expected Results:**
- [ ] Game state panel shows current round number
- [ ] Game state panel shows current time/phase
- [ ] Game state panel updates when state changes
- [ ] Console shows: `[POLL] Writing game state update` (from Phase 1 instrumentation)
- [ ] No `RPC_E_WRONG_THREAD` errors in console

**Pass Criteria:** Game state panel accurately reflects current state with no COM errors

---

### Test Case 3: My Orders Panel (DISP-03)

**Requirement:** My Orders panel shows active orders

**Steps:**
1. Verify terminal is connected to exchange
2. Submit multiple limit orders (buy and sell at different prices)
3. Observe the My Orders panel in Excel
4. Cancel one order
5. Verify panel updates to reflect cancellation

**Expected Results:**
- [ ] All submitted orders appear in My Orders panel
- [ ] Orders show correct side (BUY/SELL)
- [ ] Orders show correct price and quantity
- [ ] Cancelled order is removed from panel or marked as cancelled
- [ ] Console shows: `[POLL] Writing my orders update` (from Phase 1 instrumentation)
- [ ] No `RPC_E_WRONG_THREAD` errors in console

**Pass Criteria:** My Orders panel accurately shows all active orders with no COM errors

---

### Test Case 4: Trades Panel (DISP-04)

**Requirement:** Trades panel displays matched trades

**Steps:**
1. Verify terminal is connected to exchange
2. Submit a marketable order (e.g., buy at price higher than best ask)
3. Wait for trade execution
4. Observe the Trades panel in Excel

**Expected Results:**
- [ ] Executed trade appears in Trades panel
- [ ] Trade shows correct side (BUY/SELL)
- [ ] Trade shows correct price and quantity
- [ ] Trade shows correct timestamp
- [ ] Console shows: `[POLL] Writing trade update` (from Phase 1 instrumentation)
- [ ] No `RPC_E_WRONG_THREAD` errors in console

**Pass Criteria:** Trades panel displays all executed trades with no COM errors

---

### Test Case 5: Startup Self-Test (DISP-06)

**Requirement:** Startup self-test verifies first COM write succeeds within 1 second

**Steps:**
1. Close terminal if running
2. Launch terminal: `python scripts/start_terminal.py`
3. Observe console output during startup

**Expected Results:**
- [ ] Console shows: `[POLL] COM initialized on polling thread`
- [ ] Console shows: `[POLL] Thread-local xlwings objects created successfully`
- [ ] Console shows: `[POLL] Running startup self-test: attempting first COM write`
- [ ] Console shows: `[POLL] Startup self-test PASSED: COM write succeeded in X.XXXs` where X.XXX < 1.0
- [ ] No critical errors in console
- [ ] Terminal continues to run normally

**Pass Criteria:** Self-test passes in < 1 second with no errors

---

### Test Case 6: Fatal Error Propagation (DISP-07)

**Requirement:** Fatal COM errors propagate instead of being silently caught

**Steps:**
1. This test verifies error handling behavior
2. Review console logs from previous test cases
3. Verify no `RPC_E_WRONG_THREAD` errors occurred

**Expected Results:**
- [ ] No `RPC_E_WRONG_THREAD` errors in any test case
- [ ] If COM errors occur, they are logged as CRITICAL and cause visible failure
- [ ] No silent fallback to wrong-thread objects

**Pass Criteria:** No COM threading errors occur; if they do, they are fatal and visible

---

## Regression Testing

### Test Case 7: Connection Status Updates

**Steps:**
1. Launch terminal
2. Observe connection status in Excel
3. Stop exchange server
4. Observe connection status changes to "DISCONNECTED"
5. Restart exchange server
6. Observe connection status changes back to "CONNECTED"

**Expected Results:**
- [ ] Connection status updates correctly
- [ ] No COM errors during status changes

---

### Test Case 8: Bot Status Panel

**Steps:**
1. Launch terminal with bot enabled
2. Observe bot status panel in Excel
3. Start/stop bot using terminal controls
4. Verify panel updates reflect bot state

**Expected Results:**
- [ ] Bot status panel shows correct state (running/stopped)
- [ ] Bot log messages appear in panel
- [ ] No COM errors during bot operations

---

## Performance Verification

### Test Case 9: Update Latency

**Requirement:** Order book updates within 100ms (DISP-01)

**Steps:**
1. Submit 10 orders in rapid succession
2. Observe order book updates in Excel
3. Check console timestamps for `[POLL] Writing order book update` messages

**Expected Results:**
- [ ] All orders appear in order book
- [ ] Updates feel instantaneous (< 100ms perceived delay)
- [ ] No lag or freezing in Excel UI

**Pass Criteria:** All updates complete within 100ms

---

## Failure Scenarios

### Scenario 1: COM Initialization Failure

**Simulated by:** (Cannot easily simulate - would require pythoncom unavailable)

**Expected Behavior:**
- Terminal fails to start
- Console shows: `[POLL] pythoncom not available - cannot initialize COM`
- Process exits with error

---

### Scenario 2: Thread-Local Object Creation Failure

**Simulated by:** (Cannot easily simulate - would require xlwings failure)

**Expected Behavior:**
- Terminal fails to start
- Console shows: `[POLL] Failed to create thread-local xlwings objects: [error]`
- Process exits with error

---

### Scenario 3: Self-Test Failure

**Simulated by:** (Cannot easily simulate - would require COM write failure)

**Expected Behavior:**
- Terminal fails to start
- Console shows: `[POLL] Startup self-test FAILED: First COM write failed: [error]`
- Process exits with error

---

## Test Results Summary

**Date Tested:** _______________
**Tested By:** _______________
**Environment:** _______________

| Test Case | Status | Notes |
|-----------|--------|-------|
| TC1: Order Book Updates | ☐ PASS ☐ FAIL | |
| TC2: Game State Panel | ☐ PASS ☐ FAIL | |
| TC3: My Orders Panel | ☐ PASS ☐ FAIL | |
| TC4: Trades Panel | ☐ PASS ☐ FAIL | |
| TC5: Startup Self-Test | ☐ PASS ☐ FAIL | |
| TC6: Fatal Error Propagation | ☐ PASS ☐ FAIL | |
| TC7: Connection Status | ☐ PASS ☐ FAIL | |
| TC8: Bot Status Panel | ☐ PASS ☐ FAIL | |
| TC9: Update Latency | ☐ PASS ☐ FAIL | |

**Overall Result:** ☐ ALL TESTS PASSED ☐ FAILURES DETECTED

**Issues Found:**
-
-
-

**Notes:**
-
-
-

---

## Verification Checklist

After completing all test cases, verify:

- [ ] All display panels update correctly (order book, game state, my orders, trades)
- [ ] No `RPC_E_WRONG_THREAD` errors in console logs
- [ ] Startup self-test passes in < 1 second
- [ ] Updates appear within 100ms (no perceived lag)
- [ ] Fatal errors propagate visibly (no silent failures)
- [ ] All requirements satisfied: DISP-01, DISP-02, DISP-03, DISP-04, DISP-06, DISP-07

**If all items checked:** Phase 2 Plan 2 implementation is verified and ready for production.

**If any items unchecked:** Document issues and return to implementation phase.
