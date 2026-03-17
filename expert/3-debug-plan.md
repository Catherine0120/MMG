# Debug Plan: UI 渲染滞后 / Timer 不同步

## 问题确认 (Confirmed Problem)

**已知正常的部分**:
- WebSocket 通信正常：GAME_START、TIMER_UPDATE 均能到达
- Python 内存状态正确：`self.game_state` 已切换为 RUNNING，`self.remaining_seconds` 持续更新

**实际症状**:
- Excel D3 切换到 RUNNING 有明显延迟
- 倒计时比 Admin 慢，且越来越不同步（漂移）

---

## 根本原因分析 (Root Cause)

### 架构回顾

```
Daemon thread (每 200ms):
  _poll_incoming() → 每次 put ~10 个事件到 ui_event_queue

Main thread (每 100ms):
  _consume_ui_events() → 每次最多处理 50 个事件
```

### 问题：状态快照被当成事件流处理

`_poll_incoming()` 每 200ms 把所有状态（game_status、order_book、portfolio 等）
**全部作为独立事件** put 进队列。

这意味着：
- 每 200ms → 队列增加 ~10 个事件
- 如果 Excel COM 调用慢（每次 10-30ms），处理 10 个事件需要 100-300ms
- 主线程处理速度 ≈ 生产速度，队列开始积压

**积压后的效果**：

```
t=0s:   server 发 TIMER_UPDATE(remaining=300)
        daemon 把 game_status(300) 放入队列
t=0.2s: daemon 再放 game_status(300)
t=0.4s: daemon 再放 game_status(300)
...
t=1.0s: server 发 TIMER_UPDATE(remaining=299)
        daemon 把 game_status(299) 放入队列
        但队列里还有 5 个 game_status(300) 没处理完
```

主线程按顺序处理，先把 5 个旧的 300 写入 Excel，再写 299。
**结果：Excel 显示的时间永远落后于 server，且积压越多越慢。**

---

## 修复方案：A' + D'

### 核心原则

> **Timer/Status 是状态（state），不是事件（event）。**
> 状态应该用"最新快照覆盖"，不应该逐条排队重放。
> 但改动面要小：只快照真正高频的部分，其余保持原有队列机制。

---

### 方案 A'：选择性快照（缩小改动面）

**第一批 → 改为写快照**（高频、timer 相关、核心痛点）：
- `connection_status`
- `game_status`
- `order_book`（当前可见的那本）

**第二批 → 保留队列**（较低频或事件驱动，且有 OLE 风险）：
- `my_orders`
- `portfolio`
- `recent_trades`
- `game_events`
- `bot_status`

**保留队列的一次性事件**（不可覆盖）：
- `setup_layout`
- `game_result`
- `notice`
- `refresh_input_emphasis`
- `handle_action_clicks_fallback`

**原因**：
- D3/timer 漂移是核心痛点，优先修复
- `my_orders`/`portfolio` 目前还有 OLE 风险，不要一上来全推到新机制
- 缩小改动面，降低引入新 bug 的风险

---

### 方案 D'：状态切换时加"立即刷新信号"，不直接手改 snapshot

在 `_on_game_event()` 中，当收到 GAME_START/PAUSE/RESUME/END 时，**不直接修改 `_ui_snapshot`**，而是设置一个 urgent flag：

```python
self._urgent_ui_flags["game_status"] = True
```

主线程在 `_consume_ui_events()` 开头优先检查此 flag，若为 True 则立即从 `self.game_state` / `self.remaining_seconds` 读取最新值渲染，然后清除 flag。

**好处**：
- GAME_START 后 D3 在下一个 100ms 主循环即切换
- 状态写入逻辑不分散到多个线程路径（WS 线程只写 Python 缓存 + flag，不碰 snapshot）
- 比直接手改 snapshot 更安全、更清晰

---

## 具体实现

### 改动 1：`__init__` 添加共享状态 dict 和 urgent flags

**文件**: [excel_ui/terminal.py](../excel_ui/terminal.py)

在 `self.ui_event_queue: queue.Queue = queue.Queue()` 之后添加：

```python
# Latest UI state snapshot for high-frequency state (connection, game, order book).
# Written by daemon thread, read by main thread. Atomic dict replacement under GIL.
self._ui_snapshot: dict = {}

# Urgent render flags set by WS callbacks; cleared by main thread after rendering.
# Ensures state transitions (GAME_START etc.) appear in the next 100ms cycle.
self._urgent_ui_flags: dict = {}
```

---

### 改动 2：`_poll_incoming()` — 第一批改为写快照

**文件**: [excel_ui/terminal.py](../excel_ui/terminal.py)

将 `connection_status`、`game_status`、`order_book` 从 `ui_event_queue.put(...)` 改为写入 `_ui_snapshot`。
其余事件保持原有队列逻辑不变。

```python
# --- 第一批：写快照（不走队列）---
self._ui_snapshot = {
    "connection_status": {
        "connected": self._is_connected,
        "user_id": self._user_id,
        "username": self._username,
    },
    "game_status": {
        "state": self.game_state,
        "remaining_seconds": self.remaining_seconds,
    },
    "order_books": self.order_books.copy() if self.order_books else {},
}

# --- 第二批：保留队列（my_orders, portfolio, recent_trades, game_events, bot_status）---
# ... 原有 put() 逻辑不变 ...
```

---

### 改动 3：`_consume_ui_events()` — 优先处理 urgent flag，再渲染快照

**文件**: [excel_ui/terminal.py](../excel_ui/terminal.py)

```python
def _consume_ui_events(self) -> None:
    ui_mgr = self.ui_manager
    if ui_mgr is None:
        return

    # --- D': 优先处理 urgent flags（状态切换立即生效）---
    if self._urgent_ui_flags.pop("game_status", False):
        try:
            ui_mgr.update_game_status(self.game_state, self.remaining_seconds)
        except Exception as exc:
            logger.error(f"[UI] Urgent game_status render error: {exc}", exc_info=True)

    # --- A': 渲染快照（connection, game_status, order_book）---
    snapshot = self._ui_snapshot
    if snapshot:
        try:
            cs = snapshot.get("connection_status", {})
            if cs:
                ui_mgr.update_connection_status(cs["connected"], cs["user_id"], cs["username"])

            gs = snapshot.get("game_status", {})
            if gs:
                ui_mgr.update_game_status(gs["state"], gs["remaining_seconds"])

            books = snapshot.get("order_books", {})
            if books:
                try:
                    instr = str(ui_mgr.sheet.range("B5").value or "").strip()
                except Exception:
                    instr = ""
                book = books.get(instr) or next(iter(books.values()), None)
                if book:
                    ui_mgr.update_order_book(book)
        except Exception as exc:
            logger.error(f"[UI] Snapshot render error: {exc}", exc_info=True)

    # --- 原有队列处理（my_orders, portfolio, recent_trades 等）---
    processed = 0
    while processed < 50:
        try:
            event = self.ui_event_queue.get_nowait()
        except queue.Empty:
            break
        # ... 原有 event dispatch 逻辑 ...
        processed += 1
```

---

### 改动 4：`_on_game_event()` — 设置 urgent flag（方案 D'）

**文件**: [excel_ui/terminal.py](../excel_ui/terminal.py)

在更新 `self.game_state` 之后，设置 flag（不直接修改 snapshot）：

```python
if event_type in ("GAME_START", "GAME_PAUSE", "GAME_RESUME", "GAME_END"):
    self._urgent_ui_flags["game_status"] = True
```

---

## 预期效果

| 问题 | 修复前 | 修复后 |
|------|--------|--------|
| D3 切换到 RUNNING 延迟 | 可能延迟数秒（队列积压） | 下一个 100ms 主循环即更新（urgent flag） |
| Timer 漂移 | 越来越慢，积压越多越差 | 每轮读最新快照，无积压 |
| my_orders/portfolio OLE 风险 | 存在 | 保持原有队列，不引入新风险 |
| 改动面 | — | 最小：只改 connection/game/order_book 三类 |

---

## 不需要修改的部分

- **WebSocket 回调**（除 `_on_game_event` 加 flag 外）：只更新 Python 缓存，架构正确
- **Server 端**：无需任何修改
- **my_orders / portfolio / recent_trades / game_events / bot_status**：保持原有队列机制

---

## 测试标准

- [ ] Admin 启动游戏后，Alice D3 在 200ms 内切换为 RUNNING
- [ ] Alice 倒计时与 Admin 倒计时误差 < 1 秒，且不随时间漂移
- [ ] 订单簿、持仓、我的订单等面板正常更新
- [ ] 重连后状态仍然正确
- [ ] 无新的错误日志

---

## 回滚方案

```bash
git checkout excel_ui/terminal.py
```
