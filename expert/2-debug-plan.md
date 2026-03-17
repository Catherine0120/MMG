# Debug Plan: Alice Terminal UI Not Updating in Real-Time

## 问题总结 (Problem Summary)

**现象 (Symptom):**
- Alice终端连接后，游戏状态单元格D3显示"WAITING"
- Admin启动游戏后，Alice收到TIMER_UPDATE事件，Python内存中`self.remaining_seconds`正确更新
- 但Excel UI的D3仍显示"WAITING"而非"RUNNING"
- 关闭Excel重新连接后，D3正确显示"RUNNING"，时间正常运行

**根本原因 (Root Cause - CONFIRMED):**
通过完整代码审查（terminal.py lines 103-180, 262-356, 358-446, 681-743），确认：

1. **架构正确**: 队列架构已正确实现
   - WebSocket回调只更新Python缓存（不直接操作Excel COM）
   - `_poll_incoming()`在daemon线程每100ms将缓存状态入队
   - `_consume_ui_events()`在主线程每100ms消费队列并执行Excel COM操作
   - 主事件循环正常运行（lines 103-180）

2. **实际Bug定位**: `_on_game_event()`方法（lines 681-708）存在逻辑缺陷
   - **Lines 694-701**: 只为特定事件类型更新`self.game_state`：
     ```python
     if event_type == "GAME_START":
         self.game_state = "RUNNING"
     elif event_type == "GAME_PAUSE":
         self.game_state = "PAUSED"
     elif event_type == "GAME_RESUME":
         self.game_state = "RUNNING"
     elif event_type == "GAME_END":
         self.game_state = "ENDED"
     ```
   - **问题**: TIMER_UPDATE事件不在此列表中，因此`self.game_state`保持"WAITING"不变
   - **Lines 706-708**: TIMER_UPDATE事件只更新`remaining_seconds`，不更新`game_state`
   - **对比**: `_on_initial_sync()`（line 734）直接从payload提取`game_state`：
     ```python
     self.game_state = payload.get("game_state", self.game_state)
     ```
   - **结论**: TIMER_UPDATE的payload很可能包含当前`game_state`，但代码未提取

---

## 修复方案 (Fix Solutions)

### 方案 1: 直接提取game_state（推荐 ⭐⭐⭐）

**适用场景**: 最直接的修复，假设TIMER_UPDATE的payload包含`game_state`字段

**技术路径**:
修改`_on_game_event()`方法，在处理特定事件类型之前，先从payload提取`game_state`（如果存在）

**代码修改** ([terminal.py:681-708](excel_ui/terminal.py#L681-L708)):

在line 693（`event_type = payload.get("event_type", "")`）之前插入以下代码：

```python
# ===== FIX: Extract game_state from payload if present =====
if "game_state" in payload:
    self.game_state = payload.get("game_state", self.game_state)
    logger.info(f"[TERMINAL] Extracted game_state from payload: {self.game_state}")
# ============================================================
```

**完整修改后的方法**:
```python
def _on_game_event(self, payload: dict) -> None:
    # Cache only.
    import logging
    logger = logging.getLogger("mmg.terminal")
    logger.info(f"[TERMINAL] _on_game_event called: {payload}")

    self.game_events.insert(0, payload)
    self.game_events = self.game_events[:20]

    # ===== FIX: Extract game_state from payload if present =====
    if "game_state" in payload:
        self.game_state = payload.get("game_state", self.game_state)
        logger.info(f"[TERMINAL] Extracted game_state from payload: {self.game_state}")
    # ============================================================

    # Update game_state based on event_type (for backwards compatibility)
    event_type = payload.get("event_type", "")
    logger.info(f"[TERMINAL] event_type={event_type}, current game_state={self.game_state}")

    if event_type == "GAME_START":
        self.game_state = "RUNNING"
    elif event_type == "GAME_PAUSE":
        self.game_state = "PAUSED"
    elif event_type == "GAME_RESUME":
        self.game_state = "RUNNING"
    elif event_type == "GAME_END":
        self.game_state = "ENDED"

    logger.info(f"[TERMINAL] Updated game_state to: {self.game_state}")

    # Update remaining_seconds if provided
    if "remaining_seconds" in payload:
        self.remaining_seconds = float(payload.get("remaining_seconds", self.remaining_seconds))
        logger.info(f"[TERMINAL] Updated remaining_seconds to: {self.remaining_seconds}")
```

**优点**:
- 直接解决问题，与`_on_initial_sync()`逻辑一致
- 保留现有的事件类型处理逻辑（向后兼容）
- 无需修改服务器端代码
- 风险低，只添加了提取逻辑
- 修改量小（仅5行代码）

**缺点**:
- 假设payload包含`game_state`字段（需要验证）
- 如果payload不包含该字段，此修复无效

**验证方法**:
修改后运行测试，在日志中查找：
```
[TERMINAL] Extracted game_state from payload: RUNNING
```
如果看到此日志，说明payload确实包含`game_state`，修复成功。

---

### 方案 2: 为TIMER_UPDATE添加显式处理（备选方案 ⭐⭐）

**适用场景**: 如果方案1验证后发现payload不包含`game_state`字段

**技术路径**:
在事件类型判断中添加TIMER_UPDATE分支，根据游戏是否在运行推断状态

**代码修改** ([terminal.py:694-701](excel_ui/terminal.py#L694-L701)):

在line 701后添加：

```python
elif event_type == "TIMER_UPDATE":
    # If receiving timer updates, game must be running
    if self.game_state == "WAITING":
        self.game_state = "RUNNING"
        logger.info(f"[TERMINAL] TIMER_UPDATE received while WAITING, switching to RUNNING")
```

**优点**:
- 不依赖payload包含`game_state`字段
- 逻辑清晰：收到TIMER_UPDATE说明游戏正在运行

**缺点**:
- 推断逻辑可能不完整（如果游戏暂停时仍发送TIMER_UPDATE）
- 不如方案1通用
- 只处理WAITING→RUNNING转换，不处理其他状态转换

---

### 方案 3: 验证payload内容（诊断方案 ⭐）

**适用场景**: 如果不确定TIMER_UPDATE的payload结构

**技术路径**:
先添加详细日志，确认payload到底包含哪些字段

**代码修改** ([terminal.py:687](excel_ui/terminal.py#L687)):

在line 687后添加：

```python
logger.info(f"[TERMINAL] Payload keys: {list(payload.keys())}")
logger.info(f"[TERMINAL] Payload game_state field: {payload.get('game_state', 'NOT_PRESENT')}")
```

**执行步骤**:
1. 添加日志
2. 运行测试
3. 查看TIMER_UPDATE事件的完整payload结构
4. 根据结果选择方案1或方案2

---

## 决策标准 (Decision Criteria)

| 方案 | 实施难度 | 风险 | 修复效果 | 代码改动量 | 推荐优先级 |
|------|---------|------|---------|-----------|-----------|
| 1: 直接提取game_state | 低 | 低 | 高（如果payload包含字段） | 5行 | ⭐⭐⭐ 首选 |
| 2: 显式处理TIMER_UPDATE | 低 | 中 | 中（推断逻辑） | 5行 | ⭐⭐ 备选 |
| 3: 验证payload内容 | 低 | 无 | 诊断用 | 2行 | ⭐ 如果不确定payload结构 |

**建议执行顺序**:
1. **首选**: 直接执行方案1，因为它与`_on_initial_sync()`的逻辑一致，最可能成功
2. **如果方案1无效**: 执行方案3验证payload结构，然后根据结果选择方案2或其他修复
3. **最保险**: 先执行方案3确认payload结构，再执行方案1或2

---

## 技术细节 (Technical Details)

### 为什么重连后能正常显示？

当Alice重新连接时，会触发`_on_initial_sync()`回调（[terminal.py:718-743](excel_ui/terminal.py#L718-L743)）：

```python
def _on_initial_sync(self, payload: dict) -> None:
    # ...
    self.game_state = payload.get("game_state", self.game_state)  # Line 734
    self.remaining_seconds = float(payload.get("remaining_seconds", self.remaining_seconds))
    # ...
```

这个方法直接从payload提取`game_state`，所以能正确显示"RUNNING"。

### 为什么实时更新失败？

当游戏运行时，服务器发送TIMER_UPDATE事件，`_on_game_event()`被调用：

```python
def _on_game_event(self, payload: dict) -> None:
    # ...
    event_type = payload.get("event_type", "")

    if event_type == "GAME_START":
        self.game_state = "RUNNING"
    # ... 其他事件类型 ...
    # TIMER_UPDATE不在列表中，self.game_state保持"WAITING"

    if "remaining_seconds" in payload:
        self.remaining_seconds = float(payload.get("remaining_seconds", ...))
        # 只更新了remaining_seconds，没有更新game_state
```

结果：`self.remaining_seconds`更新了，但`self.game_state`仍是"WAITING"。

### UI更新机制

1. `_poll_incoming()`每100ms将当前状态入队：
   ```python
   self.ui_event_queue.put({
       "type": "game_status",
       "state": self.game_state,  # 这里是"WAITING"
       "remaining_seconds": self.remaining_seconds  # 这里是最新值
   })
   ```

2. `_consume_ui_events()`消费队列并调用`ui_mgr.update_game_status()`

3. Excel D3单元格被写入"WAITING"（因为`self.game_state`未更新）

---

## 下一步 (Next Steps)

**推荐执行路径**:
1. 执行方案1（直接提取game_state）
2. 运行测试验证修复效果
3. 如果D3正确更新为"RUNNING"，修复完成
4. 如果仍未更新，执行方案3诊断payload结构，再调整修复策略

**需要用户确认**:
- 是否直接执行方案1？
- 还是先执行方案3验证payload结构？
- 或者需要我创建expert/2-todo.md详细操作计划？



---
# 选择方案3=>方案1/2：

# Debug执行计划 (Execution Plan)

## 执行策略
采用"方案3→方案1/2"保险路径：先诊断payload结构，再根据结果选择修复方案

---

## 阶段1: 诊断payload结构（方案3）

### 目标
确认TIMER_UPDATE事件的payload是否包含`game_state`字段

### 操作步骤

#### 步骤1.1: 添加诊断日志
- **文件**: [excel_ui/terminal.py](../excel_ui/terminal.py)
- **位置**: `_on_game_event()`方法，line 687后
- **修改内容**: 添加2行日志代码
  ```python
  logger.info(f"[TERMINAL] Payload keys: {list(payload.keys())}")
  logger.info(f"[TERMINAL] Payload game_state field: {payload.get('game_state', 'NOT_PRESENT')}")
  ```

#### 步骤1.2: 测试并收集日志
- **操作**:
  1. 启动server
  2. 启动admin pad
  3. 启动Alice pad
  4. Admin输入Start启动游戏
  5. 观察Alice终端日志输出
- **预期输出**:
  ```
  [TERMINAL] Payload keys: ['event_type', 'message', 'remaining_seconds', ...]
  [TERMINAL] Payload game_state field: RUNNING 或 NOT_PRESENT
  ```

#### 步骤1.3: 分析结果
- **如果看到**: `Payload game_state field: RUNNING` → 执行阶段2（方案1）
- **如果看到**: `Payload game_state field: NOT_PRESENT` → 执行阶段3（方案2）

---

## 阶段2: 执行方案1（如果payload包含game_state）

### 目标
从payload直接提取`game_state`字段

### 操作步骤

#### 步骤2.1: 修改代码
- **文件**: [excel_ui/terminal.py](../excel_ui/terminal.py)
- **位置**: `_on_game_event()`方法，line 693之前
- **修改内容**: 插入5行代码
  ```python
  # ===== FIX: Extract game_state from payload if present =====
  if "game_state" in payload:
      self.game_state = payload.get("game_state", self.game_state)
      logger.info(f"[TERMINAL] Extracted game_state from payload: {self.game_state}")
  # ============================================================
  ```

#### 步骤2.2: 验证修复
- **操作**: 重复步骤1.2的测试流程
- **预期结果**:
  1. 日志显示: `[TERMINAL] Extracted game_state from payload: RUNNING`
  2. Alice的D3单元格实时从"WAITING"切换到"RUNNING"
  3. 时间正常倒计时

#### 步骤2.3: 清理诊断日志（可选）
- **操作**: 删除步骤1.1添加的2行诊断日志
- **原因**: 诊断完成后可以清理，保持代码简洁

---

## 阶段3: 执行方案2（如果payload不包含game_state）

### 目标
为TIMER_UPDATE事件添加显式状态推断逻辑

### 操作步骤

#### 步骤3.1: 修改代码
- **文件**: [excel_ui/terminal.py](../excel_ui/terminal.py)
- **位置**: `_on_game_event()`方法，line 701后（`elif event_type == "GAME_END"`之后）
- **修改内容**: 添加TIMER_UPDATE分支
  ```python
  elif event_type == "TIMER_UPDATE":
      # If receiving timer updates, game must be running
      if self.game_state == "WAITING":
          self.game_state = "RUNNING"
          logger.info(f"[TERMINAL] TIMER_UPDATE received while WAITING, switching to RUNNING")
  ```

#### 步骤3.2: 验证修复
- **操作**: 重复步骤1.2的测试流程
- **预期结果**:
  1. 日志显示: `[TERMINAL] TIMER_UPDATE received while WAITING, switching to RUNNING`
  2. Alice的D3单元格实时从"WAITING"切换到"RUNNING"
  3. 时间正常倒计时

#### 步骤3.3: 清理诊断日志（可选）
- **操作**: 删除步骤1.1添加的2行诊断日志

---

## 执行记录

所有操作细节和测试结果将记录在 [expert/2-implementation_log.md](./2-implementation_log.md)

---

## 回滚方案

如果修复失败或引入新问题：

### Git回滚
```bash
git checkout excel_ui/terminal.py
```

### 手动回滚
删除所有添加的代码行，恢复原始状态

---

## 成功标准

- [ ] Alice终端连接后，Admin启动游戏时，D3单元格实时从"WAITING"切换到"RUNNING"
- [ ] 时间正常倒计时
- [ ] 无新的错误日志
- [ ] 重连后仍能正常显示状态（回归测试）
