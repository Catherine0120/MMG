"""GameController: game lifecycle state machine and timer.

State machine:
    WAITING ──start──→ RUNNING ──pause──→ PAUSED
                         │                  │
                         │ resume ←─────────┘
                         │
                         ├──stop──→ SETTLING → FINISHED
                         └──timer──→ SETTLING → FINISHED

The controller owns the countdown timer (async task) and invokes callbacks
when the game ends so the ExchangeServer can trigger settlement.
"""

from __future__ import annotations

import asyncio
import time
from typing import Callable, Awaitable

from common.enums import GameState
from common.models import MarketConfig


class GameController:
    """Manages game lifecycle, state transitions, and countdown timer."""

    def __init__(
        self,
        config: MarketConfig,
        on_game_end: Callable[[], Awaitable[None]],
        on_timer_tick: Callable[[float], Awaitable[None]],
    ) -> None:
        """
        Args:
            config: Game configuration (duration, etc.).
            on_game_end: Async callback invoked when time expires or admin stops.
                The ExchangeServer uses this to trigger settlement.
            on_timer_tick: Async callback invoked every second with remaining_seconds.
                The ExchangeServer uses this to broadcast timer updates.
        """
        self.config = config
        self.state = GameState.WAITING
        self._on_game_end = on_game_end
        self._on_timer_tick = on_timer_tick

        self._start_time: float | None = None
        self._elapsed_before_pause: float = 0.0
        self._pause_time: float | None = None
        self._timer_task: asyncio.Task | None = None

    # ------------------------------------------------------------------
    # State transitions
    # ------------------------------------------------------------------

    async def start_game(self) -> None:
        """Transition WAITING → RUNNING. Start the countdown timer.

        Logic:
            1. Verify state == WAITING.
            2. Set state = RUNNING, record _start_time.
            3. Launch _timer_loop as an asyncio.Task.
        """
        if self.state != GameState.WAITING:
            raise RuntimeError(f"Cannot start from state {self.state.value}")
        self.state = GameState.RUNNING
        self._start_time = time.time()
        self._elapsed_before_pause = 0.0
        self._pause_time = None
        if self._timer_task is None or self._timer_task.done():
            self._timer_task = asyncio.create_task(self._timer_loop())

    async def pause_game(self) -> None:
        """Transition RUNNING → PAUSED. Freeze the timer.

        Logic:
            1. Verify state == RUNNING.
            2. Set state = PAUSED.
            3. Record _pause_time, accumulate elapsed into _elapsed_before_pause.
            4. Cancel the timer task.
        """
        if self.state != GameState.RUNNING:
            raise RuntimeError(f"Cannot pause from state {self.state.value}")
        now = time.time()
        if self._start_time is not None:
            self._elapsed_before_pause += now - self._start_time
        self._pause_time = now
        self.state = GameState.PAUSED
        if self._timer_task and not self._timer_task.done():
            self._timer_task.cancel()
            try:
                await self._timer_task
            except asyncio.CancelledError:
                pass

    async def resume_game(self) -> None:
        """Transition PAUSED → RUNNING. Resume the timer.

        Logic:
            1. Verify state == PAUSED.
            2. Set state = RUNNING, adjust _start_time to account for paused duration.
            3. Re-launch _timer_loop.
        """
        if self.state != GameState.PAUSED:
            raise RuntimeError(f"Cannot resume from state {self.state.value}")
        self.state = GameState.RUNNING
        self._pause_time = None
        self._start_time = time.time()
        if self._timer_task is None or self._timer_task.done():
            self._timer_task = asyncio.create_task(self._timer_loop())

    async def stop_game(self) -> None:
        """Force end from any active state → SETTLING.

        Logic:
            1. Verify state in (RUNNING, PAUSED).
            2. Cancel timer task if running.
            3. Set state = SETTLING.
            4. Await _on_game_end() callback.
            5. Set state = FINISHED.
        """
        if self.state in (GameState.SETTLING, GameState.FINISHED):
            return
        if self.state not in (GameState.RUNNING, GameState.PAUSED):
            raise RuntimeError(f"Cannot stop from state {self.state.value}")
        if self._timer_task and not self._timer_task.done():
            self._timer_task.cancel()
            try:
                await self._timer_task
            except asyncio.CancelledError:
                pass
        self.state = GameState.SETTLING
        await self._on_game_end()
        self.state = GameState.FINISHED

    # ------------------------------------------------------------------
    # Timer
    # ------------------------------------------------------------------

    @property
    def remaining_seconds(self) -> float:
        """Seconds remaining in the game.

        Logic:
            If RUNNING: duration - (now - _start_time + _elapsed_before_pause)
            If PAUSED: duration - _elapsed_before_pause
            If WAITING: full duration
            If SETTLING/FINISHED: 0
        """
        if self.state in (GameState.SETTLING, GameState.FINISHED):
            return 0.0
        if self.state == GameState.WAITING:
            return float(self.config.game_duration_seconds)
        if self.state == GameState.PAUSED:
            return max(0.0, float(self.config.game_duration_seconds) - self._elapsed_before_pause)
        if self._start_time is None:
            return float(self.config.game_duration_seconds)
        elapsed = self._elapsed_before_pause + (time.time() - self._start_time)
        return max(0.0, float(self.config.game_duration_seconds) - elapsed)

    async def _timer_loop(self) -> None:
        """Background coroutine: every 1 second, broadcast remaining time.
        When remaining <= 0, trigger game end.

        Logic:
            while remaining_seconds > 0:
                await on_timer_tick(remaining_seconds)
                await asyncio.sleep(1.0)
            if state == RUNNING:
                await stop_game()
        """
        try:
            while self.state == GameState.RUNNING:
                remaining = self.remaining_seconds
                await self._on_timer_tick(remaining)
                if remaining <= 0:
                    break
                await asyncio.sleep(1.0)
            if self.state == GameState.RUNNING and self.remaining_seconds <= 0:
                await self.stop_game()
        except asyncio.CancelledError:
            raise
