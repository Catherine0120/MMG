import asyncio

from common.enums import GameState
from common.models import InstrumentConfig, MarketConfig
from exchange.game_controller import GameController


def test_game_controller_state_flow() -> None:
    ended = {"count": 0}
    ticks: list[float] = []

    async def on_end() -> None:
        ended["count"] += 1

    async def on_tick(remaining: float) -> None:
        ticks.append(remaining)

    config = MarketConfig(
        instruments=[InstrumentConfig(symbol="STOCK_A", fair_value=100)],
        game_duration_seconds=5,
    )
    gc = GameController(config=config, on_game_end=on_end, on_timer_tick=on_tick)

    async def _run() -> None:
        await gc.start_game()
        assert gc.state == GameState.RUNNING
        await gc.pause_game()
        assert gc.state == GameState.PAUSED
        await gc.resume_game()
        assert gc.state == GameState.RUNNING
        await gc.stop_game()
        assert gc.state == GameState.FINISHED

    asyncio.run(_run())
    assert ended["count"] == 1
