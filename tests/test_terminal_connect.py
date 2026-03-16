from excel_ui.terminal import ExcelTerminal


class _DummyUI:
    def __init__(self) -> None:
        self.connected_updates = []

    def update_connection_status(self, connected, user_id, username):  # noqa: ANN001
        self.connected_updates.append((connected, user_id, username))

    def setup_layout(self, instruments):  # noqa: ANN001
        return None

    def update_order_book(self, payload):  # noqa: ANN001
        return None

    def update_portfolio(self, payload):  # noqa: ANN001
        return None

    def update_my_orders(self, payload):  # noqa: ANN001
        return None

    def update_recent_trades(self, payload):  # noqa: ANN001
        return None

    def update_game_status(self, game_state, remaining):  # noqa: ANN001
        return None

    def update_events(self, payload):  # noqa: ANN001
        return None


class _FakeAPI:
    def __init__(self) -> None:
        self.disconnected = False
        self._connected = True
        self.initial_sync_payload = None

    def disconnect(self) -> None:
        self.disconnected = True
        self._connected = False

    @property
    def is_connected(self) -> bool:
        return self._connected

    def connect(self, host, port, username):  # noqa: ANN001
        self._connected = True
        return {"user_id": 99, "username": username}

    def on_order_book_update(self, cb):  # noqa: ANN001
        return None

    def on_order_update(self, cb):  # noqa: ANN001
        return None

    def on_trade(self, cb):  # noqa: ANN001
        return None

    def on_game_event(self, cb):  # noqa: ANN001
        return None

    def on_game_result(self, cb):  # noqa: ANN001
        return None

    def on_initial_sync(self, cb):  # noqa: ANN001
        return None


class _FakeBotRunner:
    def __init__(self, api):  # noqa: ANN001
        self.api = api
        self.stopped = False

    def stop(self) -> None:
        self.stopped = True


def test_do_connect_replaces_existing_api(monkeypatch) -> None:
    terminal = ExcelTerminal()
    terminal.ui_manager = _DummyUI()
    old_api = _FakeAPI()
    terminal.api = old_api
    terminal.bot_runner = _FakeBotRunner(old_api)

    monkeypatch.setattr("excel_ui.terminal.TradingAPI", _FakeAPI)
    monkeypatch.setattr("excel_ui.terminal.BotRunner", _FakeBotRunner)

    terminal.do_connect("localhost", 8765, "Alice")
    assert old_api.disconnected is True
    assert terminal.api is not old_api
    assert isinstance(terminal.api, _FakeAPI)
    assert terminal.ui_manager.connected_updates[-1] == (True, 99, "Alice")
