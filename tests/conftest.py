"""Test fixtures for display pipeline diagnostic tests."""

import asyncio
import json
import queue
import threading
from typing import Any
from unittest.mock import Mock, MagicMock

import pytest


@pytest.fixture
def mock_websocket_server():
    """Simulates WebSocket server sending messages.

    Returns a mock that can send test messages to a connector's incoming_queue.
    """
    mock_ws = Mock()
    mock_ws.messages = []

    async def send_message(msg: dict):
        """Simulate server sending a message."""
        mock_ws.messages.append(msg)
        return json.dumps(msg)

    mock_ws.send_message = send_message
    return mock_ws


@pytest.fixture
def queue_inspector():
    """Inspects queue state without blocking.

    Returns a helper that can check queue.qsize() and peek at contents.
    """
    class QueueInspector:
        def __init__(self):
            pass

        def get_size(self, q: queue.Queue) -> int:
            """Get current queue size."""
            return q.qsize()

        def peek_all(self, q: queue.Queue) -> list:
            """Non-destructively peek at all items in queue."""
            items = []
            temp_items = []
            try:
                while True:
                    item = q.get_nowait()
                    items.append(item)
                    temp_items.append(item)
            except queue.Empty:
                pass
            # Put items back
            for item in temp_items:
                q.put(item)
            return items

        def drain(self, q: queue.Queue) -> list:
            """Drain all items from queue."""
            items = []
            try:
                while True:
                    items.append(q.get_nowait())
            except queue.Empty:
                pass
            return items

    return QueueInspector()


@pytest.fixture
def mock_excel_sheet():
    """Simulates xlwings sheet object for COM write testing.

    Returns a mock sheet that tracks all range write operations.
    """
    mock_sheet = MagicMock()
    mock_sheet.write_calls = []

    def mock_range(address: str):
        """Mock range() method that returns a mock range object."""
        mock_range_obj = MagicMock()

        def mock_value_setter(self, value):
            """Track writes to this range."""
            mock_sheet.write_calls.append({
                'address': address,
                'value': value
            })

        # Allow both range.value = x and range.options(...).value = x
        mock_range_obj.value = property(lambda self: None, mock_value_setter)
        type(mock_range_obj).value = property(lambda self: None, mock_value_setter)

        # Support options() chaining
        mock_options = MagicMock()
        mock_options.value = property(lambda self: None, mock_value_setter)
        type(mock_options).value = property(lambda self: None, mock_value_setter)
        mock_range_obj.options = Mock(return_value=mock_options)

        return mock_range_obj

    mock_sheet.range = mock_range
    mock_sheet.name = "Terminal"

    # Mock API for color/formatting operations
    mock_sheet.api = MagicMock()

    # Mock __getitem__ to support sheet[address] syntax
    def mock_getitem(self, address: str):
        """Mock sheet[address] indexing that returns a mock range object."""
        return mock_range(address)

    mock_sheet.__getitem__ = mock_getitem

    return mock_sheet
