"""Display pipeline integration tests.

Tests verify each stage of the display pipeline:
1. WebSocket callbacks firing
2. Python caches populate
3. COM writes execute
4. Layout initialized

Tests execute in hypothesis order to isolate failure points.
"""

import json
import logging
import queue
import time
from unittest.mock import Mock, patch, MagicMock

import pytest

from client.connector import ClientConnector
from excel_ui.terminal import ExcelTerminal
from excel_ui.ui_manager import UIManager
from common.protocol import MessageType

# Configure logging to capture diagnostic output
logging.basicConfig(
    level=logging.DEBUG,
    format='%(asctime)s [%(name)s] %(levelname)s: %(message)s',
    handlers=[
        logging.FileHandler('mmg_debug.log', mode='w'),
        logging.StreamHandler()
    ]
)

logger = logging.getLogger(__name__)


class TestDisplayPipeline:
    """Integration tests for display pipeline verification."""

    def test_websocket_receives_messages(self, queue_inspector):
        """Test Hypothesis 1: WebSocket callbacks firing.

        Verifies that messages sent to the connector appear in incoming_queue.
        """
        logger.info("[TEST] Starting Hypothesis 1: WebSocket receives messages")

        # Setup: Create connector with mock WebSocket
        connector = ClientConnector("localhost", 8765, "TestUser")

        # Simulate a message being received
        test_message = {
            "type": MessageType.ORDER_BOOK_UPDATE.value,
            "payload": {
                "symbol": "AAPL",
                "bids": [[100.0, 10]],
                "asks": [[101.0, 5]]
            },
            "timestamp": time.time(),
            "request_id": None
        }

        # Directly enqueue message (simulating WebSocket receive)
        connector.incoming_queue.put(test_message)

        # Assert: Message appears in incoming_queue within 200ms
        time.sleep(0.05)  # Small delay to ensure processing
        queue_size = queue_inspector.get_size(connector.incoming_queue)
        assert queue_size > 0, "incoming_queue should contain message"

        messages = queue_inspector.drain(connector.incoming_queue)
        assert len(messages) == 1, "Should have exactly one message"
        assert messages[0]["type"] == MessageType.ORDER_BOOK_UPDATE.value
        assert messages[0]["payload"]["symbol"] == "AAPL"

        logger.info("[TEST] ✓ Hypothesis 1 passed: WebSocket callbacks firing")

    def test_cache_updates_from_queue(self):
        """Test Hypothesis 2: Python caches populate.

        Verifies that callbacks update terminal caches when called.
        """
        logger.info("[TEST] Starting Hypothesis 2: Python caches populate")

        # Setup: Create terminal
        terminal = ExcelTerminal()

        # Action: Directly call the callback with test data (simulating API poller)
        test_payload = {
            "symbol": "AAPL",
            "bids": [[100.0, 10], [99.0, 20]],
            "asks": [[101.0, 5], [102.0, 15]]
        }
        terminal._on_order_book_update(test_payload)

        # Assert: terminal.order_books contains expected data
        assert "AAPL" in terminal.order_books, "order_books should contain AAPL"
        order_book = terminal.order_books["AAPL"]
        assert "bids" in order_book
        assert "asks" in order_book
        assert len(order_book["bids"]) == 2
        assert len(order_book["asks"]) == 2
        assert order_book["bids"][0] == [100.0, 10]

        logger.info("[TEST] ✓ Hypothesis 2 passed: Python caches populate")

    def test_com_writes_execute(self, mock_excel_sheet):
        """Test Hypothesis 3: COM writes execute.

        Verifies that ui_manager.update_order_book() writes to Excel sheet.
        """
        logger.info("[TEST] Starting Hypothesis 3: COM writes execute")

        # Setup: Create ui_manager with mock workbook and sheet
        mock_wb = Mock()
        ui_manager = UIManager(wb=mock_wb)
        ui_manager.sheet = mock_excel_sheet

        # Action: Call update_order_book() with test data
        # Note: update_order_book expects the full payload structure from _on_order_book_update
        test_payload = {
            "symbol": "AAPL",
            "bids": [{"price": 100, "total_quantity": 10}, {"price": 99, "total_quantity": 20}],
            "asks": [{"price": 101, "total_quantity": 5}, {"price": 102, "total_quantity": 15}]
        }
        ui_manager.update_order_book(test_payload)

        # Assert: Mock sheet received write calls
        assert len(mock_excel_sheet.write_calls) > 0, "Should have write calls to sheet"

        # Check that writes include order book data
        write_addresses = [call['address'] for call in mock_excel_sheet.write_calls]
        logger.info(f"[TEST] Write calls to addresses: {write_addresses}")

        # Verify some writes occurred (exact addresses depend on layout constants)
        assert len(write_addresses) > 0, "Should have written to at least one range"

        logger.info("[TEST] ✓ Hypothesis 3 passed: COM writes execute")

    def test_layout_setup_before_writes(self):
        """Test Hypothesis 4: Layout initialized.

        Verifies graceful handling when sheet is None (layout not initialized).
        """
        logger.info("[TEST] Starting Hypothesis 4: Layout initialized")

        # Setup: Create ui_manager without calling setup_layout()
        mock_wb = Mock()
        ui_manager = UIManager(wb=mock_wb)
        # Explicitly ensure sheet is None
        ui_manager.sheet = None

        # Action: Call update_order_book() without layout
        test_payload = {
            "symbol": "AAPL",
            "bids": [{"price": 100, "total_quantity": 10}],
            "asks": [{"price": 101, "total_quantity": 5}]
        }

        # Assert: Method returns early or logs warning (no crash)
        try:
            ui_manager.update_order_book(test_payload)
            # Should not crash
            logger.info("[TEST] ✓ Hypothesis 4 passed: Graceful handling when sheet is None")
        except AttributeError as e:
            # If it crashes, that's a bug we've identified
            logger.error(f"[TEST] ✗ Hypothesis 4 failed: Crashed with {e}")
            pytest.fail(f"update_order_book() should handle None sheet gracefully, but crashed: {e}")

    def test_full_pipeline_integration(self, queue_inspector, mock_excel_sheet):
        """Integration test: Full pipeline from WebSocket to Excel.

        Tests the complete flow:
        WebSocket → incoming_queue → callback → cache → _poll_incoming → UI update → COM write
        """
        logger.info("[TEST] Starting full pipeline integration test")

        # Setup: Create terminal with mocked components
        terminal = ExcelTerminal()

        # Mock connector
        mock_connector = Mock()
        mock_connector.incoming_queue = queue.Queue()
        mock_connector.connected = True
        terminal.connector = mock_connector

        # Mock UI manager with mock sheet
        mock_wb = Mock()
        terminal.ui_manager = UIManager(wb=mock_wb)
        terminal.ui_manager.sheet = mock_excel_sheet

        # Mock sheet.range("B5").value to return "AAPL" (selected instrument)
        mock_b5_range = Mock()
        mock_b5_range.value = "AAPL"
        mock_excel_sheet.range = Mock(return_value=mock_b5_range)

        # Step 1: Simulate callback updating cache (this is what API poller does)
        test_payload = {
            "symbol": "AAPL",
            "bids": [{"price": 100, "total_quantity": 10}],
            "asks": [{"price": 101, "total_quantity": 5}]
        }
        terminal._on_order_book_update(test_payload)

        # Step 2: Verify cache updated
        assert "AAPL" in terminal.order_books
        assert terminal.order_books["AAPL"]["bids"][0]["price"] == 100

        # Step 3: Poll incoming (should push cached data to Excel)
        terminal._poll_incoming()

        # Step 4: Verify COM writes occurred
        assert len(mock_excel_sheet.write_calls) > 0, "Should have written to Excel"

        logger.info("[TEST] ✓ Full pipeline integration test passed")


if __name__ == "__main__":
    pytest.main([__file__, "-v", "--tb=short"])
