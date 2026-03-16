"""Test script to verify message flow from server to client."""

import logging
import time
from client.api import TradingAPI

# Enable debug logging
logging.basicConfig(
    level=logging.DEBUG,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
)

def test_connection():
    """Test basic connection and message reception."""
    api = TradingAPI()

    # Track received messages
    received_messages = []

    def on_initial_sync(payload):
        print(f"\n[CALLBACK] INITIAL_SYNC received:")
        print(f"  game_state: {payload.get('game_state')}")
        print(f"  remaining_seconds: {payload.get('remaining_seconds')}")
        print(f"  order_books: {list(payload.get('order_books', {}).keys())}")
        received_messages.append(('INITIAL_SYNC', payload))

    def on_game_event(payload):
        print(f"\n[CALLBACK] GAME_EVENT received:")
        print(f"  event_type: {payload.get('event_type')}")
        print(f"  game_state: {payload.get('game_state')}")
        print(f"  remaining_seconds: {payload.get('remaining_seconds')}")
        received_messages.append(('GAME_EVENT', payload))

    def on_order_book_update(payload):
        print(f"\n[CALLBACK] ORDER_BOOK_UPDATE received: {payload.get('symbol')}")
        received_messages.append(('ORDER_BOOK_UPDATE', payload))

    def on_portfolio_update(payload):
        print(f"\n[CALLBACK] PORTFOLIO_UPDATE received: {payload}")
        received_messages.append(('PORTFOLIO_UPDATE', payload))

    try:
        # Register callbacks BEFORE connecting
        api.on_initial_sync(on_initial_sync)
        api.on_game_event(on_game_event)
        api.on_order_book_update(on_order_book_update)
        api.on_portfolio_update(on_portfolio_update)

        print("Connecting to server...")
        result = api.connect("localhost", 8765, "TestUser")
        print(f"Connected: {result}")

        # Wait for initial sync
        print("\nWaiting for messages (10 seconds)...")
        time.sleep(10)

        print(f"\n\nTotal messages received: {len(received_messages)}")
        for msg_type, payload in received_messages:
            print(f"  - {msg_type}")

        if not received_messages:
            print("\nWARNING: No messages received! Check if:")
            print("  1. Server is running")
            print("  2. Callbacks are registered correctly")
            print("  3. Messages are being routed properly")

    except Exception as e:
        print(f"Error: {e}")
        import traceback
        traceback.print_exc()
    finally:
        api.disconnect()
        print("\nDisconnected")

if __name__ == "__main__":
    test_connection()
