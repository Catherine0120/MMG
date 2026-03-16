"""ClientConnector: async WebSocket client running in a background daemon thread.

This is the transport layer between the user terminal (Excel main thread) and
the exchange server. It communicates with the main thread via two thread-safe
queues: outgoing_queue (main → WS) and incoming_queue (WS → main).

Usage pattern:
    connector = ClientConnector("localhost", 8765, "Alice")
    connector.start()          # launches daemon thread
    connector.send({...})      # main thread enqueues outgoing message
    msgs = connector.poll()    # main thread drains incoming messages
    connector.stop()           # clean shutdown
"""

from __future__ import annotations

import asyncio
import json
import logging
import queue
import threading
from typing import Any

from websockets.asyncio.client import connect

from common.protocol import build_message, MessageType

logger = logging.getLogger("mmg.client")


class ClientConnector:
    """WebSocket client running in a background thread."""

    def __init__(self, host: str, port: int, username: str) -> None:
        self.host = host
        self.port = port
        self.username = username

        self.user_id: int | None = None         # Assigned by server on CONNECT_ACK
        self.connected: bool = False

        # Thread-safe queues for cross-thread communication
        self.outgoing_queue: queue.Queue[str] = queue.Queue()
        self.incoming_queue: queue.Queue[dict] = queue.Queue()

        self._thread: threading.Thread | None = None
        self._loop: asyncio.AbstractEventLoop | None = None
        self._stop_event = threading.Event()

    # ------------------------------------------------------------------
    # Public interface (called from main thread)
    # ------------------------------------------------------------------

    def start(self) -> None:
        """Start the background thread with an asyncio event loop.

        Logic:
            1. Create a new daemon thread targeting _thread_entry.
            2. Start the thread.
            3. The thread creates an asyncio event loop and runs _run() in it.
        """
        if self._thread and self._thread.is_alive():
            return
        self._stop_event.clear()
        self._thread = threading.Thread(target=self._thread_entry, daemon=True, name="mmg-client-connector")
        self._thread.start()

    def stop(self) -> None:
        """Signal the background thread to shut down and wait for it.

        Logic:
            1. Set _stop_event.
            2. If the loop is running, schedule its shutdown from this thread.
            3. Join the thread with a timeout.
        """
        self._stop_event.set()
        self.connected = False
        if self._loop and self._loop.is_running():
            self._loop.call_soon_threadsafe(lambda: None)
        if self._thread and self._thread.is_alive():
            self._thread.join(timeout=2.0)

    def send(self, message: dict) -> None:
        """Enqueue a protocol message dict to be sent to the server.

        Called from the main (Excel) thread. Thread-safe.

        Args:
            message: A dict that will be JSON-serialized and sent.
        """
        self.outgoing_queue.put(json.dumps(message, ensure_ascii=False))

    def poll(self) -> list[dict]:
        """Drain all pending incoming messages from the queue.

        Called from the main (Excel) thread, typically on a timer (~200ms).
        Returns a list of parsed message dicts (may be empty).
        """
        out: list[dict] = []
        while True:
            try:
                queue_depth = self.incoming_queue.qsize()
                logger.debug(f"[CONNECTOR] Queue get: depth={queue_depth} before get")
                out.append(self.incoming_queue.get_nowait())
            except queue.Empty:
                break
        return out

    # ------------------------------------------------------------------
    # Background thread internals
    # ------------------------------------------------------------------

    def _thread_entry(self) -> None:
        """Entry point for the daemon thread.

        Logic:
            1. Create a new asyncio event loop.
            2. Set self._loop = loop.
            3. loop.run_until_complete(self._run()).
        """
        loop = asyncio.new_event_loop()
        self._loop = loop
        asyncio.set_event_loop(loop)
        try:
            loop.run_until_complete(self._run())
        finally:
            loop.close()

    async def _run(self) -> None:
        """Main async routine: connect, authenticate, then loop.

        Logic:
            1. Connect to ws://{host}:{port}.
            2. Send CONNECT message with username.
            3. Wait for CONNECT_ACK → extract user_id, set self.connected = True.
            4. Put the CONNECT_ACK into incoming_queue (for UI to display).
            5. Launch two concurrent tasks:
                a. _send_loop(): poll outgoing_queue, send to server.
                b. _receive_loop(): receive from server, put into incoming_queue.
            6. Wait until _stop_event is set or connection closes.
            7. Close websocket gracefully.
        """
        uri = f"ws://{self.host}:{self.port}"
        try:
            async with connect(uri) as ws:
                connect_msg = build_message(MessageType.CONNECT, {"username": self.username})
                await ws.send(connect_msg)
                ack_raw = await ws.recv()
                ack = json.loads(ack_raw)
                payload = ack.get("payload", {})
                if ack.get("type") != MessageType.CONNECT_ACK.value:
                    self.incoming_queue.put(
                        {
                            "type": MessageType.ERROR.value,
                            "payload": {"code": "CONNECT_FAILED", "message": "Did not receive CONNECT_ACK"},
                            "timestamp": 0.0,
                            "request_id": None,
                        }
                    )
                    return
                self.user_id = payload.get("user_id")
                self.connected = True
                self.incoming_queue.put(ack)

                send_task = asyncio.create_task(self._send_loop(ws))
                recv_task = asyncio.create_task(self._receive_loop(ws))
                done, pending = await asyncio.wait(
                    [send_task, recv_task], return_when=asyncio.FIRST_COMPLETED
                )
                for t in pending:
                    t.cancel()
                for t in done:
                    _ = t.exception() if not t.cancelled() else None
        except Exception as exc:
            self.incoming_queue.put(
                {
                    "type": MessageType.ERROR.value,
                    "payload": {"code": "CONNECTION_ERROR", "message": str(exc)},
                    "timestamp": 0.0,
                    "request_id": None,
                }
            )
        finally:
            self.connected = False

    async def _send_loop(self, ws: Any) -> None:
        """Poll outgoing_queue and send messages to the server.

        Logic:
            while not _stop_event.is_set():
                try to get from outgoing_queue (with short timeout)
                if got message: await ws.send(message)
        """
        while not self._stop_event.is_set():
            try:
                msg = self.outgoing_queue.get_nowait()
            except queue.Empty:
                await asyncio.sleep(0.05)
                continue
            await ws.send(msg)

    async def _receive_loop(self, ws: Any) -> None:
        """Receive messages from the server and enqueue for main thread.

        Logic:
            async for raw in ws:
                parsed = json.loads(raw)
                incoming_queue.put(parsed)
        """
        async for raw in ws:
            try:
                parsed = json.loads(raw)
                msg_type = parsed.get("type", "UNKNOWN")
                payload_size = len(raw) if isinstance(raw, (str, bytes)) else 0
                logger.debug(f"[CONNECTOR] Received message: type={msg_type}, size={payload_size} bytes")
                logger.info(f"[CONNECTOR] Received: {msg_type}")
            except Exception:
                parsed = {
                    "type": MessageType.ERROR.value,
                    "payload": {"code": "PARSE_ERROR", "message": "Invalid JSON from server"},
                    "timestamp": 0.0,
                    "request_id": None,
                }
            self.incoming_queue.put(parsed)
            queue_depth = self.incoming_queue.qsize()
            logger.debug(f"[CONNECTOR] Queue put: depth={queue_depth} after put")
