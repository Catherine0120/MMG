# External Integrations & Dependencies

## Network Integrations

### WebSocket Protocol

**Purpose**: Real-time bidirectional communication between exchange server and clients

**Implementation**: `websockets` library (>= 12.0)

**Server Side** (`exchange/server.py`):
```python
from websockets.asyncio.server import serve

async def start(self) -> None:
    async with serve(
        self._handle_connection,
        self.config.host,
        self.config.port,
        max_size=WS_MAX_MESSAGE_SIZE,
        ping_interval=WS_PING_INTERVAL,
        ping_timeout=WS_PING_TIMEOUT,
    ) as server:
        await server.serve_forever()
```

**Client Side** (`client/connector.py`):
```python
from websockets.asyncio.client import connect

async def _run(self) -> None:
    uri = f"ws://{self.host}:{self.port}"
    async with connect(uri) as ws:
        await self._send_connect(ws)
        await asyncio.gather(
            self._send_loop(ws),
            self._receive_loop(ws),
        )
```

**Configuration** (`common/config.py`):
- Default host: `localhost`
- Default port: `8765`
- Max message size: 1 MB
- Ping interval: 30 seconds
- Ping timeout: 10 seconds

**Protocol**: Custom JSON message envelope
- File: `common/protocol.py`
- Format: `{"type": "<MessageType>", "payload": {...}, "timestamp": <float>, "request_id": "<str|null>"}`
- 26 message types (CONNECT, SUBMIT_ORDER, ORDER_ACK, TRADE, etc.)

**Connection Model**:
- Multiple WebSocket connections per user supported
- Enables bot + terminal simultaneous connections
- Connection tracking: `self.connections: dict[int, list[Any]]` in `exchange/server.py`

**Security**: None implemented
- No authentication beyond username
- No encryption (ws:// not wss://)
- No rate limiting
- Designed for local/trusted network only

## Desktop Application Integration

### Microsoft Excel (via xlwings)

**Purpose**: Trading terminal user interface

**Library**: xlwings >= 0.31.0

**Integration Points**:

1. **Workbook Creation** (`excel_ui/terminal.py`):
```python
import xlwings as xw

def launch(self, username: str) -> None:
    self.app = xw.App(visible=True)
    self.wb = self.app.books.add()
    # Setup layout, inject VBA, save as .xlsm
```

2. **UI Rendering** (`excel_ui/ui_manager.py`):
- Dynamic sheet layout based on instruments
- Real-time data updates (order book, portfolio, trades)
- Button creation with VBA macro injection
- Cell formatting and styling

3. **Button Interaction Mechanism**:
   - **Old approach**: xlwings RunPython callbacks (unreliable)
   - **Current approach**: VBA command queue

   VBA writes JSON command files:
   ```vba
   ' In Excel VBA
   Sub OnConnectClick()
       Dim cmdPath As String
       cmdPath = ThisWorkbook.Path & "\__mmg_cmds\cmd_" & Format(Now, "yyyymmddhhnnss") & ".json"
       Open cmdPath For Output As #1
       Print #1, "{""action"": ""CONNECT""}"
       Close #1
   End Sub
   ```

   Python polling loop reads commands:
   ```python
   # In excel_ui/terminal.py
   def _poll_cmd_queue(self) -> None:
       cmd_dir = Path(self._workbook_path).parent / "__mmg_cmds"
       for cmd_file in cmd_dir.glob("cmd_*.json"):
           with open(cmd_file, "r") as f:
               cmd = json.load(f)
           self._execute_command(cmd)
           cmd_file.unlink()
   ```

4. **Data Flow**:
   - WebSocket callbacks update cached state (thread-safe)
   - Polling thread (200ms interval) pushes updates to Excel
   - All Excel COM calls on single thread (xlwings requirement)

5. **File Format**:
   - Saves as `.xlsm` (Excel Macro-Enabled Workbook)
   - Format constant: `52` (xlOpenXMLWorkbookMacroEnabled)
   - Saved to: `<workbook_dir>/MMG_Terminal_<username>.xlsm`

**Limitations**:
- Windows/macOS only (COM/AppleScript)
- Requires Excel installation
- Single-threaded COM access
- Performance limited by Excel rendering speed

## File System Integration

### Configuration Files

**Game Configuration** (`examples/game_config.json`):
```json
{
  "instruments": [
    {"symbol": "STOCK_A", "fair_value": 100, "description": "Tech Company"},
    {"symbol": "STOCK_B", "fair_value": 50, "description": "Energy Company"}
  ],
  "game_duration_seconds": 300,
  "initial_capital": 100000,
  "position_limit": 100,
  "order_size_limit": 50,
  "tick_size": 1,
  "lot_size": 1,
  "anonymous_orderbook": true,
  "min_price": 1,
  "max_price": 999999,
  "admin_username": "ADMIN",
  "host": "localhost",
  "port": 8765
}
```

**Loading** (`common/models.py`):
```python
@classmethod
def from_json(cls, path: str | Path) -> MarketConfig:
    with open(path, "r", encoding="utf-8") as f:
        data = json.load(f)
    return cls.from_dict(data)
```

**Usage**:
```bash
python scripts/start_exchange.py --config examples/game_config.json
```

### Bot Scripts

**In-Process Python Bots** (`client/bot_runner.py`):
```python
def run_python_inprocess(self, script_path: str) -> None:
    # Dynamic module loading
    spec = importlib.util.spec_from_file_location("user_bot", script_path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)

    # Call run(api) if exists
    if hasattr(module, "run"):
        module.run(self.api)
```

**Subprocess Bots**:
```python
def run_subprocess(self, executable_path: str, *args: str) -> None:
    self._process = subprocess.Popen(
        [executable_path, *args],
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        text=True,
    )
```

**Bot API** (`client/api.py`):
- Bots receive `TradingAPI` instance
- Methods: `submit_limit_order()`, `submit_market_order()`, `cancel_order()`, `get_portfolio()`
- Callbacks: `on_order_update()`, `on_trade()`, `on_order_book_update()`

**Example Bot** (`scripts/demo_bot.py`):
```python
def run(api: TradingAPI) -> None:
    api.on_order_book_update(lambda symbol, book: handle_book_update(api, symbol, book))
    while not api.is_game_finished():
        time.sleep(1)
```

### Command Queue Files

**Location**: `<workbook_dir>/__mmg_cmds/`

**Format**: `cmd_<timestamp>.json`

**Example Commands**:
```json
{"action": "CONNECT"}
{"action": "SUBMIT_ORDER", "symbol": "STOCK_A", "side": "BUY", "order_type": "LIMIT", "price": 100, "quantity": 10}
{"action": "CANCEL_ALL"}
{"action": "START_BOT", "script_path": "C:/bots/my_bot.py"}
```

**Lifecycle**:
1. VBA writes command file
2. Python polling loop detects file
3. Reads JSON, executes action
4. Deletes file

## Data Storage

### In-Memory Only

**No Persistent Storage**:
- All state held in memory (order books, positions, trade history)
- No database integration
- No file-based persistence
- State lost on server restart

**State Components** (`exchange/server.py`):
```python
self.markets: dict[str, Market]  # Order books per instrument
self.user_manager: UserManager    # User accounts, positions
self.event_logger: EventLogger    # Trade history (in-memory list)
self.game_controller: GameController  # Game state, timer
```

**Trade History** (`exchange/event_logger.py`):
```python
class EventLogger:
    def __init__(self) -> None:
        self.trades: list[dict] = []  # Unbounded list
        self.events: list[dict] = []
```

**Implications**:
- Fast performance (no I/O)
- No audit trail after shutdown
- Limited by available RAM
- Suitable for short-lived games only

## External Services

### None

**No Cloud Services**:
- No AWS, Azure, GCP integration
- No external APIs
- No market data feeds
- No authentication services
- No monitoring/observability platforms

**No Third-Party Services**:
- No payment processing
- No email/SMS notifications
- No analytics platforms
- No CDN or static hosting

## Operating System Integration

### Process Management

**Subprocess Execution** (`client/bot_runner.py`):
- Launches bot processes via `subprocess.Popen`
- Captures stdout/stderr
- Supports .exe and .py executables
- Graceful termination with timeout

### Threading

**Thread Types**:
1. Main thread: Excel COM operations
2. Daemon threads: WebSocket, polling, bot execution
3. Thread synchronization: `threading.Event`, `queue.Queue`

**Platform Considerations**:
- Windows: Full Excel COM support
- macOS: Excel via AppleScript (limited)
- Linux: No Excel support (terminal/bot clients only)

## Network Topology

### Local Network Architecture

```
┌─────────────────────────────────────────────────────────┐
│                    Exchange Server                       │
│                 (exchange/server.py)                     │
│                  ws://localhost:8765                     │
└────────────┬────────────────────────────────────────────┘
             │
             ├─────────────┬─────────────┬─────────────┐
             │             │             │             │
        ┌────▼────┐   ┌────▼────┐   ┌────▼────┐   ┌────▼────┐
        │ Excel   │   │ Excel   │   │ Admin   │   │ Bot     │
        │Terminal │   │Terminal │   │ Client  │   │ Client  │
        │ (User1) │   │ (User2) │   │ (ADMIN) │   │ (User1) │
        └─────────┘   └─────────┘   └─────────┘   └─────────┘
```

**Connection Properties**:
- Single server, multiple clients
- Each user can have multiple connections (terminal + bot)
- No load balancing or clustering
- No failover or redundancy

### Firewall & Security

**Default Configuration**:
- Binds to `localhost` (127.0.0.1)
- Not accessible from external networks
- No TLS/SSL encryption
- No authentication beyond username string

**Production Considerations** (if deployed):
- Change host to `0.0.0.0` for network access
- Add firewall rules for port 8765
- Implement proper authentication
- Add TLS for encrypted connections
- Consider rate limiting and DDoS protection

## Dependency Management

### Python Package Dependencies

**Direct Dependencies** (`requirements.txt`):
```
websockets>=12.0      # WebSocket protocol
xlwings>=0.31.0       # Excel integration
sortedcontainers>=2.4 # Order book data structure
pytest>=7.0           # Testing
```

**Transitive Dependencies**:
- websockets: None (pure Python)
- xlwings: pywin32 (Windows), appscript (macOS)
- sortedcontainers: None (pure Python)
- pytest: pluggy, iniconfig, packaging

**Installation**:
```bash
pip install -r requirements.txt
```

**Version Constraints**:
- Minimum versions specified (>=)
- No upper bounds (may break with major updates)
- No lock file (requirements.txt only)

### System Dependencies

**Windows**:
- Python 3.12/3.13
- Microsoft Excel (any recent version)
- pywin32 (installed with xlwings)

**macOS**:
- Python 3.12/3.13
- Microsoft Excel
- appscript (installed with xlwings)

**Linux**:
- Python 3.12/3.13
- No Excel support (server/bot clients only)

## Integration Testing

**Test Coverage** (`tests/`):
- `test_integration.py` - End-to-end order flow
- `test_protocol.py` - Message serialization
- `test_server_protocol_sync.py` - Client-server communication
- `test_terminal_connect.py` - Terminal connection flow

**No External Service Mocking**:
- All tests use real in-memory components
- No network mocking (tests use actual WebSocket connections)
- No Excel mocking (terminal tests may require Excel)

## Deployment Model

### Local Development

**Typical Setup**:
1. Start exchange server: `python scripts/start_exchange.py`
2. Start Excel terminals: `python scripts/start_terminal.py`
3. Start admin client: `python scripts/start_admin.py`
4. All processes on same machine

### Multi-Machine Deployment

**Configuration Changes Required**:
1. Update `host` in `game_config.json` to server IP
2. Ensure port 8765 accessible across network
3. Update client connection parameters

**Limitations**:
- No service discovery
- No load balancing
- No horizontal scaling
- Single point of failure

### No Container/Cloud Support

**Missing**:
- No Dockerfile
- No docker-compose.yml
- No Kubernetes manifests
- No cloud deployment scripts
- No CI/CD configuration

## Summary

**Integration Complexity**: Low
- Minimal external dependencies
- No cloud services or external APIs
- Self-contained local application
- Simple deployment model

**Key Integration Points**:
1. WebSocket (network communication)
2. Excel/COM (UI)
3. File system (config, bots, command queue)

**Suitable For**:
- Educational/training environments
- Local trading simulations
- Classroom demonstrations
- Algorithm development and testing

**Not Suitable For**:
- Production trading systems
- Internet-facing deployments
- High-frequency trading
- Regulatory compliance requirements
