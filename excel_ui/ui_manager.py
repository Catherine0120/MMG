"""UIManager: all Excel cell read/write operations for the trading terminal.

Responsible for:
    - Initial layout setup (headers, formatting, buttons, dropdowns)
    - Batch-updating cells with new data (order book, portfolio, etc.)
    - Reading user input from cells (order entry fields)

Button implementation (VBA-based):
    Shape buttons are bound to VBA macros embedded in the workbook itself
    (not to xlwings RunPython callbacks). The VBA macros write JSON command
    files to the __mmg_cmds/ directory, which the terminal polling loop picks
    up and executes. This approach is reliable on all Excel versions as long
    as macros are enabled -- no xlwings add-in required.

All writes use range-based batch operations and screen_updating toggling
to minimize flickering and maintain Excel responsiveness.
"""

from __future__ import annotations

import logging
import time
from typing import Any

from common.config import ORDER_BOOK_DISPLAY_LEVELS, RECENT_TRADES_DISPLAY

logger = logging.getLogger("mmg.ui")

# Color palette (soft, high-contrast in Excel)
COLOR_HEADER = (217, 225, 242)
COLOR_INPUT = (242, 242, 242)
COLOR_DISPLAY = (226, 239, 218)
COLOR_ACTION_PRIMARY = (46, 134, 193)
COLOR_ACTION_GO = (0, 176, 80)
COLOR_ACTION_STOP = (192, 0, 0)
COLOR_NOTE = (255, 242, 204)

# VBA macro names (must match the names in _GENERATE_VBA_CODE below)
VBA_MACRO_CONNECT = "MMG_Connect"
VBA_MACRO_SUBMIT_ORDER = "MMG_SubmitOrder"
VBA_MACRO_CANCEL_ALL = "MMG_CancelAll"
VBA_MACRO_CANCEL_ORDER = "MMG_CancelOrder"
VBA_MACRO_START_BOT = "MMG_StartBot"
VBA_MACRO_STOP_BOT = "MMG_StopBot"

# VBA module name injected into the workbook
VBA_MODULE_NAME = "MMGMacros"

# Command queue sub-directory (relative to workbook location)
CMD_SUBDIR = "__mmg_cmds"

# ======================================================================
# Cell region constants (row, col are 1-indexed to match Excel)
# ======================================================================

# Connection panel
CONN_SERVER_CELL = "B1"
CONN_PORT_CELL = "D1"
CONN_USERNAME_CELL = "B2"
CONN_STATUS_CELL = "D2"
CONN_USERID_CELL = "F2"
GAME_STATE_CELL = "D3"
TIMER_CELL = "F3"

# Instrument selector
INSTRUMENT_CELL = "B5"
NOTICE_CELL = "A4"

# Order book region (rows 7-22)
BOOK_HEADER_ROW = 7
BOOK_START_ROW = 8
BOOK_END_ROW = 8 + ORDER_BOOK_DISPLAY_LEVELS - 1

# Order entry region (rows 24-27)
ENTRY_SIDE_CELL = "B24"
ENTRY_TYPE_CELL = "D24"
ENTRY_SYMBOL_CELL = "B25"
ENTRY_PRICE_CELL = "D25"
ENTRY_QTY_CELL = "F25"

# My open orders (rows 29-40)
ORDERS_HEADER_ROW = 29
ORDERS_START_ROW = 30
ORDERS_END_ROW = 40

# My trade history (rows 42-52)
TRADES_HEADER_ROW = 42
TRADES_START_ROW = 43
TRADES_END_ROW = 52

# Portfolio panel (column J-M, rows 1-15)
PORT_CASH_CELL = "K1"
PORT_AVAIL_CASH_CELL = "K2"
PORT_POS_START_ROW = 4          # J4:M4 onwards
PORT_REALIZED_PNL_CELL = "K10"
PORT_UNREALIZED_PNL_CELL = "K11"
PORT_TOTAL_PNL_CELL = "K12"

# Bot panel (column J-M, rows 17-25)
BOT_SCRIPT_CELL = "K17"
BOT_STATUS_CELL = "K19"
BOT_LOG_START_ROW = 21

# Game events / news (column J-M, rows 27-35)
EVENTS_START_ROW = 28
EVENTS_END_ROW = 40

# Recent global trades (column O-R, rows 1-20)
GLOBAL_TRADES_HEADER_ROW = 1
GLOBAL_TRADES_START_ROW = 2

INPUT_CELLS = [
    CONN_SERVER_CELL,
    CONN_PORT_CELL,
    CONN_USERNAME_CELL,
    INSTRUMENT_CELL,
    ENTRY_SIDE_CELL,
    ENTRY_TYPE_CELL,
    ENTRY_SYMBOL_CELL,
    ENTRY_PRICE_CELL,
    ENTRY_QTY_CELL,
    BOT_SCRIPT_CELL,
]


def _generate_vba_code(cmd_dir: str | None = None) -> str:
    """Return the full VBA macro source code to inject into the workbook.

    The VBA macros write JSON command files to the command queue directory.
    The Python terminal polling loop reads those files and executes the actions.

    The command directory path is embedded as an absolute constant (CMD_DIR)
    so VBA works correctly even if the workbook has not been saved yet
    (i.e. even when ThisWorkbook.Path is empty).

    Args:
        cmd_dir: Absolute path to the command queue directory.
                 Defaults to <project_root>/__mmg_cmds if not specified.

    Returns:
        VBA source code as a single string (Windows line endings).
    """
    import pathlib as _pl
    if cmd_dir is None:
        _root = _pl.Path(__file__).resolve().parent.parent
        cmd_dir = str(_root / CMD_SUBDIR)
    # Escape any double-quotes in the path (defensive; Windows paths can't
    # actually contain " but guards against edge cases).
    cmd_dir_vba = cmd_dir.replace('"', '""')
    return (
        "Option Explicit\r\n"
        f"Private Const CMD_DIR As String = \"{cmd_dir_vba}\"\r\n"
        "\r\n"
        "' === Button Handlers ===\r\n"
        "\r\n"
        "Sub MMG_Connect()\r\n"
        "    Dim ws As Worksheet\r\n"
        "    Set ws = ThisWorkbook.Sheets(\"Trading\")\r\n"
        "    Dim server As String, port As String, username As String\r\n"
        "    server = Trim(CStr(ws.Range(\"B1\").Value))\r\n"
        "    port = Trim(CStr(ws.Range(\"D1\").Value))\r\n"
        "    username = Trim(CStr(ws.Range(\"B2\").Value))\r\n"
        "    If username = \"\" Then\r\n"
        "        MsgBox \"Username is required.\", vbExclamation, \"MMG\"\r\n"
        "        Exit Sub\r\n"
        "    End If\r\n"
        "    Call MMG_WriteCommand(\"connect\", \"{\"\"host\"\":\"\"\" & server & \"\"\",\"\"port\"\":\" & port & \",\"\"username\"\":\"\"\" & username & \"\"\"}\")\r\n"
        "End Sub\r\n"
        "\r\n"
        "Sub MMG_SubmitOrder()\r\n"
        "    Dim ws As Worksheet\r\n"
        "    Set ws = ThisWorkbook.Sheets(\"Trading\")\r\n"
        "    Dim side As String, otype As String, symbol As String\r\n"
        "    Dim priceVal As String, qtyVal As String, priceJson As String\r\n"
        "    side = Trim(CStr(ws.Range(\"B24\").Value))\r\n"
        "    otype = Trim(CStr(ws.Range(\"D24\").Value))\r\n"
        "    symbol = Trim(CStr(ws.Range(\"B25\").Value))\r\n"
        "    priceVal = Trim(CStr(ws.Range(\"D25\").Value))\r\n"
        "    qtyVal = Trim(CStr(ws.Range(\"F25\").Value))\r\n"
        "    If symbol = \"\" Then\r\n"
        "        MsgBox \"Symbol is required.\", vbExclamation, \"MMG\"\r\n"
        "        Exit Sub\r\n"
        "    End If\r\n"
        "    If qtyVal = \"\" Or Not IsNumeric(qtyVal) Then\r\n"
        "        MsgBox \"Quantity must be a positive integer.\", vbExclamation, \"MMG\"\r\n"
        "        Exit Sub\r\n"
        "    End If\r\n"
        "    If UCase(otype) = \"LIMIT\" And (priceVal = \"\" Or Not IsNumeric(priceVal)) Then\r\n"
        "        MsgBox \"LIMIT order requires a numeric Price.\", vbExclamation, \"MMG\"\r\n"
        "        Exit Sub\r\n"
        "    End If\r\n"
        "    If UCase(otype) = \"MARKET\" Then\r\n"
        "        priceJson = \"null\"\r\n"
        "    Else\r\n"
        "        priceJson = priceVal\r\n"
        "    End If\r\n"
        "    Call MMG_WriteCommand(\"submit_order\", \"{\"\"symbol\"\":\"\"\" & symbol & \"\"\",\"\"side\"\":\"\"\" & UCase(side) & \"\"\",\"\"order_type\"\":\"\"\" & UCase(otype) & \"\"\",\"\"price\"\":\" & priceJson & \",\"\"quantity\"\":\" & qtyVal & \"}\")\r\n"
        "End Sub\r\n"
        "\r\n"
        "Sub MMG_CancelAll()\r\n"
        "    Dim ws As Worksheet\r\n"
        "    Set ws = ThisWorkbook.Sheets(\"Trading\")\r\n"
        "    Dim symbol As String\r\n"
        "    symbol = Trim(CStr(ws.Range(\"B25\").Value))\r\n"
        "    Call MMG_WriteCommand(\"cancel_all\", \"{\"\"symbol\"\":\"\"\" & symbol & \"\"\"}\")\r\n"
        "End Sub\r\n"
        "\r\n"
        "Sub MMG_CancelOrder()\r\n"
        "    ' Reads order_id from the shape name: MMG_CANCEL_<order_id>\r\n"
        "    ' Const and Dim must come before any executable statements in VBA.\r\n"
        "    Const PREFIX As String = \"MMG_CANCEL_\"\r\n"
        "    Dim shpName As String\r\n"
        "    Dim orderId As String\r\n"
        "    On Error Resume Next\r\n"
        "    shpName = Application.Caller\r\n"
        "    On Error GoTo 0\r\n"
        "    If shpName = \"\" Then Exit Sub\r\n"
        "    If Left(shpName, Len(PREFIX)) <> PREFIX Then Exit Sub\r\n"
        "    orderId = Mid(shpName, Len(PREFIX) + 1)\r\n"
        "    If Not IsNumeric(orderId) Then Exit Sub\r\n"
        "    Call MMG_WriteCommand(\"cancel_order\", \"{\"\"order_id\"\":\" & orderId & \"}\")\r\n"
        "End Sub\r\n"
        "\r\n"
        "Sub MMG_StartBot()\r\n"
        "    Dim ws As Worksheet\r\n"
        "    Set ws = ThisWorkbook.Sheets(\"Trading\")\r\n"
        "    Dim scriptPath As String\r\n"
        "    scriptPath = Trim(CStr(ws.Range(\"K17\").Value))\r\n"
        "    If scriptPath = \"\" Then\r\n"
        "        MsgBox \"Enter bot script path in K17 first.\", vbExclamation, \"MMG\"\r\n"
        "        Exit Sub\r\n"
        "    End If\r\n"
        "    ' Escape backslashes for JSON\r\n"
        "    Dim escapedPath As String\r\n"
        "    escapedPath = Replace(scriptPath, \"\\\\\", \"\\\\\\\\\")\r\n"
        "    Call MMG_WriteCommand(\"start_bot\", \"{\"\"script_path\"\":\"\"\" & escapedPath & \"\"\"}\")\r\n"
        "End Sub\r\n"
        "\r\n"
        "Sub MMG_StopBot()\r\n"
        "    Call MMG_WriteCommand(\"stop_bot\", \"{}\")\r\n"
        "End Sub\r\n"
        "\r\n"
        "' === Command Queue Writer ===\r\n"
        "\r\n"
        "Sub MMG_WriteCommand(cmd As String, params As String)\r\n"
        "    ' Top-level handler catches ALL errors (Dir, MkDir, Open, etc.).\r\n"
        "    ' CMD_DIR is an absolute path baked in at injection time -- works even\r\n"
        "    ' when the workbook has not been saved to disk yet.\r\n"
        "    On Error GoTo HandleError\r\n"
        "    Dim cmdDir As String\r\n"
        "    cmdDir = CMD_DIR\r\n"
        "    ' Create command directory if it does not exist\r\n"
        "    If Dir(cmdDir, vbDirectory) = \"\" Then\r\n"
        "        MkDir cmdDir\r\n"
        "    End If\r\n"
        "    ' Unique filename: yyyymmddHHmmss_NNNN\r\n"
        "    Dim ts As String\r\n"
        "    ts = Format(Now, \"yyyymmddHHmmss\") & \"_\" & Format(CLng(Timer * 1000) Mod 10000, \"0000\")\r\n"
        "    Dim fh As Integer\r\n"
        "    fh = FreeFile\r\n"
        "    Dim cmdFile As String\r\n"
        "    cmdFile = cmdDir & Application.PathSeparator & \"cmd_\" & ts & \".json\"\r\n"
        "    Open cmdFile For Output As #fh\r\n"
        "    Print #fh, \"{\"\"cmd\"\":\"\"\" & cmd & \"\"\",\"\"params\"\":\" & params & \"}\"\r\n"
        "    Close #fh\r\n"
        "    Exit Sub\r\n"
        "HandleError:\r\n"
        "    On Error Resume Next\r\n"
        "    Close #fh\r\n"
        "    On Error GoTo 0\r\n"
        "    MsgBox \"MMG button error (\" & Err.Number & \"): \" & Err.Description & vbCrLf & \"Directory: \" & cmdDir, vbCritical, \"MMG\"\r\n"
        "End Sub\r\n"
    )


class UIManager:
    """Manages all Excel cell operations for the trading terminal."""

    def __init__(self, wb: Any, cmd_subdir: str = CMD_SUBDIR) -> None:
        """
        Args:
            wb:         xlwings.Book instance.
            cmd_subdir: Command queue directory name relative to the workbook.
                        Use a per-user name (e.g. "__mmg_cmds_Alice") so that
                        multiple simultaneous terminals don't share a queue.
        """
        self.wb = wb
        self.sheet: Any = None
        self.cmd_subdir: str = cmd_subdir
        self.vba_ready: bool = False
        self._last_action_cell: str = ""
        self._last_action_ts: float = 0.0

    # ------------------------------------------------------------------
    # Layout setup
    # ------------------------------------------------------------------

    def setup_layout(self, instruments: list[str]) -> None:
        """Create the initial sheet layout: headers, formatting, buttons, dropdowns.

        Logic:
            1. Get or create "Trading" sheet.
            2. Write all section headers and labels.
            3. Format cells (bold, number formats, column widths, colors).
            4. Inject VBA module into the workbook (VBA-based button mechanism).
            5. Add shape buttons each bound to a VBA macro by name.
            6. Add data validation dropdowns (Side, Type, Symbol).
            7. Set thick black module borders.
            8. Set default values in input cells.
        """
        if "Trading" in [s.name for s in self.wb.sheets]:
            self.sheet = self.wb.sheets["Trading"]
        else:
            self.sheet = self.wb.sheets.add("Trading")

        s = self.sheet
        s.clear()
        try:
            s.api.Application.ActiveWindow.DisplayGridlines = False
        except Exception:
            logger.debug("Could not disable gridlines.")

        # Column widths
        for col, width in [("A", 14), ("B", 14), ("C", 12), ("D", 14), ("E", 12), ("F", 14), ("G", 14)]:
            s.range(f"{col}:{col}").column_width = width
        for col, width in [
            ("H", 14), ("I", 3), ("J", 14), ("K", 15), ("L", 13),
            ("M", 15), ("N", 3), ("O", 16), ("P", 12), ("Q", 10), ("R", 11), ("S", 11),
        ]:
            s.range(f"{col}:{col}").column_width = width

        # Button rows: 50% taller than default (~15 pt) for better visual weight.
        # Must be set BEFORE shape buttons are created so shapes adopt the taller height.
        _BTN_ROW_HEIGHT = 22   # ≈ 15 * 1.5, rounded to whole point
        for btn_row in [3, 18, 26]:
            try:
                s.api.Rows(btn_row).RowHeight = _BTN_ROW_HEIGHT
            except Exception:
                logger.debug("Could not set row height for row %d", btn_row)

        # Labels
        s["A1"].value = "Server:"
        s["C1"].value = "Port:"
        s["A2"].value = "Username:"
        s["C2"].value = "Status:"
        s["E2"].value = "User ID:"
        s["C3"].value = "Game:"
        s["E3"].value = "Timer:"
        s[CONN_STATUS_CELL].value = "Disconnected"
        s[GAME_STATE_CELL].value = "WAITING"
        s[TIMER_CELL].value = "--:--"
        s[NOTICE_CELL].value = "Ready. Fill host/port/username then click CONNECT."
        s["A5"].value = "Instrument:"
        s[INSTRUMENT_CELL].value = instruments[0] if instruments else ""
        s["A7"].value = "Bid Qty"
        s["B7"].value = "Bid Px"
        s["C7"].value = "Spread"
        s["D7"].value = "Ask Px"
        s["E7"].value = "Ask Qty"
        s["A24"].value = "Side"
        s["C24"].value = "Type"
        s["A25"].value = "Symbol"
        s["C25"].value = "Price"
        s["E25"].value = "Qty"
        s[ENTRY_SIDE_CELL].value = "BUY"
        s[ENTRY_TYPE_CELL].value = "LIMIT"
        s[ENTRY_SYMBOL_CELL].value = instruments[0] if instruments else ""
        s[ENTRY_QTY_CELL].value = 1
        s["A27"].value = "Input rules:"
        s["B27"].value = "Example: BUY / LIMIT / STOCK_A / Price=100 / Qty=5"
        s["A28"].value = "Format tips:"
        s["B28"].value = "LIMIT requires Price. MARKET ignores Price. Qty must be positive integer."
        s["A29"].value = "My Orders"
        s["A30"].value = [["ID", "Symbol", "Side", "Price", "Qty", "Filled", "Status", "Cancel"]]
        s["A42"].value = "My Trades"
        s["A43"].value = [["Time", "Symbol", "Side", "Price", "Qty"]]
        s["J1"].value = "Portfolio"
        s["J17"].value = "Bot Script"
        s["J27"].value = "Events / News"
        s["O1"].value = "Global Trades"
        s["O24"].value = "Legend"
        s["O25"].value = "Input cells"
        s["O26"].value = "Display-only cells"
        s["O27"].value = "Action cells"

        # Bold headers
        for rng in ["A1:F3", "A5:B5", "A7:E7", "A24:F25", "A29:H30", "A42:F43", "J1:M1", "J17:M17", "J27:M27", "O1:S1"]:
            s.range(rng).api.Font.Bold = True

        # Region colors
        s.range("A7:E7").color = COLOR_HEADER
        s.range("A30:H30").color = COLOR_HEADER
        s.range("A43:F43").color = COLOR_HEADER
        s.range("O1:S1").color = COLOR_HEADER
        for cell in INPUT_CELLS:
            s[cell].color = COLOR_INPUT
        s.range(f"{CONN_STATUS_CELL}:{TIMER_CELL}").color = COLOR_DISPLAY
        s.range("D3:D3").color = COLOR_DISPLAY
        s.range("E2:E3").color = None
        s.range("A8:E22").color = COLOR_DISPLAY
        s.range(f"A{ORDERS_START_ROW}:H{ORDERS_END_ROW}").color = COLOR_DISPLAY
        s.range(f"A{TRADES_START_ROW}:F{TRADES_END_ROW}").color = COLOR_DISPLAY
        s.range("J4:M15").color = COLOR_DISPLAY
        s.range("J28:M40").color = COLOR_DISPLAY
        s.range("O2:S22").color = COLOR_DISPLAY
        s.range("A4:F4").color = COLOR_NOTE
        s.range("A27:F28").color = COLOR_NOTE

        # Legend swatches
        s["O25"].color = COLOR_INPUT
        s["O26"].color = COLOR_DISPLAY
        s["O27"].color = COLOR_ACTION_PRIMARY
        s.range("P25:P27").color = None
        s.range("O24:S27").api.Font.Bold = True
        s.range("O24:S27").api.Font.Italic = True
        s.range("A4:F4").api.Font.Italic = True
        s.range("A27:F28").api.Font.Italic = True

        # Inject VBA and create shape buttons
        self.vba_ready = self._inject_vba_module()
        self._clear_shapes_by_prefix(s, "MMG_BTN_")
        self._clear_shapes_by_prefix(s, "MMG_CANCEL_")

        # Main action buttons - each calls a VBA macro by name
        self._add_shape_button(s, "MMG_BTN_CONNECT", "A3", "CONNECT",
                               COLOR_ACTION_PRIMARY, VBA_MACRO_CONNECT)
        self._add_shape_button(s, "MMG_BTN_SUBMIT", "A26", "SUBMIT ORDER",
                               COLOR_ACTION_GO, VBA_MACRO_SUBMIT_ORDER)
        self._add_shape_button(s, "MMG_BTN_CANCEL_ALL", "C26", "CANCEL ALL",
                               COLOR_ACTION_STOP, VBA_MACRO_CANCEL_ALL)
        self._add_shape_button(s, "MMG_BTN_START_BOT", "J18", "START BOT",
                               COLOR_ACTION_GO, VBA_MACRO_START_BOT)
        self._add_shape_button(s, "MMG_BTN_STOP_BOT", "L18", "STOP BOT",
                               COLOR_ACTION_STOP, VBA_MACRO_STOP_BOT)

        if self.vba_ready:
            self.show_notice("VBA macros active. Click buttons or enable macros if buttons are unresponsive.")
        else:
            self.show_notice(
                "VBA injection skipped (Trust Access to VBA OM may be off). "
                "Buttons still bound -- enable macros in Excel. Fallback: click action cell text.",
                is_error=False,
            )

        # Data validation dropdowns
        symbols = instruments[:] if instruments else ["STOCK_A"]
        self._set_list_validation(s, ENTRY_SIDE_CELL, ["BUY", "SELL"])
        self._set_list_validation(s, ENTRY_TYPE_CELL, ["LIMIT", "MARKET"])
        self._set_list_validation(s, ENTRY_SYMBOL_CELL, symbols)
        self._set_list_validation(s, INSTRUMENT_CELL, symbols)
        self._set_whole_number_validation(s, ENTRY_QTY_CELL, 1, 1_000_000)
        self._set_whole_number_validation(s, ENTRY_PRICE_CELL, 1, 999_999)

        # Module borders
        s.range("A1:S52").api.Borders.LineStyle = -4142  # xlLineStyleNone
        for module_rng in [
            "A1:F5", "A7:E22", "A24:F28", "A29:H40", "A42:F52",
            "J1:M15", "J17:M25", "J27:M40", "O1:S22", "O24:S27",
        ]:
            self._set_module_border(s, module_rng)
        try:
            s.range(f"A{TRADES_START_ROW}:A{TRADES_END_ROW}").number_format = "hh:mm:ss"
            s.range("O2:O22").number_format = "hh:mm:ss"
            s.range("A8:E22").number_format = "0"
        except Exception:
            logger.debug("Could not set number formats (non-fatal).")
        self.refresh_input_emphasis()

    # ------------------------------------------------------------------
    # VBA injection
    # ------------------------------------------------------------------

    @staticmethod
    def _enable_vba_access() -> bool:
        """Set registry key to allow VBA Project Object Model access.

        Excel reads the AccessVBOM value ONCE at startup.  This method must be
        called BEFORE xw.App() / Excel.Application is created; calling it while
        Excel is already running has no effect on that session.

        Uses CreateKeyEx (not OpenKey) so the Security subkey is created
        automatically if it does not yet exist.

        Returns:
            True if the registry key was written successfully.
        """
        try:
            import winreg  # type: ignore  # Windows-only
        except ImportError:
            return False
        versions = ["16.0", "15.0", "14.0", "12.0"]
        for version in versions:
            key_path = rf"Software\Microsoft\Office\{version}\Excel\Security"
            try:
                # CreateKeyEx opens OR creates the key; unlike OpenKey it does
                # not fail if the Security subkey is missing.
                # Returns a PyHKEY directly (not a tuple).
                key = winreg.CreateKeyEx(
                    winreg.HKEY_CURRENT_USER,
                    key_path,
                    0,
                    winreg.KEY_SET_VALUE | winreg.KEY_READ,
                )
                winreg.SetValueEx(key, "AccessVBOM", 0, winreg.REG_DWORD, 1)
                winreg.CloseKey(key)
                logger.info("Enabled AccessVBOM for Office %s", version)
                return True
            except OSError:
                continue
        logger.warning("Could not set AccessVBOM: no matching Office registry key found.")
        return False

    def _inject_vba_module(self) -> bool:
        """Inject the MMGMacros VBA standard module into self.wb.

        Prerequisite: _enable_vba_access() must have been called BEFORE Excel
        was opened (i.e. before xw.App()).  If AccessVBOM was not set before
        Excel started, VBProject access will be denied and this returns False.

        Steps:
            1. Access VBProject (raises if AccessVBOM is not trusted).
            2. Remove any existing MMGMacros module.
            3. Add a new standard module named MMGMacros with the VBA code.

        Returns:
            True if injection succeeded, False otherwise.
        """
        if self.wb is None:
            return False

        try:
            vb_project = self.wb.api.VBProject
        except Exception as exc:
            logger.warning(
                "VBProject inaccessible: %s\n"
                "Fix: close Excel, run the terminal script again — "
                "_enable_vba_access() now runs before Excel opens.",
                exc,
            )
            return False

        try:
            # Remove existing MMGMacros module
            components = vb_project.VBComponents
            for i in range(components.Count, 0, -1):
                comp = components.Item(i)
                if comp.Name == VBA_MODULE_NAME:
                    components.Remove(comp)
                    break

            # Add a new standard module (1 = vbext_ct_StdModule)
            module = components.Add(1)
            module.Name = VBA_MODULE_NAME
            # Compute absolute cmd_dir so the VBA constant is correct regardless of
            # whether the workbook has been saved (i.e. even if ThisWorkbook.Path="").
            import pathlib as _pl
            _project_root = _pl.Path(__file__).resolve().parent.parent
            cmd_dir = str(_project_root / self.cmd_subdir)
            module.CodeModule.AddFromString(_generate_vba_code(cmd_dir))
            logger.info(
                "VBA module '%s' injected (cmd_dir=%r).", VBA_MODULE_NAME, cmd_dir
            )
            return True
        except Exception as exc:
            logger.warning("VBA module injection failed: %s", exc)
            return False

    # ------------------------------------------------------------------
    # Data updates (batch write with screen_updating control)
    # ------------------------------------------------------------------

    def update_connection_status(
        self, connected: bool, user_id: int | None, username: str | None
    ) -> None:
        """Update the connection panel display."""
        if self.sheet is None:
            return
        self.sheet[CONN_STATUS_CELL].value = "Connected" if connected else "Disconnected"
        self.sheet[CONN_USERID_CELL].value = user_id if user_id is not None else ""
        self.sheet[CONN_STATUS_CELL].color = (198, 239, 206) if connected else (255, 199, 206)
        if username:
            self.sheet[CONN_USERNAME_CELL].value = username

    def update_game_status(self, game_state: str, remaining_seconds: float) -> None:
        """Update game state and timer display."""
        if self.sheet is None:
            return
        logger.debug(f"[UI_MANAGER] COM write: update_game_status(), range={GAME_STATE_CELL}/{TIMER_CELL}, game_state={game_state}, remaining_seconds={remaining_seconds:.1f}")
        self.sheet[GAME_STATE_CELL].value = game_state
        secs = max(0, int(remaining_seconds))
        self.sheet[TIMER_CELL].value = f"{secs // 60:02d}:{secs % 60:02d}"
        self.sheet[GAME_STATE_CELL].color = COLOR_DISPLAY

    def update_order_book(self, snapshot: dict) -> None:
        """Write order book data to the book region."""
        if self.sheet is None:
            return
        bids = snapshot.get("bids", [])[:ORDER_BOOK_DISPLAY_LEVELS]
        asks = snapshot.get("asks", [])[:ORDER_BOOK_DISPLAY_LEVELS]
        symbol = snapshot.get("symbol", "")
        logger.debug(f"[UI_MANAGER] COM write: update_order_book({symbol}), range=A{BOOK_START_ROW}:E{BOOK_END_ROW}, bids={len(bids)}, asks={len(asks)}")
        rows = []
        for i in range(ORDER_BOOK_DISPLAY_LEVELS):
            bid = bids[i] if i < len(bids) else {}
            ask = asks[i] if i < len(asks) else {}
            bid_px = bid.get("price")
            ask_px = ask.get("price")
            spread = (ask_px - bid_px) if (isinstance(ask_px, int) and isinstance(bid_px, int)) else ""
            rows.append([
                bid.get("total_quantity", ""),
                bid_px if bid_px is not None else "",
                spread,
                ask_px if ask_px is not None else "",
                ask.get("total_quantity", ""),
            ])
        self._batch_write(self.sheet, f"A{BOOK_START_ROW}", rows)

    def update_my_orders(self, orders: list[dict]) -> None:
        """Write user's open orders and add per-row cancel shape buttons.

        Logic:
            1. Clear existing order rows and all MMG_CANCEL_* shapes.
            2. Write order data rows.
            3. For each order, add a shape button named MMG_CANCEL_<order_id>
               that calls VBA_MACRO_CANCEL_ORDER. The VBA macro parses the
               order_id from the shape name via Application.Caller.
        """
        if self.sheet is None:
            return
        logger.debug(f"[UI_MANAGER] COM write: update_my_orders(), range=A{ORDERS_START_ROW}:H{ORDERS_END_ROW}, orders_count={len(orders)}")
        self._clear_range(self.sheet, f"A{ORDERS_START_ROW}", f"H{ORDERS_END_ROW}")
        self._clear_shapes_by_prefix(self.sheet, "MMG_CANCEL_")

        rows = []
        max_rows = ORDERS_END_ROW - ORDERS_START_ROW + 1
        for order in orders[:max_rows]:
            rows.append([
                order.get("order_id"),
                order.get("symbol"),
                order.get("side"),
                order.get("price"),
                order.get("quantity"),
                order.get("filled_quantity", 0),
                order.get("status"),
                "",   # column H reserved for cancel button
            ])
        if rows:
            self._batch_write(self.sheet, f"A{ORDERS_START_ROW}", rows)

        # Add per-row cancel buttons (only if VBA is ready so the macro exists)
        for i, order in enumerate(orders[:max_rows]):
            row = ORDERS_START_ROW + i
            order_id = order.get("order_id")
            if order_id is None:
                continue
            btn_name = f"MMG_CANCEL_{order_id}"
            self._add_shape_button(
                self.sheet,
                btn_name,
                f"H{row}",
                "Cancel",
                COLOR_ACTION_STOP,
                VBA_MACRO_CANCEL_ORDER,
            )

    def update_trade_history(self, trades: list[dict]) -> None:
        """Write user's personal trade history (most recent first)."""
        if self.sheet is None:
            return
        self._clear_range(self.sheet, f"A{TRADES_START_ROW}", f"F{TRADES_END_ROW}")
        rows = []
        max_rows = TRADES_END_ROW - TRADES_START_ROW + 1
        for t in trades[:max_rows]:
            rows.append([t.get("timestamp"), t.get("symbol"), t.get("side"), t.get("price"), t.get("quantity")])
        if rows:
            self._batch_write(self.sheet, f"A{TRADES_START_ROW}", rows)

    def update_portfolio(self, portfolio: dict) -> None:
        """Write cash, positions, and PnL to the portfolio region."""
        if self.sheet is None:
            return
        cash = portfolio.get("cash", 0)
        positions_count = len(portfolio.get("positions", {}))
        logger.debug(f"[UI_MANAGER] COM write: update_portfolio(), range=J{PORT_POS_START_ROW}:M{PORT_POS_START_ROW+positions_count}, cash={cash}, positions={positions_count}")
        self.sheet[PORT_CASH_CELL].value = portfolio.get("cash", 0)
        self.sheet[PORT_AVAIL_CASH_CELL].value = portfolio.get("available_cash", 0)
        positions = portfolio.get("positions", {})
        rows = [["Symbol", "Qty", "Avg", "Unrealized"]]
        for symbol, pos in positions.items():
            rows.append([symbol, pos.get("quantity", 0), pos.get("avg_cost", 0.0), pos.get("unrealized_pnl")])
        self._batch_write(self.sheet, f"J{PORT_POS_START_ROW}", rows)
        self.sheet.range(f"J{PORT_POS_START_ROW}:M{PORT_POS_START_ROW}").color = COLOR_HEADER
        self.sheet[PORT_REALIZED_PNL_CELL].value = portfolio.get("realized_pnl", 0)
        self.sheet[PORT_UNREALIZED_PNL_CELL].value = portfolio.get("total_unrealized_pnl", 0)
        self.sheet[PORT_TOTAL_PNL_CELL].value = portfolio.get("total_pnl", 0)
        self.sheet["J10"].value = "Realized PnL"
        self.sheet["J11"].value = "Unrealized PnL"
        self.sheet["J12"].value = "Total PnL"

    def update_recent_trades(self, trades: list[dict]) -> None:
        """Write global trade tape (all participants' trades, most recent first)."""
        if self.sheet is None:
            return
        logger.debug(f"[UI_MANAGER] COM write: update_recent_trades(), range=O{GLOBAL_TRADES_START_ROW}:S{GLOBAL_TRADES_START_ROW+len(trades)}, trades_count={len(trades)}")
        rows = [["Time", "Symbol", "Price", "Qty", "Aggressor"]]
        for t in trades[:RECENT_TRADES_DISPLAY]:
            rows.append([t.get("timestamp"), t.get("symbol"), t.get("price"), t.get("quantity"), t.get("aggressor_side")])
        self._batch_write(self.sheet, f"O{GLOBAL_TRADES_START_ROW}", rows)
        self.sheet.range("O1:S1").color = COLOR_HEADER

    def update_events(self, events: list[dict]) -> None:
        """Write game events / news to the events region."""
        if self.sheet is None:
            return
        rows = []
        max_rows = EVENTS_END_ROW - EVENTS_START_ROW + 1
        for e in events[:max_rows]:
            rows.append([e.get("timestamp"), e.get("message") or e.get("event_type")])
        self._clear_range(self.sheet, f"J{EVENTS_START_ROW}", f"M{EVENTS_END_ROW}")
        if rows:
            self._batch_write(self.sheet, f"J{EVENTS_START_ROW}", rows)

    def update_bot_status(self, is_running: bool, log_lines: list[str]) -> None:
        """Update bot panel: status and log output."""
        if self.sheet is None:
            return
        self.sheet[BOT_STATUS_CELL].value = "Running" if is_running else "Stopped"
        for i in range(5):
            self.sheet[f"J{BOT_LOG_START_ROW + i}"].value = log_lines[-5 + i] if len(log_lines) >= 5 - i else ""

    def show_results(self, results: dict) -> None:
        """Display final game results and rankings below the main area."""
        if self.sheet is None:
            return
        self.sheet["A55"].value = "Final Results"
        rankings = results.get("rankings", [])
        rows = [["Rank", "User", "PnL"]]
        for r in rankings:
            rows.append([r.get("rank"), r.get("username"), r.get("final_pnl")])
        self._batch_write(self.sheet, "A56", rows)

    # ------------------------------------------------------------------
    # Input reading
    # ------------------------------------------------------------------

    def read_connection_inputs(self) -> tuple[str, int, str]:
        """Read server, port, username from the connection panel."""
        if self.sheet is None:
            return ("localhost", 8765, "")
        host = str(self.sheet[CONN_SERVER_CELL].value or "localhost")
        port = int(self.sheet[CONN_PORT_CELL].value or 8765)
        username = str(self.sheet[CONN_USERNAME_CELL].value or "").strip()
        return host, port, username

    def read_order_inputs(self) -> dict:
        """Read order entry fields."""
        if self.sheet is None:
            return {"symbol": "", "side": "BUY", "order_type": "LIMIT", "price": None, "quantity": 0}
        side = str(self.sheet[ENTRY_SIDE_CELL].value or "BUY").upper()
        order_type = str(self.sheet[ENTRY_TYPE_CELL].value or "LIMIT").upper()
        symbol = str(self.sheet[ENTRY_SYMBOL_CELL].value or "")
        price_raw = self.sheet[ENTRY_PRICE_CELL].value
        qty_raw = self.sheet[ENTRY_QTY_CELL].value
        price = int(price_raw) if price_raw not in (None, "") else None
        quantity = int(qty_raw) if qty_raw not in (None, "") else 0
        if order_type == "MARKET":
            price = None
        return {"symbol": symbol, "side": side, "order_type": order_type, "price": price, "quantity": quantity}

    def read_bot_script_path(self) -> str:
        """Read the bot script path from the bot panel."""
        if self.sheet is None:
            return ""
        return str(self.sheet[BOT_SCRIPT_CELL].value or "").strip()

    # ------------------------------------------------------------------
    # Helpers
    # ------------------------------------------------------------------

    def _batch_write(self, sheet: Any, start_cell: str, data: list[list]) -> None:
        """Write a 2D array to a range starting at start_cell."""
        if self.sheet is None or not data:
            return
        self.sheet[start_cell].value = data

    def _clear_range(self, sheet: Any, start_cell: str, end_cell: str) -> None:
        """Clear contents of a cell range."""
        if self.sheet is None:
            return
        self.sheet.range(f"{start_cell}:{end_cell}").clear_contents()

    def show_notice(self, message: str, is_error: bool = False) -> None:
        """Show one-line status/validation message near top panel."""
        if self.sheet is None:
            return
        self.sheet[NOTICE_CELL].value = message
        self.sheet.range("A4:F4").color = COLOR_NOTE
        self.sheet[NOTICE_CELL].api.Font.Italic = True
        self.sheet[NOTICE_CELL].api.Font.Color = 255 if is_error else 0

    def _style_action_cell(self, sheet: Any, cell: str, text: str, color: tuple) -> None:
        """Style a cell to look like a clickable action label (fallback visual)."""
        rng = sheet[cell]
        rng.value = text
        rng.color = color
        rng.api.Font.Color = 16777215
        rng.api.Font.Bold = True
        rng.api.HorizontalAlignment = -4108
        rng.api.VerticalAlignment = -4108

    def _set_list_validation(self, sheet: Any, cell: str, values: list[str]) -> None:
        """Apply list validation dropdown to a cell."""
        try:
            rng = sheet[cell]
            rng.api.Validation.Delete()
            rng.api.Validation.Add(Type=3, AlertStyle=1, Operator=1, Formula1=",".join(values))
            rng.api.Validation.IgnoreBlank = True
            rng.api.Validation.InCellDropdown = True
        except Exception:
            logger.debug("Validation list set failed for %s", cell)

    def _set_whole_number_validation(self, sheet: Any, cell: str, min_v: int, max_v: int) -> None:
        """Apply whole-number range validation to a cell."""
        try:
            rng = sheet[cell]
            rng.api.Validation.Delete()
            rng.api.Validation.Add(Type=1, AlertStyle=1, Operator=7, Formula1=str(min_v), Formula2=str(max_v))
            rng.api.Validation.IgnoreBlank = True
        except Exception:
            logger.debug("Validation int range set failed for %s", cell)

    def refresh_input_emphasis(self) -> None:
        """Render all configured input cells as blue + bold."""
        if self.sheet is None:
            return
        for cell in INPUT_CELLS:
            try:
                self.sheet[cell].api.Font.Bold = True
                self.sheet[cell].api.Font.Color = 12611584
            except Exception:
                logger.debug("Failed to refresh input emphasis for %s", cell)

    def _clear_shapes_by_prefix(self, sheet: Any, prefix: str) -> None:
        """Remove existing shapes whose names start with prefix."""
        try:
            shapes = sheet.api.Shapes
            count = int(shapes.Count)
            for idx in range(count, 0, -1):
                shp = shapes.Item(idx)
                if str(shp.Name).startswith(prefix):
                    shp.Delete()
        except Exception:
            logger.debug("Could not clear shapes with prefix %s", prefix)

    def _add_shape_button(
        self,
        sheet: Any,
        name: str,
        anchor_cell: str,
        text: str,
        color: tuple,
        vba_macro: str,
    ) -> bool:
        """Create a shape button whose OnAction calls a VBA macro in the workbook.

        Unlike the previous RunPython approach, this binds to a plain VBA macro
        name that is already embedded in the workbook's MMGMacros module.  No
        xlwings add-in is required -- Excel just needs macros to be enabled.

        Args:
            name:        Shape name (must be unique on the sheet).
            anchor_cell: Cell address whose position/size the shape overlays.
            text:        Button label.
            color:       Fill color as (R, G, B) tuple.
            vba_macro:   VBA Sub name to call (e.g. "MMG_Connect").

        Returns:
            True on success, False if shape could not be created.
        """
        try:
            target = sheet[anchor_cell]
            left = float(target.left)
            top = float(target.top)
            width = float(target.width)
            height = float(target.height)
            shape = sheet.api.Shapes.AddShape(5, left, top, width, height)  # msoShapeRoundedRectangle
            shape.Name = name
            try:
                shape.TextFrame2.TextRange.Text = text
                shape.TextFrame2.TextRange.Font.Bold = True
                shape.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = 16777215  # white
            except Exception:
                shape.TextFrame.Characters().Text = text
                shape.TextFrame.Characters().Font.Bold = True
                shape.TextFrame.Characters().Font.Color = 16777215
            try:
                shape.Fill.ForeColor.RGB = self._rgb(color)
                shape.Line.Visible = 0
            except Exception:
                pass
            # Bind to VBA macro by name -- reliable on all Excel versions when macros enabled
            shape.OnAction = vba_macro
            return True
        except Exception as exc:
            logger.warning("Shape button creation failed for %s: %s", name, exc)
            return False

    def _set_module_border(self, sheet: Any, range_addr: str) -> None:
        """Apply thick black border around a module region."""
        try:
            rng = sheet.range(range_addr).api
            for edge in (7, 8, 9, 10):  # xlEdgeLeft/Top/Bottom/Right
                border = rng.Borders(edge)
                border.LineStyle = 1
                border.Weight = 4
                border.Color = 0
        except Exception:
            logger.debug("Failed to set module border: %s", range_addr)

    def _rgb(self, color: tuple) -> int:
        """Convert (R,G,B) to Excel RGB integer (R + G*256 + B*65536)."""
        r, g, b = color
        return int(r) + (int(g) * 256) + (int(b) * 65536)

    def consume_action_click(self) -> str | None:
        """Fallback: detect if user clicked an action cell (last-resort mechanism).

        Used when neither VBA macros nor automated polling apply.
        Checks the active cell address against known action cell addresses.
        Debounced to 0.8 s to avoid double-firing.
        """
        if self.sheet is None:
            return None
        action_map = {
            "A3": "CONNECT",
            "A26": "SUBMIT_ORDER",
            "C26": "CANCEL_ALL",
            "J18": "START_BOT",
            "L18": "STOP_BOT",
        }
        try:
            active = self.sheet.api.Application.ActiveCell
            addr = str(active.Address(False, False)).upper() if active is not None else ""
        except Exception:
            return None
        action = action_map.get(addr)
        if not action:
            return None
        now = time.monotonic()
        if addr == self._last_action_cell and (now - self._last_action_ts) < 0.8:
            return None
        self._last_action_cell = addr
        self._last_action_ts = now
        return action
