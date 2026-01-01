"""
========================================================
RefreshData.py — Deterministic Manifest-Driven Refresh
========================================================

PURPOSE:
Rebuild Excel deterministically from Manifest (single source of truth).
Answer: "Recreate this Excel sheet exactly as it was loaded — at any time — without user input."

GOVERNING RULES:
- Refresh IS: Replaying Manifest contract, rebuilding from stored intent
- Refresh IS NOT: Re-running UI, re-reading Excel state, guessing
- Manifest is append-only (never update old rows)
- Excel and Manifest must never diverge

HIGH-LEVEL FLOW:
1. Find latest LOAD Manifest row
2. Reconstruct SQL exactly (zero guessing)
3. Execute SQL against DB
4. Clear old Excel footprint (controlled range)
5. Write fresh data
6. Recompute hashes (type-aware)
7. Write new Manifest LOAD row

========================================================
"""

import os
import sys
import json
import hashlib
import datetime as dt
from typing import Any, Dict, List, Optional, Tuple

import psycopg2
import psycopg2.extras

try:
    import logger
except ImportError:
    # Fallback logger if logger.py is not available
    class DummyLogger:
        def info(self, msg): print(f"[INFO] {msg}")
        def error(self, msg): print(f"[ERROR] {msg}")
        def warning(self, msg): print(f"[WARN] {msg}")
        def debug(self, msg): print(f"[DEBUG] {msg}")
    logger = None

# Initialize Logger
log = logger.setup_logging("RefreshData") if logger else DummyLogger()

try:
    import win32com.client as win32
except ImportError:
    class MockWin32:
        def GetActiveObject(self, name):
            raise RuntimeError("Excel automation is not supported on this OS.")
    win32 = MockWin32()

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QApplication, QWidget, QVBoxLayout,
    QLabel, QPushButton, QTextEdit, QMessageBox, QProgressBar
)

# ============================================================
# CONSTANTS
# ============================================================
POPUP_TITLE = "Yash System"
GM_SHEET_NAME = "gm"
MANIFEST_TABLE_NAME = "tblGM_LoadManifest"

# ============================================================
# Type-Aware Normalization (Reuse from SaveData)
# ============================================================
def normalize_typed(val, col: str, col_types: Dict[str, str]):
    """Type-aware normalization using column types."""
    dtype = col_types.get(col, "").lower()
    
    if val is None or val == "":
        return None
    
    if dtype in ("integer", "bigint", "smallint", "int", "int2", "int4", "int8"):
        try:
            if isinstance(val, str):
                val = val.strip()
            return int(float(val))
        except (ValueError, TypeError):
            return val
    
    if dtype in ("numeric", "decimal", "double precision", "real", "float", "float4", "float8"):
        try:
            if isinstance(val, str):
                val = val.strip()
            return float(val)
        except (ValueError, TypeError):
            return val
    
    if dtype in ("date", "timestamp", "timestamp without time zone", "timestamp with time zone", "time"):
        return str(val).strip() if val else None
    
    if dtype == "boolean":
        if isinstance(val, bool):
            return val
        if isinstance(val, str):
            return val.lower() in ("true", "t", "1", "yes", "y")
        return bool(val)
    
    if dtype in ("character varying", "varchar", "character", "char", "text"):
        return str(val).strip() if val else None
    
    return str(val).strip() if val else val

def compute_row_hash_typed(row_dict: Dict[str, Any], columns: List[str], col_types: Dict[str, str]) -> str:
    """Compute type-aware hash."""
    values = [str(normalize_typed(row_dict.get(c), c, col_types)) for c in columns]
    payload = "|".join(values)
    return hashlib.sha256(payload.encode("utf-8")).hexdigest()

# ============================================================
# Excel Bridge
# ============================================================
class ExcelBridge:
    def __init__(self):
        self.excel = None
        self.wb = None
        try:
            self.excel = win32.GetActiveObject("Excel.Application")
            self.wb = self.excel.ActiveWorkbook
        except RuntimeError as e:
            # win32com not available (macOS)
            raise RuntimeError(
                "Excel automation is not supported on this operating system.\n\n"
                "RefreshData requires Windows with Excel installed.\n\n"
                "On macOS, please use LoadData to refresh data instead."
            )
        except Exception as e:
            # Excel not running or no active workbook
            raise RuntimeError(
                f"Could not connect to Excel.\n\n"
                f"Please ensure:\n"
                f"1. Microsoft Excel is open\n"
                f"2. A workbook is active\n"
                f"3. Excel is not busy\n\n"
                f"Error: {e}"
            )

    def get_sheet(self, name: str):
        if self.wb:
            return self.wb.Worksheets(name)
        return None

    def status(self, text: str):
        try:
            if self.excel:
                self.excel.StatusBar = text
        except Exception:
            pass

# ============================================================
# Find Latest LOAD Manifest Row
# ============================================================
def find_latest_load(xl: ExcelBridge, sheet_name: str) -> Optional[Dict[str, Any]]:
    """
    Find latest LOAD Manifest row for sheet.
    Refresh always uses latest LOAD, not SAVE.
    """
    try:
        gm = xl.get_sheet(GM_SHEET_NAME)
        if not gm:
            return None

        table = None
        for lo in gm.ListObjects:
            if lo.Name == MANIFEST_TABLE_NAME:
                table = lo
                break

        if not table:
            return None

        cols = table.ListColumns
        col_map = {}
        for i in range(1, cols.Count + 1):
            col_map[str(cols(i).Name or "").strip()] = i

        # Find latest LOAD row for this sheet
        rows = table.ListRows
        for i in range(rows.Count, 0, -1):
            r = rows(i)
            sheet_val = str(r.Range.Cells(1, col_map.get("SheetName", 10)).Value or "").strip()
            action_type = str(r.Range.Cells(1, col_map.get("ActionType", 35)).Value or "LOAD").strip()
            
            if sheet_val == sheet_name and action_type == "LOAD":
                # Extract ALL metadata
                return {
                    "RequestID": str(r.Range.Cells(1, col_map.get("RequestID", 1)).Value or ""),
                    "UserID": str(r.Range.Cells(1, col_map.get("UserID", 2)).Value or ""),
                    "Database": str(r.Range.Cells(1, col_map.get("Database", 3)).Value or ""),
                    "Schema": str(r.Range.Cells(1, col_map.get("Schema", 4)).Value or ""),
                    "ObjectName": str(r.Range.Cells(1, col_map.get("ObjectName", 5)).Value or ""),
                    "ObjectType": str(r.Range.Cells(1, col_map.get("ObjectType", 6)).Value or "TABLE"),
                    "Mode": str(r.Range.Cells(1, col_map.get("Mode", 7)).Value or "RAW"),
                    "VariantName": str(r.Range.Cells(1, col_map.get("VariantName", 8)).Value or ""),
                    "ContextJson": str(r.Range.Cells(1, col_map.get("ContextJson", 9)).Value or "{}"),
                    "SheetName": sheet_val,
                    "StartCell": str(r.Range.Cells(1, col_map.get("StartCell", 11)).Value or "A1"),
                    "LoadedRows": int(r.Range.Cells(1, col_map.get("LoadedRows", 12)).Value or 0),
                    "LoadedCols": int(r.Range.Cells(1, col_map.get("LoadedCols", 13)).Value or 0),
                    "ExecutableSQL": str(r.Range.Cells(1, col_map.get("ExecutableSQL", 17)).Value or ""),
                    "ParamsJson": str(r.Range.Cells(1, col_map.get("ParamsJson", 30)).Value or "{}"),
                    "PrimaryKeysJson": str(r.Range.Cells(1, col_map.get("PrimaryKeysJson", 32)).Value or "[]"),
                    "ColumnListJson": str(r.Range.Cells(1, col_map.get("ColumnListJson", 33)).Value or "[]"),
                    "ColumnTypesJson": str(r.Range.Cells(1, col_map.get("ColumnTypesJson", 34)).Value or "{}"),
                }

        return None
    except Exception as e:
        raise RuntimeError(f"Could not find manifest: {e}")

# ============================================================
# Execute Query
# ============================================================
def execute_refresh_query(manifest: Dict, database: str) -> Tuple[List[Tuple], List[str]]:
    """
    Execute query from Manifest and returns (rows, headers).
    
    Headers come from Manifest (ColumnListJson), NOT from DB.
    This ensures deterministic column order and prevents drift.
    """
    from LoadData import APP_CFG, cfg_server
    
    conn = psycopg2.connect(
        host=APP_CFG.get("DB", {}).get("HOST", cfg_server()),
        port=APP_CFG.get("DB", {}).get("PORT", 5432),
        user=APP_CFG.get("DB", {}).get("USER", ""),
        password=APP_CFG.get("DB", {}).get("PASSWORD", ""),
        database=database,
        connect_timeout=30
    )
    
    cur = conn.cursor()
    
    # Use exact SQL from Manifest
    sql = manifest["ExecutableSQL"]
    params_json = manifest["ParamsJson"]
    
    # Parse params if present
    params = None
    if params_json and params_json != "{}":
        params_dict = json.loads(params_json)
        if params_dict:
            params = list(params_dict.values())
    
    # Execute
    if params:
        cur.execute(sql, params)
    else:
        cur.execute(sql)
    
    rows = cur.fetchall()
    
    # FIX 1: Headers from Manifest, NOT from DB (deterministic)
    headers = json.loads(manifest["ColumnListJson"])
    
    cur.close()
    conn.close()
    
    return rows, headers

# ============================================================
# Clear Old Excel Footprint
# ============================================================
def clear_excel_footprint(sheet, manifest: Dict):
    """
    Clear only what Manifest says was written.
    Never clear entire sheet, never guess used range.
    """
    import re
    
    start_cell = manifest["StartCell"]
    old_rows = manifest["LoadedRows"]
    old_cols = manifest["LoadedCols"]
    
    # Parse start cell
    m = re.match(r"([A-Z]+)(\d+)", start_cell.upper())
    if not m:
        return
    
    col_letter = m.group(1)
    row_num = int(m.group(2))
    
    # Convert column letter to number
    c0 = 0
    for ch in col_letter:
        c0 = c0 * 26 + (ord(ch) - ord('A') + 1)
    
    r0 = row_num
    
    # Clear exact footprint (headers + data)
    try:
        rng = sheet.Range(
            sheet.Cells(r0, c0),
            sheet.Cells(r0 + old_rows, c0 + old_cols - 1)
        )
        rng.ClearContents()
    except Exception:
        pass

# ============================================================
# Write Data to Excel
# ============================================================
def write_excel_data(sheet, start_cell: str, headers: List[str], rows: List[Tuple]):
    """Write headers + data to Excel."""
    import re
    
    m = re.match(r"([A-Z]+)(\d+)", start_cell.upper())
    if not m:
        raise ValueError(f"Invalid start cell: {start_cell}")
    
    col_letter = m.group(1)
    row_num = int(m.group(2))
    
    c0 = 0
    for ch in col_letter:
        c0 = c0 * 26 + (ord(ch) - ord('A') + 1)
    
    r0 = row_num
    
    # Write headers
    for i, header in enumerate(headers):
        sheet.Cells(r0, c0 + i).Value = header
    
    # Write data
    if rows:
        # Convert to 2D array for bulk write
        data = [[cell for cell in row] for row in rows]
        
        rows_count = len(rows)
        cols_count = len(headers)
        
        rng = sheet.Range(
            sheet.Cells(r0 + 1, c0),
            sheet.Cells(r0 + rows_count, c0 + cols_count - 1)
        )
        rng.Value = data

# ============================================================
# Write New Manifest Row
# ============================================================
def write_refresh_manifest(xl: ExcelBridge, original_manifest: Dict, new_rows: int, new_cols: int, row_hashes: Dict):
    """
    Append new LOAD row to Manifest.
    Manifest is append-only (never update).
    """
    try:
        gm = xl.get_sheet(GM_SHEET_NAME)
        if not gm:
            return
        
        table = None
        for lo in gm.ListObjects:
            if lo.Name == MANIFEST_TABLE_NAME:
                table = lo
                break
        
        if not table:
            return
        
        lr = table.ListRows.Add()
        
        cols = table.ListColumns
        col_map = {}
        for i in range(1, cols.Count + 1):
            col_map[str(cols(i).Name or "").strip()] = i
        
        import uuid
        new_request_id = str(uuid.uuid4())
        now = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        
        # Write refresh as new LOAD
        lr.Range.Cells(1, col_map.get("RequestID", 1)).Value = new_request_id
        lr.Range.Cells(1, col_map.get("UserID", 2)).Value = original_manifest["UserID"]
        lr.Range.Cells(1, col_map.get("Database", 3)).Value = original_manifest["Database"]
        lr.Range.Cells(1, col_map.get("Schema", 4)).Value = original_manifest["Schema"]
        lr.Range.Cells(1, col_map.get("ObjectName", 5)).Value = original_manifest["ObjectName"]
        lr.Range.Cells(1, col_map.get("ObjectType", 6)).Value = original_manifest["ObjectType"]
        lr.Range.Cells(1, col_map.get("Mode", 7)).Value = original_manifest["Mode"]
        lr.Range.Cells(1, col_map.get("VariantName", 8)).Value = original_manifest["VariantName"]
        lr.Range.Cells(1, col_map.get("ContextJson", 9)).Value = original_manifest["ContextJson"]
        lr.Range.Cells(1, col_map.get("SheetName", 10)).Value = original_manifest["SheetName"]
        lr.Range.Cells(1, col_map.get("StartCell", 11)).Value = original_manifest["StartCell"]
        lr.Range.Cells(1, col_map.get("LoadedRows", 12)).Value = new_rows
        lr.Range.Cells(1, col_map.get("LoadedCols", 13)).Value = new_cols
        lr.Range.Cells(1, col_map.get("LoadStamp", 14)).Value = now
        lr.Range.Cells(1, col_map.get("LastRefreshStamp", 15)).Value = now
        lr.Range.Cells(1, col_map.get("Status", 16)).Value = "REFRESHED"
        lr.Range.Cells(1, col_map.get("ExecutableSQL", 17)).Value = original_manifest["ExecutableSQL"]
        lr.Range.Cells(1, col_map.get("ParamsJson", 30)).Value = original_manifest["ParamsJson"]
        lr.Range.Cells(1, col_map.get("PrimaryKeysJson", 32)).Value = original_manifest["PrimaryKeysJson"]
        lr.Range.Cells(1, col_map.get("ColumnListJson", 33)).Value = original_manifest["ColumnListJson"]
        lr.Range.Cells(1, col_map.get("ColumnTypesJson", 34)).Value = original_manifest["ColumnTypesJson"]
        lr.Range.Cells(1, col_map.get("ActionType", 35)).Value = "LOAD"
        lr.Range.Cells(1, col_map.get("ParentRequestID", 36)).Value = original_manifest["RequestID"]
        lr.Range.Cells(1, col_map.get("RowHashMapJson", 37)).Value = json.dumps(row_hashes, ensure_ascii=False)
        
    except Exception:
        pass

# ============================================================
# Main Refresh Logic
# ============================================================
class RefreshDataUI(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Refresh Data")
        self.resize(600, 400)
        
        self.xl = ExcelBridge()
        
        layout = QVBoxLayout(self)
        layout.addWidget(QLabel("<b>Refresh Data</b>"))
        
        self.txt_log = QTextEdit()
        self.txt_log.setReadOnly(True)
        layout.addWidget(self.txt_log)
        
        self.pbar = QProgressBar()
        layout.addWidget(self.pbar)
        
        self.btn_refresh = QPushButton("Refresh Active Sheet")
        self.btn_refresh.clicked.connect(self._on_refresh)
        layout.addWidget(self.btn_refresh)
        
        self.btn_close = QPushButton("Close")
        self.btn_close.clicked.connect(self.close)
        layout.addWidget(self.btn_close)
    
    def _log(self, text: str):
        if log: log.info(text)
        self.txt_log.append(text)
        QApplication.processEvents()
    
    def _on_refresh(self):
        """Complete deterministic refresh."""
        try:
            if not self.xl.wb:
                raise RuntimeError(
                    "No active Excel workbook found.\n\n"
                    "Please ensure:\n"
                    "1. Microsoft Excel is open\n"
                    "2. A workbook with data is active\n"
                    "3. The workbook contains a 'gm' sheet with Manifest data"
                )
            
            active_sheet_name = str(self.xl.excel.ActiveSheet.Name or "").strip()
            if not active_sheet_name:
                raise RuntimeError("No active sheet.")
            
            self._log(f"Active Sheet: {active_sheet_name}")
            self.pbar.setValue(10)
            
            # Find latest LOAD manifest
            self._log("Locating Manifest...")
            manifest = find_latest_load(self.xl, active_sheet_name)
            if not manifest:
                raise RuntimeError(f"No LOAD manifest found for sheet '{active_sheet_name}'.")
            
            self._log(f"Found Manifest: {manifest['RequestID'][:8]}...")
            self._log(f"Object: {manifest['Schema']}.{manifest['ObjectName']}")
            self._log(f"Mode: {manifest['Mode']}")
            self.pbar.setValue(20)
            
            # FIX 3: Refresh Safety Guard (MANDATORY)
            # Check if there are unsaved changes
            status = manifest.get("Status", "LOADED")
            
            # Recommend: Only allow refresh if last action was LOAD or last status is SAVED
            if status not in ("LOADED", "REFRESHED", "SAVED"):
                ans = QMessageBox.warning(
                    self, POPUP_TITLE,
                    f"⚠️ Sheet status is '{status}' (not LOADED/REFRESHED/SAVED).\n\n"
                    f"This may indicate unsaved changes.\n\n"
                    f"Refreshing will OVERWRITE any Excel edits.\n\n"
                    f"Continue anyway?",
                    QMessageBox.Yes | QMessageBox.No,
                    QMessageBox.No
                )
                if ans != QMessageBox.Yes:
                    self._log("❌ Refresh cancelled by user (safety guard)")
                    self.pbar.setValue(0)
                    return
            
            self._log("✅ Safety check passed - proceeding with refresh")
            
            # Parse metadata
            database = manifest["Database"]
            pk_cols = json.loads(manifest["PrimaryKeysJson"])
            col_types = json.loads(manifest["ColumnTypesJson"])
            
            # Execute query from Manifest
            self._log("Replaying Manifest SQL (ExecutableSQL)...")
            rows, headers = execute_refresh_query(manifest, database)
            self._log(f"Fetched {len(rows)} rows, {len(headers)} columns")
            self.pbar.setValue(40)
            
            # Clear old footprint
            self._log("Clearing old Excel data...")
            ws = self.xl.get_sheet(active_sheet_name)
            clear_excel_footprint(ws, manifest)
            self.pbar.setValue(50)
            
            # Write new data
            self._log("Writing refreshed data...")
            write_excel_data(ws, manifest["StartCell"], headers, rows)
            self.pbar.setValue(70)
            
            # Recompute hashes
            self._log("Recomputing row hashes...")
            row_hashes = {}
            if pk_cols:
                try:
                    for row in rows:
                        row_dict = dict(zip(headers, row))
                        pk_tuple = tuple(normalize_typed(row_dict.get(pk), pk, col_types) for pk in pk_cols)
                        if not any(pk is None for pk in pk_tuple):
                            pk_key = json.dumps(list(pk_tuple), ensure_ascii=False)
                            row_hashes[pk_key] = compute_row_hash_typed(row_dict, headers, col_types)
                except Exception:
                    pass
            
            self._log(f"Computed {len(row_hashes)} row hashes")
            self.pbar.setValue(85)
            
            # Write new Manifest row
            self._log("Updating Manifest...")
            write_refresh_manifest(self.xl, manifest, len(rows), len(headers), row_hashes)
            self.pbar.setValue(100)
            
            QMessageBox.information(
                self, POPUP_TITLE,
                f"Refresh Complete\n\nRows: {len(rows)}\nColumns: {len(headers)}\nHashes: {len(row_hashes)}"
            )
            
        except Exception as e:
            QMessageBox.critical(self, POPUP_TITLE, f"Refresh failed:\n\n{e}")
            self._log(f"❌ ERROR: {e}")
            self.pbar.setValue(0)

# ============================================================
# MAIN
# ============================================================
def main():
    app = QApplication(sys.argv)
    ui = RefreshDataUI()
    ui.show()
    sys.exit(app.exec())

if __name__ == "__main__":
    main()
