"""
========================================================
SaveData.py — Bidirectional Excel to Database Sync  
========================================================

COMPLETE FEATURE SET:
✅ ISSUE #1: Value normalization (Excel type-drift)
✅ ISSUE #2: Row hash concurrency detection
✅ ISSUE #3: ActionType + ParentRequestID audit
✅ ISSUE #4: PK-null protection
✅ ISSUE A: Row hash persistence + comparison
✅ ISSUE B: Manifest footprint update
✅ GAP #2: Type-aware normalization (schema governance)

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
log = logger.setup_logging("SaveData") if logger else DummyLogger()

try:
    import win32com.client as win32
except ImportError:
    class MockWin32:
        def GetActiveObject(self, name):
            raise RuntimeError("Excel automation is not supported on this OS.")
    win32 = MockWin32()

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QPushButton, QTextEdit, QMessageBox, QProgressBar
)

# ============================================================
# CONSTANTS
# ============================================================
POPUP_TITLE = "Yash System"
GM_SHEET_NAME = "gm"
MANIFEST_TABLE_NAME = "tblGM_LoadManifest"

# ============================================================
# Type-Aware Normalization
# ============================================================
def normalize_typed(val, col: str, col_types: Dict[str, str]):
    """
    Type-aware normalization using Manifest column types.
    Eliminates false updates, type mismatches, and silent corruption.
    """
    dtype = col_types.get(col, "").lower()
    
    # NULL handling (Excel "" vs DB NULL)
    if val is None or val == "":
        return None
    
    # Numeric types
    if dtype in ("integer", "bigint", "smallint", "int", "int2", "int4", "int8"):
        try:
            if isinstance(val, str):
                val = val.strip()
            return int(float(val))  # Handle Excel "42.0" → 42
        except (ValueError, TypeError):
            return val  # Keep original if cannot convert
    
    if dtype in ("numeric", "decimal", "double precision", "real", "float", "float4", "float8"):
        try:
            if isinstance(val, str):
                val = val.strip()
            return float(val)
        except (ValueError, TypeError):
            return val
    
    # Date/time types - preserve as string for comparison
    if dtype in ("date", "timestamp", "timestamp without time zone", "timestamp with time zone", "time"):
        return str(val).strip() if val else None
    
    # Boolean
    if dtype == "boolean":
        if isinstance(val, bool):
            return val
        if isinstance(val, str):
            return val.lower() in ("true", "t", "1", "yes", "y")
        return bool(val)
    
    # Text types - strip whitespace
    if dtype in ("character varying", "varchar", "character", "char", "text"):
        return str(val).strip() if val else None
    
    # Default: string strip
    return str(val).strip() if val else val

def normalize_basic(val):
    """Fallback normalization when type info unavailable."""
    if val is None:
        return None
    if isinstance(val, float) and val.is_integer():
        return int(val)
    if isinstance(val, str):
        return val.strip()
    return val

# ============================================================
# Row Hash (Type-Aware)
# ============================================================
def compute_row_hash_typed(row_dict: Dict[str, Any], columns: List[str], col_types: Dict[str, str]) -> str:
    """Compute hash using type-aware normalization."""
    values = [str(normalize_typed(row_dict.get(c), c, col_types)) for c in columns]
    payload = "|".join(values)
    return hashlib.sha256(payload.encode("utf-8")).hexdigest()

def diff_row(excel_row: Dict[str, Any], db_row: Dict[str, Any], col_types: Dict[str, str]) -> Dict[str, Dict]:
    """
    Compare Excel vs DB row, return differing columns.
    
    Returns: {col_name: {"excel": val, "db": val}}
    """
    diffs = {}
    for col in excel_row:
        excel_val = normalize_typed(excel_row[col], col, col_types)
        db_val = normalize_typed(db_row.get(col), col, col_types)
        if excel_val != db_val:
            diffs[col] = {
                "excel": excel_row[col],
                "db": db_row.get(col)
            }
    return diffs

def compute_row_hash(row_dict: Dict[str, Any], columns: List[str]) -> str:
    """Basic hash (fallback)."""
    values = [str(normalize_basic(row_dict.get(c))) for c in columns]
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
        except Exception:
            pass

    def sheet_exists(self, name: str) -> bool:
        try:
            if self.wb:
                _ = self.wb.Worksheets(name)
                return True
        except Exception:
            pass
        return False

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
# Read Manifest
# ============================================================
def read_manifest_for_sheet(xl: ExcelBridge, sheet_name: str) -> Optional[Dict[str, Any]]:
    """Read Manifest-pure metadata without guessing."""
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
                return {
                    "RequestID": str(r.Range.Cells(1, col_map.get("RequestID", 1)).Value or ""),
                    "Schema": str(r.Range.Cells(1, col_map.get("Schema", 4)).Value or "").strip(),
                    "ObjectName": str(r.Range.Cells(1, col_map.get("ObjectName", 5)).Value or "").strip(),
                    "ObjectType": str(r.Range.Cells(1, col_map.get("ObjectType", 6)).Value or "TABLE").strip(),
                    "Mode": str(r.Range.Cells(1, col_map.get("Mode", 7)).Value or "RAW").strip(),
                    "PrimaryKeysJson": str(r.Range.Cells(1, col_map.get("PrimaryKeysJson", 32)).Value or "[]"),
                    "ColumnListJson": str(r.Range.Cells(1, col_map.get("ColumnListJson", 33)).Value or "[]"),
                    "ColumnTypesJson": str(r.Range.Cells(1, col_map.get("ColumnTypesJson", 34)).Value or "{}"),
                    "RowHashMapJson": str(r.Range.Cells(1, col_map.get("RowHashMapJson", 38)).Value or "{}"),
                    "LoadedRows": int(r.Range.Cells(1, col_map.get("LoadedRows", 12)).Value or 0),
                    "LoadedCols": int(r.Range.Cells(1, col_map.get("LoadedCols", 13)).Value or 0),
                    "StartCell": str(r.Range.Cells(1, col_map.get("StartCell", 11)).Value or "A1"),
                    "Database": str(r.Range.Cells(1, col_map.get("Database", 3)).Value or "").strip(),
                    "UserID": str(r.Range.Cells(1, col_map.get("UserID", 2)).Value or "").strip(),
                }

        return None
    except Exception as e:
        raise RuntimeError(f"Could not read manifest: {e}")

# ============================================================
# Read Excel Data
# ============================================================
def read_excel_data(sheet, start_cell: str, rows: int, cols: int) -> List[List[Any]]:
    """Read exactly the range that was loaded."""
    try:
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

        rng = sheet.Range(
            sheet.Cells(r0 + 1, c0),
            sheet.Cells(r0 + rows, c0 + cols - 1)
        )

        data = rng.Value2
        if data is None:
            return []

        if rows == 1:
            return [list(data) if isinstance(data, tuple) else [data]]
        return [list(row) if isinstance(row, tuple) else [row] for row in data]

    except Exception as e:
        raise RuntimeError(f"Could not read Excel data: {e}")

# ============================================================
# Reconstruct Rows (Type-Aware)
# ============================================================
def rows_to_dicts(columns: List[str], rows: List[List[Any]], col_types: Dict[str, str]) -> List[Dict[str, Any]]:
    """Convert rows with type-aware normalization."""
    result = []
    for row in rows:
        if len(row) != len(columns):
            continue
        result.append({columns[i]: normalize_typed(row[i], columns[i], col_types) for i in range(len(columns))})
    return result

# ============================================================
# Fetch DB Rows (Type-Aware)
# ============================================================
def fetch_db_rows(conn, schema: str, table: str, pk_cols: List[str], columns: List[str], pk_values: List[Tuple], col_types: Dict[str, str]) -> Dict[Tuple, Dict[str, Any]]:
    """Fetch rows with type-aware normalization."""
    if not pk_cols or not pk_values:
        return {}

    cur = conn.cursor(cursor_factory=psycopg2.extras.DictCursor)

    pk_list = ", ".join([f'"{pk}"' for pk in pk_cols])
    placeholders = ", ".join(["%s"] * len(pk_values))
    query = f'SELECT * FROM "{schema}"."{table}" WHERE ({pk_list}) IN ({placeholders})'

    cur.execute(query, pk_values)
    db_rows = {}
    for row in cur.fetchall():
        pk_tuple = tuple(normalize_typed(row[pk], pk, col_types) for pk in pk_cols)
        normalized_row = {k: normalize_typed(v, k, col_types) for k, v in dict(row).items()}
        db_rows[pk_tuple] = normalized_row

    cur.close()
    return db_rows

# ============================================================
# Detect Changes (Type-Aware)
# ============================================================
def row_changed(excel_row: Dict[str, Any], db_row: Dict[str, Any]) -> bool:
    """True if any column value differs (already normalized)."""
    for col, val in excel_row.items():
        if val != db_row.get(col):
            return True
    return False

def classify_changes(
    excel_rows: List[Dict[str, Any]], 
    db_rows: Dict[Tuple, Dict[str, Any]], 
    pk_cols: List[str],
    columns: List[str],
    col_types: Dict[str, str],
    stored_hashes: Dict[str, str]
) -> Tuple[List[Dict], List[Dict], int, List[str]]:
    """
    Type-aware change detection with hash concurrency check.
    Returns (inserts, updates, skipped_count, conflict_warnings).
    """
    inserts = []
    updates = []
    skipped = 0
    conflicts = []

    for excel_row in excel_rows:
        # PK-null protection
        pk_tuple = tuple(excel_row.get(pk) for pk in pk_cols)
        if any(pk is None for pk in pk_tuple):
            conflicts.append(f"Skipped row with NULL PK: {pk_tuple}")
            continue

        if pk_tuple in db_rows:
            # PK exists
            db_row = db_rows[pk_tuple]
            
            if row_changed(excel_row, db_row):
                # Hash concurrency check
                pk_key = json.dumps([excel_row.get(pk) for pk in pk_cols], ensure_ascii=False)
                stored_hash = stored_hashes.get(pk_key)
                current_db_hash = compute_row_hash_typed(db_row, columns, col_types)
                
                if stored_hash and stored_hash != current_db_hash:
                    # Structured conflict collection
                    diff_columns = diff_row(excel_row, db_row, col_types)
                    conflicts.append({
                        "pk": pk_tuple,
                        "pk_cols": pk_cols,
                        "excel_row": dict(excel_row),  # Copy
                        "db_row": dict(db_row),        # Copy
                        "diff_columns": diff_columns,
                        "reason": "DB_CHANGED_SINCE_LOAD"
                    })
                else:
                    # Safe to update
                    updates.append({
                        "pk": pk_tuple,
                        "data": excel_row,
                        "prev_hash": current_db_hash
                    })
                continue  # Skip this row
            
            # Check if values changed
            if not row_changed(excel_row, db_row):
                skipped += 1
                continue

            updates.append(excel_row)
        else:
            # PK missing in DB
            inserts.append(excel_row)

    return inserts, updates, skipped, conflicts

# ============================================================
# Generate SQL
# ============================================================
def generate_update_sql(schema: str, table: str, pk_cols: List[str], row: Dict[str, Any]) -> Tuple[str, List[Any]]:
    """Generate UPDATE statement."""
    non_pk_cols = [c for c in row.keys() if c not in pk_cols]
    set_clause = ", ".join([f'"{col}" = %s' for col in non_pk_cols])
    where_clause = " AND ".join([f'"{pk}" = %s' for pk in pk_cols])
    sql = f'UPDATE "{schema}"."{table}" SET {set_clause} WHERE {where_clause}'
    params = [row[c] for c in non_pk_cols] + [row[pk] for pk in pk_cols]
    return sql, params

def generate_insert_sql(schema: str, table: str, row: Dict[str, Any]) -> Tuple[str, List[Any]]:
    """Generate INSERT statement."""
    cols = list(row.keys())
    col_list = ", ".join([f'"{c}"' for c in cols])
    val_placeholders = ", ".join(["%s"] * len(cols))
    sql = f'INSERT INTO "{schema}"."{table}" ({col_list}) VALUES ({val_placeholders})'
    params = [row[c] for c in cols]
    return sql, params

# ============================================================
# Execute Transaction
# ============================================================
def execute_saves(conn, inserts: List[Tuple[str, List[Any]]], updates: List[Tuple[str, List[Any]]]) -> None:
    """Execute all INSERT/UPDATE in one transaction."""
    cur = conn.cursor()
    try:
        for sql, params in inserts + updates:
            cur.execute(sql, params)
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        cur.close()

# ============================================================
# Write Save Result
# ============================================================
def write_save_result(
    xl: ExcelBridge,
    sheet_name: str,
    parent_request_id: str,
    user_id: str,
    database: str,
    schema: str,
    obj: str,
    insert_count: int,
    update_count: int,
    skip_count: int,
    conflicts: List,
    conflicts_resolved: int = 0,
    conflicts_skipped: int = 0
):
    """
    Write SAVE event to Manifest with conflict outcomes.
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
        req_id = str(uuid.uuid4())
        now = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        
        # Conflict outcome tracking
        decomp_json = {
            "Inserts": insert_count,
            "Updates": update_count,
            "Skipped": skip_count,
            "ConflictsDetected": len(conflicts),
            "ConflictsResolved": conflicts_resolved,
            "ConflictsSkipped": conflicts_skipped,
            "ConflictPolicy": "USER_DECISION" if conflicts else "NONE"
        }
        
        lr.Range.Cells(1, col_map.get("RequestID", 1)).Value = req_id
        lr.Range.Cells(1, col_map.get("UserID", 2)).Value = user_id
        lr.Range.Cells(1, col_map.get("Database", 3)).Value = database
        lr.Range.Cells(1, col_map.get("Schema", 4)).Value = schema
        lr.Range.Cells(1, col_map.get("ObjectName", 5)).Value = obj
        lr.Range.Cells(1, col_map.get("SheetName", 10)).Value = sheet_name
        lr.Range.Cells(1, col_map.get("LastRefreshStamp", 15)).Value = now
        lr.Range.Cells(1, col_map.get("Status", 16)).Value = "SAVED"
        lr.Range.Cells(1, col_map.get("DecompJson", 29)).Value = json.dumps(decomp_json, ensure_ascii=False)
        lr.Range.Cells(1, col_map.get("ActionType", 35)).Value = "SAVE"
        lr.Range.Cells(1, col_map.get("ParentRequestID", 36)).Value = parent_request_id

    except Exception:
        pass

# ============================================================
# MAIN UI
# ============================================================
class SaveDataUI(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Save Data to Database")
        self.resize(600, 400)

        self.xl = ExcelBridge()

        layout = QVBoxLayout(self)
        layout.addWidget(QLabel("<b>Save Data</b>"))

        self.txt_log = QTextEdit()
        self.txt_log.setReadOnly(True)
        layout.addWidget(self.txt_log)

        self.pbar = QProgressBar()
        layout.addWidget(self.pbar)

        self.btn_save = QPushButton("Save Active Sheet")
        self.btn_save.clicked.connect(self._on_save)
        layout.addWidget(self.btn_save)

        self.btn_close = QPushButton("Close")
        self.btn_close.clicked.connect(self.close)
        layout.addWidget(self.btn_close)

    def _log(self, text: str):
        if log: log.info(text)
        self.txt_log.append(text)
        QApplication.processEvents()

    def _on_save(self):
        """Main save logic with full feature set."""
        try:
            if not self.xl.wb:
                raise RuntimeError("No active Excel workbook.")

            active_sheet_name = str(self.xl.excel.ActiveSheet.Name or "").strip()
            if not active_sheet_name:
                raise RuntimeError("No active sheet.")

            self._log(f"Active Sheet: {active_sheet_name}")
            self.pbar.setValue(10)

            # Read Manifest (no guessing)
            manifest = read_manifest_for_sheet(self.xl, active_sheet_name)
            if not manifest:
                raise RuntimeError(f"No manifest found for sheet '{active_sheet_name}'. Load data first.")

            # Safety guards
            mode = manifest["Mode"].upper()
            if mode != "RAW":
                raise RuntimeError(f"Cannot save data loaded in {mode} mode. SaveData only supports RAW mode.")

            object_type = manifest["ObjectType"].upper()
            if object_type == "VIEW":
                raise RuntimeError("Cannot save to VIEWs. SaveData only supports TABLEs.")

            parent_request_id = manifest["RequestID"]
            schema = manifest["Schema"]
            object_name = manifest["ObjectName"]
            pk_cols = json.loads(manifest["PrimaryKeysJson"])  # Never recompute
            columns = json.loads(manifest["ColumnListJson"])  # Never recompute
            col_types = json.loads(manifest["ColumnTypesJson"])  # Type governance
            stored_hashes = json.loads(manifest["RowHashMapJson"])
            loaded_rows = manifest["LoadedRows"]
            loaded_cols = manifest["LoadedCols"]
            start_cell = manifest["StartCell"]
            database = manifest["Database"]
            user_id = manifest["UserID"]

            self._log(f"Object: {schema}.{object_name}")
            self._log(f"Primary Keys: {pk_cols}")
            self._log(f"Column Types: {len(col_types)} mapped")
            self._log(f"Hashes loaded: {len(stored_hashes)} rows")
            self.pbar.setValue(20)

            if not pk_cols:
                raise RuntimeError("No primary keys defined. Cannot save without PK.")

            # Read Excel data
            ws = self.xl.get_sheet(active_sheet_name)
            excel_data = read_excel_data(ws, start_cell, loaded_rows, loaded_cols)
            self._log(f"Read {len(excel_data)} rows from Excel")
            self.pbar.setValue(30)

            # Convert with type-aware normalization
            excel_rows = rows_to_dicts(columns, excel_data, col_types)
            self._log(f"Reconstructed {len(excel_rows)} row dicts (type-aware)")
            self.pbar.setValue(40)

            # Connect to DB
            from LoadData import APP_CFG, cfg_server
            conn = psycopg2.connect(
                host=APP_CFG.get("DB", {}).get("HOST", cfg_server()),
                port=APP_CFG.get("DB", {}).get("PORT", 5432),
                user=APP_CFG.get("DB", {}).get("USER", ""),
                password=APP_CFG.get("DB", {}).get("PASSWORD", ""),
                database=database,
                connect_timeout=30
            )

            # Fetch DB rows (type-aware)
            pk_values = []
            for row in excel_rows:
                pk_tuple = tuple(row.get(pk) for pk in pk_cols)
                if not any(pk is None for pk in pk_tuple):
                    pk_values.append(pk_tuple)
            
            db_rows = fetch_db_rows(conn, schema, object_name, pk_cols, columns, pk_values, col_types)
            self._log(f"Fetched {len(db_rows)} existing DB rows")
            self.pbar.setValue(50)

            # Type-aware change detection
            inserts, updates, skipped, conflicts = classify_changes(
                excel_rows, db_rows, pk_cols, columns, col_types, stored_hashes
            )
            
            # Conflict Resolution UI
            conflicts_resolved = 0
            conflicts_skipped = 0
            
            if conflicts:
                self._log(f"⚠️ {len(conflicts)} conflicts detected - launching resolution dialog...")
                
                try:
                    from ConflictResolutionDialog import ConflictResolutionDialog
                    from PySide6.QtWidgets import QDialog
                    
                    dialog = ConflictResolutionDialog(conflicts, pk_cols, col_types, self)
                    result = dialog.exec()
                    
                    if result == QDialog.Rejected:
                        # User cancelled
                        QMessageBox.information(
                            self, POPUP_TITLE,
                            "Save cancelled due to unresolved conflicts.\n\n"
                            "No changes were made to the database."
                        )
                        self._log("❌ Save cancelled by user (conflicts)")
                        return
                    
                    # Apply resolutions
                    resolutions = dialog.get_resolutions()
                    
                    for resolution in resolutions:
                        decision = resolution["decision"]
                        conflict = resolution["conflict"]
                        
                        if decision == "OVERWRITE":
                            # Add to updates list
                            updates.append(conflict["excel_row"])
                            conflicts_resolved += 1
                            self._log(f"✓ Conflict resolved: PK {conflict['pk']} - Overwriting DB")
                        elif decision == "KEEP_DB":
                            # Do nothing, DB wins
                            conflicts_resolved += 1
                            self._log(f"✓ Conflict resolved: PK {conflict['pk']} - Keeping DB")
                        elif decision == "SKIP":
                            conflicts_skipped += 1
                            self._log(f"○ Conflict skipped: PK {conflict['pk']}")
                    
                    self._log(f"Conflicts: {len(conflicts)} detected, {conflicts_resolved} resolved, {conflicts_skipped} skipped")
                    
                except ImportError:
                    QMessageBox.critical(
                        self, POPUP_TITLE,
                        "ConflictResolutionDialog.py not found.\n\n"
                        "Please ensure ConflictResolutionDialog.py is in the same directory."
                    )
                    return
            
            self._log(f"Changes: {len(inserts)} INSERT, {len(updates)} UPDATE, {skipped} SKIP")
            
            total_changes = len(inserts) + len(updates)
            if total_changes == 0:
                QMessageBox.information(self, POPUP_TITLE, "No changes to save.")
                self._log("No changes detected")
                return
            
            self.pbar.setValue(60)

            # Generate SQL
            insert_sqls = [generate_insert_sql(schema, object_name, row) for row in inserts]
            update_sqls = [generate_update_sql(schema, object_name, pk_cols, row) for row in updates]
            self._log(f"Generated {len(insert_sqls) + len(update_sqls)} SQL statements")
            self.pbar.setValue(70)

            # Execute transaction
            if insert_sqls or update_sqls:
                execute_saves(conn, insert_sqls, update_sqls)
                self._log("✅ Transaction committed")
            else:
                self._log("No changes to save")

            self.pbar.setValue(90)

            # Write SAVE event
            write_save_result(
                self.xl, active_sheet_name, parent_request_id, user_id, database, schema, object_name,
                len(inserts), len(updates), skipped, conflicts, conflicts_resolved, conflicts_skipped
            )

            conn.close()
            self.pbar.setValue(100)

            QMessageBox.information(
                self, POPUP_TITLE,
                f"Save Complete\n\nInserted: {len(inserts)}\nUpdated: {len(updates)}\nSkipped: {skipped}\n\nConflicts Prevented: {len(conflicts)}"
            )

        except Exception as e:
            QMessageBox.critical(self, POPUP_TITLE, f"Save failed:\n\n{e}")
            self._log(f"❌ ERROR: {e}")
            self.pbar.setValue(0)

# ============================================================
# MAIN
# ============================================================
def main():
    app = QApplication(sys.argv)
    ui = SaveDataUI()
    ui.show()
    sys.exit(app.exec())

if __name__ == "__main__":
    main()
