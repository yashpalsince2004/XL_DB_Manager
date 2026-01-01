"""
========================================================
LoadData.py — GM Yash (Single-File Reference)
========================================================

PURPOSE
-------
Load data from PostgreSQL into Excel using a guided UI:
- User selects object (table/view), columns, filters, sort, aggregation, pivot
- Program builds SQL (RAW / AGG / PIVOT), executes it, writes to Excel
- Program writes a Manifest row that is the single source of truth for Refresh
- Program supports Variants (Load/Save) + TempDefault behavior for unsaved changes

GOVERNING RULES (project Goal.txt)
---------------------------------
- NO hardcoding: all settings config-driven (paths, server, UI)
- Excel NEVER closes or restarts
- Python UI runs detached and closes after completion
- Every activity shows progress + summary (records/time/errors)
- Popup title must be: "contact gm +17735402952"
- All files/logs/outputs under: C:\\scp

HIGH-LEVEL FLOW (pipeline)
--------------------------
1) UI Builder
   - Shows objects, columns, selection panels, filter grid, mode (RAW/AGG/PIVOT)
   - Captures user intent (display cols, filter cols, filter text, sort/agg, pivot)

2) Context Builder (single source of truth)
   Input : current UI selections
   Output: ContextJson (dict) stored in Manifest + used for Variants + Refresh

3) Variant Manager
   - Load Variant → apply ContextJson to UI
   - Save Variant → persist ContextJson (with overwrite rules)
   - TempDefault rule → if user changes after loading a variant and then loads data,
     effective variant becomes TempDefault (so loaded variant is not silently corrupted)

4) Query Builder
   Input : ContextJson
   Output: SQL parts + final SQL strings
           - SelectClause / FromClause / WhereClause / GroupByClause / OrderByClause
           - PivotBuild / PivotSourceSQL / PivotInList / PivotColumn / PivotValue / PivotAgg
           - ExecutableSQL (param or literal) + SqlPG (copy/paste runnable)

5) SQL Executor
   Input : SQL + params + connection context
   Output: rows + column metadata + execution stats

6) Excel Writer
   Input : rows + target sheet + start cell
   Output: data pasted into Excel (no formatting changes beyond necessary write)

7) Manifest Writer (Refresh authority)
   Input : ContextJson + SQL decomposition + stats + target sheet info
   Output: one manifest row per (UserID, Object, Sheet) load

REFRESH / SAVE (future work)
----------------------------
- RefreshData.py will read Manifest → rebuild SQL → reload Excel exactly
- SaveData.py will use Manifest/Context to determine keys and push edits safely

DEBUG NAVIGATION (quick)
------------------------
- UI / events:                search "SECTION 3 — UI"
- ContextJson construction:    search "SECTION 4 — CONTEXT"
- Variant load/save logic:     search "SECTION 5 — VARIANTS"
- SQL build/decomposition:     search "SECTION 6 — QUERY BUILDER"
- SQL execution:              search "SECTION 7 — SQL"
- Excel write:                search "SECTION 8 — EXCEL WRITE"
- Manifest write:             search "SECTION 9 — MANIFEST"

========================================================
"""
# ============================================================
# SECTION 1 — IMPORTS & GLOBAL CONSTANTS
# ============================================================

import os
import sys
import json
import uuid
import datetime as dt
import re
import traceback
import traceback
import hashlib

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
log = logger.setup_logging("LoadData") if logger else DummyLogger()



from typing import Any, Dict, List, Optional, Tuple

# Database
import psycopg2
import psycopg2.extras

# Excel
try:
    import win32com.client as win32
except ImportError:
    # Mock for non-Windows systems (Mac/Linux) to allow DB logic testing
    class MockWin32:
        def GetActiveObject(self, name):
            raise RuntimeError("Excel automation is not supported on this OS.")
    win32 = MockWin32()

from PySide6.QtCore import Qt, QMimeData, QByteArray
from PySide6.QtNetwork import QLocalServer, QLocalSocket
from PySide6.QtGui import QDrag, QFont
from PySide6.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout, QGridLayout,
    QLabel, QLineEdit, QListWidget, QListWidgetItem, QPushButton,
    QTextEdit, QMessageBox, QProgressBar, QTableWidget, QTableWidgetItem,
    QHeaderView, QGroupBox, QComboBox, QRadioButton, QButtonGroup,
    QInputDialog, QTabWidget, QSplitter, QSizePolicy, QCompleter, QDialog
)

# Custom QLineEdit that shows all completions on focus
class SearchableLineEdit(QLineEdit):
    def focusInEvent(self, event):
        super().focusInEvent(event)
        if self.completer():
            self.completer().setCompletionPrefix("")
            self.completer().complete()

# ============================================================
# PROJECT RULES / CONSTANTS
# ============================================================
POPUP_TITLE = "Yash System"
ROOT_PATH = r"C:\scp"
GM_SHEET_NAME = "gm"
MANIFEST_TABLE_NAME = "tblGM_LoadManifest"
VARIANT_TABLE = "GM_LoadVariant"

DEFAULT_SERVER = "LPT287-US"
DEFAULT_MAX_ROW = 1_000_000
DEFAULT_MAX_CELL = 10_000_000
DEFAULT_START_CELL = "A1"

# ============================================================
# EXCEL -> PYTHON CONTEXT  |  PYTHON -> EXCEL RESULT
# ============================================================
LOAD_CONTEXT_PATH = r"C:\scp\temp\load_context.json"
LOAD_RESULT_PATH  = r"C:\scp\temp\load_result.json"

LAST_VARIANT_PATH = r"C:\scp\temp\last_variant.json"

def _lv_key(user_id: str, database: str, schema: str, obj: str) -> str:
    return f"{user_id}|{database}|{schema}|{obj}".upper()

def load_last_variant(user_id: str, database: str, schema: str, obj: str) -> str:
    try:
        if not os.path.exists(LAST_VARIANT_PATH):
            return ""
        with open(LAST_VARIANT_PATH, "r", encoding="utf-8") as f:
            d = json.load(f) or {}
        return str(d.get(_lv_key(user_id, database, schema, obj), "") or "")
    except Exception:
        return ""

def save_last_variant(user_id: str, database: str, schema: str, obj: str, variant_name: str) -> None:
    try:
        os.makedirs(os.path.dirname(LAST_VARIANT_PATH), exist_ok=True)
        d = {}
        if os.path.exists(LAST_VARIANT_PATH):
            try:
                with open(LAST_VARIANT_PATH, "r", encoding="utf-8") as f:
                    d = json.load(f) or {}
            except Exception:
                d = {}
        d[_lv_key(user_id, database, schema, obj)] = str(variant_name or "")
        with open(LAST_VARIANT_PATH, "w", encoding="utf-8") as f:
            json.dump(d, f, ensure_ascii=False, indent=2)
    except Exception:
        pass
LOCK_FILE = r"C:\scp\temp\LoadData.lock"

def _variant_fingerprint(ctx: Dict[str, Any]) -> str:
    """Stable fingerprint for variant-relevant UI state (excludes SQL/runtime)."""
    try:
        if not isinstance(ctx, dict):
            ctx = {}
        ctx2 = dict(ctx)
        ctx2.pop("SQL", None)
        payload = json.dumps(ctx2, sort_keys=True, ensure_ascii=False, separators=(",", ":"))
        return hashlib.sha256(payload.encode("utf-8")).hexdigest()
    except Exception:
        return ""




def _ensure_dir(path: str) -> None:
    d = os.path.dirname(path)
    if d and not os.path.exists(d):
        os.makedirs(d, exist_ok=True)

def read_load_context() -> Dict[str, Any]:
    """Read context written by Excel macro (optional). Never raises."""
    try:
        if os.path.exists(LOAD_CONTEXT_PATH):
            with open(LOAD_CONTEXT_PATH, "r", encoding="utf-8") as f:
                obj = json.load(f)
                return obj if isinstance(obj, dict) else {}
    except Exception:
        pass
    return {}

def write_load_result(status: str, message: str, payload: Optional[Dict[str, Any]] = None) -> None:
    """Write result JSON for Excel macro to display final message."""
    try:
        _ensure_dir(LOAD_RESULT_PATH)
        out = {
            "Status": str(status).upper(),
            "Message": str(message),
            "TimeStamp": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }
        if isinstance(payload, dict):
            out.update(payload)
        with open(LOAD_RESULT_PATH, "w", encoding="utf-8") as f:
            json.dump(out, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


# Header highlight (CokeRed configurable later)
HEADER_COLOR_RGB = 220 + (0 << 8) + (0 << 16)

MIME_FIELD = "application/x-gm-field"

AGG_MAP_UI_TO_SQL = {
    "None": "NONE",
    "Sum": "SUM",
    "Avg": "AVG",
    "Count": "COUNT",
    "Min": "MIN",
    "Max": "MAX",
}
SORT_DIRS = ["None", "ASC", "DESC"]


# ============================================================
# SECTION 2 — CONFIG & APP SETTINGS
# ============================================================

def safe_load_app_config() -> Dict[str, Any]:
    """Load application configuration from config file"""
    from logger import app_root
    
    base_dir = app_root()
    
    paths = [
        os.path.join(base_dir, "config", "app_config.json"), # Local: script_dir/config
        os.path.join(base_dir, "..", "config", "app_config.json"), # Deployment: bin/../config
        r"C:\scp\config\app_config.json" # Global fallback
    ]
    for path in paths:
        if os.path.exists(path):
            try:
                with open(path, "r", encoding="utf-8") as f:
                    return json.load(f)
            except Exception:
                pass
    return {}


APP_CFG = safe_load_app_config()


def cfg_server() -> str:
    s = DEFAULT_SERVER
    if isinstance(APP_CFG.get("Server"), dict):
        s = APP_CFG["Server"].get("Host", s)
    elif isinstance(APP_CFG.get("Server"), str):
        s = APP_CFG.get("Server", s)
    return s


def cfg_limits() -> Tuple[int, int]:
    mr, mc = DEFAULT_MAX_ROW, DEFAULT_MAX_CELL
    limits = APP_CFG.get("Limits", {})
    if isinstance(limits, dict):
        try:
            mr = int(limits.get("MaxRowCount", mr))
        except Exception:
            pass
        try:
            mc = int(limits.get("MaxCellCount", mc))
        except Exception:
            pass
    return mr, mc


MAX_ROW, MAX_CELL = cfg_limits()


# ============================================================
# SECTION 3 — EXCEL BRIDGE
# Connects to Excel and manages sheet operations
# ============================================================

class ExcelBridge:
    def __init__(self):
        self.excel = None
        self.wb = None
        try:
            self.excel = self._attach_excel()
            self.wb = self.excel.ActiveWorkbook
        except Exception:
             # On Mac or if Excel is closed, we still want to open the UI to test DB logic
             pass

    def _attach_excel(self):
        try:
            return win32.GetActiveObject("Excel.Application")
        except Exception:
            # raise RuntimeError("Excel is not available. Please open Excel first.")
            return None

    def status(self, text: str):
        try:
            if self.excel:
                self.excel.StatusBar = text
        except Exception:
            pass

    def safe_toggles(self, on: bool):
        try:
            if self.excel:
                self.excel.ScreenUpdating = on
                self.excel.EnableEvents = on
                self.excel.DisplayAlerts = on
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

    def ensure_sheet(self, name: str):
        try:
            if self.wb:
                return self.wb.Worksheets(name)
            # Cannot actually add sheet if no Excel, but let's fail gracefully later
        except Exception:
            # ws = self.wb.Worksheets.Add(After=self.wb.Worksheets(self.wb.Worksheets.Count))
            # ws.Name = name
            # return ws
            pass
        return None

    def run_macro_if_exists(self, macro_name: str) -> bool:
        try:
            if self.excel:
                self.excel.Run(macro_name)
                return True
        except Exception:
            return False

    def get_session_from_gm(self) -> Dict[str, Any]:
        # If Excel is missing, return a dummy session for testing on Mac
        if not self.wb or not self.sheet_exists(GM_SHEET_NAME):
            # Check if we are running on Mac/without Excel to allow fallback
            # raise RuntimeError("Sheet 'gm' not found in active workbook.")
             return {
                "Flag": 1,
                "Database": APP_CFG.get("DB", {}).get("Database", "TestDB"), # Use config or dummy
                "UserID": "mac_user",
            }
            
        gm = self.get_sheet(GM_SHEET_NAME)
        flag = gm.Range("A2").Value
        db = gm.Range("D2").Value
        user = gm.Range("B2").Value
        return {
            "Flag": int(flag) if flag else 0,
            "Database": str(db).strip() if db else "",
            "UserID": str(user).strip() if user else "gm",
        }

# ============================================================
# SECTION 4 — SQL CLIENT
# Manages PostgreSQL connections and executes queries
# ============================================================

class SqlClient:
    def __init__(self, server: str, database: str):
        self.server = server
        self.database = database
        # Fallback defaults if config is missing
        self.db_host = APP_CFG.get("DB", {}).get("HOST", server)
        self.server_cfg = {
            "HOST": APP_CFG.get("DB", {}).get("HOST", server),
            "PORT": APP_CFG.get("DB", {}).get("PORT", 5432),
            "USER": APP_CFG.get("DB", {}).get("USER", ""),
            "PASSWORD": APP_CFG.get("DB", {}).get("PASSWORD", ""),
        }

    def connect(self):
        """Return a new psycopg2 connection."""
        return psycopg2.connect(
            host=self.server_cfg["HOST"],
            port=self.server_cfg["PORT"],
            user=self.server_cfg["USER"],
            password=self.server_cfg["PASSWORD"],
            database=self.database,
            connect_timeout=30,  # Increased from default 10 to 30 seconds
            options='-c statement_timeout=300000'  # 5 minutes query timeout
        )

    def list_objects(self) -> List[Tuple[str, str, str]]:
        cn = self.connect()
        cur = cn.cursor()
        cur.execute(
            """
            SELECT table_schema, table_name, table_type
            FROM information_schema.tables
            WHERE table_type IN ('BASE TABLE','VIEW')
              AND table_schema NOT IN ('information_schema', 'pg_catalog')
            ORDER BY table_name
        """
        )
        out = []
        for schema, name, ttype in cur.fetchall():
            out.append((schema, name, "TABLE" if ttype == "BASE TABLE" else "VIEW"))
        cur.close()
        cn.close()
        return out

    def list_columns(self, schema: str, obj: str) -> List[str]:
        cn = self.connect()
        cur = cn.cursor()
        cur.execute(
            """
            SELECT column_name
            FROM information_schema.columns
            WHERE table_schema=%s AND lower(table_name)=lower(%s)
            ORDER BY ordinal_position
        """,
            (schema, obj),
        )
        cols = [r[0] for r in cur.fetchall()]
        cur.close()
        cn.close()
        return cols

    def primary_keys(self, schema: str, obj: str) -> List[str]:
        """
        SELECT all PRIMARY KEY columns for a table/view in PG.
        Uses information_schema.
        """
        cn = self.connect()
        cur = cn.cursor()
        cur.execute(
            """
            SELECT c.column_name
            FROM   information_schema.table_constraints tc
            JOIN   information_schema.constraint_column_usage AS ccu
                   USING (constraint_schema, constraint_name)
            JOIN   information_schema.columns AS c
                   ON c.table_schema = tc.constraint_schema
                  AND tc.table_name = c.table_name
                  AND ccu.column_name = c.column_name
            WHERE  tc.constraint_type = 'PRIMARY KEY'
              AND  tc.table_schema = %s
              AND  tc.table_name = %s
            ORDER BY c.ordinal_position
            """,
            (schema, obj),
        )
        rows = cur.fetchall()
        cur.close()
        cn.close()
        return [r[0] for r in rows]

    def column_types(self, schema: str, obj: str) -> Dict[str, str]:
        """Fetch column name to data type mapping for type-aware operations"""
        cn = self.connect()
        cur = cn.cursor()
        cur.execute(
            """
            SELECT column_name, data_type
            FROM information_schema.columns
            WHERE table_schema = %s
              AND table_name = %s
            ORDER BY ordinal_position
            """,
            (schema, obj),
        )
        out = {name: dtype for name, dtype in cur.fetchall()}
        cur.close()
        cn.close()
        return out

# ============================================================
    # SECTION 5 — VARIANT MANAGEMENT
    # ============================================================

    def ensure_variant_table(self):
        cn = self.connect()
        cur = cn.cursor()
        cur.execute(
            f"""
            CREATE TABLE IF NOT EXISTS {VARIANT_TABLE} (
                VariantID      SERIAL PRIMARY KEY,
                UserID         VARCHAR(100) NOT NULL,
                DatabaseName   VARCHAR(128) NOT NULL,
                SchemaName     VARCHAR(128) NOT NULL,
                ObjectName     VARCHAR(128) NOT NULL,
                ObjectType     VARCHAR(10)  NOT NULL,
                VariantName    VARCHAR(200) NOT NULL,
                ContextJson    TEXT NOT NULL,
                CreatedBy      VARCHAR(100) NOT NULL,
                CreatedStamp   TIMESTAMP     NOT NULL DEFAULT NOW(),
                ChangedBy      VARCHAR(100) NULL,
                ChangedStamp   TIMESTAMP     NULL,
                CONSTRAINT UQ_{VARIANT_TABLE}
                UNIQUE (UserID, DatabaseName, SchemaName, ObjectName, VariantName)
            )
        """
        )
        cn.commit()
        cur.close()
        cn.close()

    def save_variant(
        self,
        user_id: str,
        schema: str,
        obj: str,
        obj_type: str,
        variant_name: str,
        ctx: Dict[str, Any],
    ):
        self.ensure_variant_table()
        cn = self.connect()
        cur = cn.cursor()
        ctx_json = json.dumps(ctx, ensure_ascii=False)

        cur.execute(
            f"""
            INSERT INTO {VARIANT_TABLE} (UserID, DatabaseName, SchemaName, ObjectName, ObjectType, VariantName, ContextJson, CreatedBy, CreatedStamp)
            VALUES (%s, %s, %s, %s, %s, %s, %s, %s, NOW())
            ON CONFLICT (UserID, DatabaseName, SchemaName, ObjectName, VariantName)
            DO UPDATE SET
                ObjectType   = EXCLUDED.ObjectType,
                ContextJson  = EXCLUDED.ContextJson,
                ChangedBy    = EXCLUDED.CreatedBy,
                ChangedStamp = NOW();
            """,
            (user_id, self.database, schema, obj, obj_type, variant_name, ctx_json, user_id)
        )
        cn.commit()
        cur.close()
        cn.close()

    def list_variants(self, user_id: str, schema: str, obj: str) -> List[str]:
        self.ensure_variant_table()
        cn = self.connect()
        cur = cn.cursor()
        cur.execute(
            f"""
            SELECT VariantName
            FROM {VARIANT_TABLE}
            WHERE UserID=%s AND DatabaseName=%s AND SchemaName=%s AND ObjectName=%s
            ORDER BY VariantName
        """,
            (user_id, self.database, schema, obj),
        )
        rows = [r[0] for r in cur.fetchall()]
        cur.close()
        cn.close()
        return rows

    def exec_query_pg(self, sql: str, params: List[Any]) -> Tuple[List[Tuple], List[str]]:
        """
        Execute generic SQL query and return (rows, column_names).
        Used by LoadData _on_load_data.
        """
        cn = self.connect()
        cur = cn.cursor()
        cur.execute(sql, params)
        
        # Get headers
        headers = [desc[0] for desc in cur.description] if cur.description else []
        
        # Get rows
        rows = cur.fetchall()
        
        cur.close()
        cn.close()
        return rows, headers


    def variant_exists(self, user_id: str, schema: str, obj: str, variant_name: str) -> bool:
        """True if variant exists for (UserID, Database, Schema, Object, VariantName)."""
        self.ensure_variant_table()
        cn = self.connect()
        cur = cn.cursor()
        cur.execute(
            f"""
            SELECT 1
            FROM {VARIANT_TABLE}
            WHERE UserID=%s AND DatabaseName=%s AND SchemaName=%s AND ObjectName=%s AND VariantName=%s
            LIMIT 1
        """,
            (user_id, self.database, schema, obj, variant_name),
        )
        ok = cur.fetchone() is not None
        cur.close()
        cn.close()
        return ok

    def load_variant(self, user_id: str, schema: str, obj: str, variant_name: str) -> Dict[str, Any]:
        cn = self.connect()
        cur = cn.cursor()
        cur.execute(
            f"""
            SELECT ContextJson
            FROM {VARIANT_TABLE}
            WHERE UserID=%s AND DatabaseName=%s AND SchemaName=%s AND ObjectName=%s AND VariantName=%s
        """,
            (user_id, self.database, schema, obj, variant_name),
        )
        row = cur.fetchone()
        cur.close()
        cn.close()
        if not row:
            raise RuntimeError("Variant not found.")
        return json.loads(row[0] or "{}")

    def find_table_schema(self, table: str) -> Optional[str]:
        """Find the schema for a given table name (case insensitive matching)"""
        cn = self.connect()
        cur = cn.cursor()
        cur.execute("""
            SELECT table_schema 
            FROM information_schema.tables 
            WHERE lower(table_name) = lower(%s)
            LIMIT 1
        """, (table,))
        res = cur.fetchone()
        cur.close()
        cn.close()
        return res[0] if res else None

    def upload_data(self, table: str, columns: List[str], rows: List[List[Any]]) -> None:
        """Upload raw data to table using execute_values. Auto-creates table if missing."""
        if not rows:
            return
        
        # Quote identifiers - EXPLICITLY use public schema
        safe_table = f'"public"."{table}"'
        safe_cols = ", ".join([f'"{c}"' for c in columns])
        
        cn = self.connect()
        cur = cn.cursor()
        try:
            # 1. Check if table exists (or just try CREATE IF NOT EXISTS)
            # We use TEXT for all columns to be safe generic loader
            col_defs = ", ".join([f'"{c}" TEXT' for c in columns])
            create_q = f'CREATE TABLE IF NOT EXISTS {safe_table} ({col_defs})'
            cur.execute(create_q)
            
            # 2. Clear existing data (TRUNCATE if exists, otherwise skip)
            try:
                cur.execute(f'TRUNCATE TABLE {safe_table}')
            except Exception:
                # Table might not exist yet, ignore
                pass
            
            # 3. Insert
            query = f"INSERT INTO {safe_table} ({safe_cols}) VALUES %s"
            psycopg2.extras.execute_values(cur, query, rows)
            cn.commit()
        except Exception:
            cn.rollback()
            raise
        finally:
            cur.close()
            cn.close()

# ============================================================
# SECTION 5.5 — AUTHENTICATION
# ============================================================
class LoginDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Database Login")
        self.setFixedSize(300, 180)
        self.setModal(True)

        layout = QVBoxLayout(self)
        
        # Database Name
        h0 = QHBoxLayout()
        h0.addWidget(QLabel("Database:"))
        self.txt_db = QLineEdit()
        self.txt_db.setPlaceholderText("projectplan2026")
        self.txt_db.setText(APP_CFG.get("DB", {}).get("NAME", ""))
        h0.addWidget(self.txt_db)
        layout.addLayout(h0)
        
        # Username
        h1 = QHBoxLayout()
        h1.addWidget(QLabel("DB User:"))
        self.txt_user = QLineEdit()
        self.txt_user.setPlaceholderText("postgres")
        # Pre-fill from config if exists
        self.txt_user.setText(APP_CFG.get("DB", {}).get("USER", ""))
        h1.addWidget(self.txt_user)
        layout.addLayout(h1)

        # Password
        h2 = QHBoxLayout()
        h2.addWidget(QLabel("DB Pass:"))
        self.txt_pass = QLineEdit()
        self.txt_pass.setEchoMode(QLineEdit.Password)
        self.txt_pass.setText(APP_CFG.get("DB", {}).get("PASSWORD", ""))
        h2.addWidget(self.txt_pass)
        layout.addLayout(h2)

        # Buttons
        h3 = QHBoxLayout()
        self.btn_login = QPushButton("Login")
        self.btn_login.clicked.connect(self._do_login)
        self.btn_cancel = QPushButton("Cancel")
        self.btn_cancel.clicked.connect(self.reject)
        h3.addWidget(self.btn_login)
        h3.addWidget(self.btn_cancel)
        layout.addLayout(h3)

    def _do_login(self):
        u = self.txt_user.text().strip()
        p = self.txt_pass.text().strip()
        db = self.txt_db.text().strip()
        
        if not u:
            QMessageBox.warning(self, "Validation", "Username is required")
            return
        
        if not db:
            QMessageBox.warning(self, "Validation", "Database name is required")
            return
            
        # Test Connection
        server = cfg_server()

        try:
            # Attempt connect to the specified database
            cn = psycopg2.connect(
                host=APP_CFG.get("DB", {}).get("HOST", server),
                port=APP_CFG.get("DB", {}).get("PORT", 5432),
                user=u,
                password=p,
                dbname=db,
                connect_timeout=5
            )
            cn.close()
            
            # If success, update Global Config
            if "DB" not in APP_CFG:
                APP_CFG["DB"] = {}
            APP_CFG["DB"]["USER"] = u
            APP_CFG["DB"]["PASSWORD"] = p
            APP_CFG["DB"]["NAME"] = db
            
            self.accept()
            
        except Exception as e:
            QMessageBox.critical(self, "Login Failed", f"Could not connect:\n{e}")

# ============================================================
# SECTION 6 — MANIFEST MANAGEMENT
# Persists load history and acts as source of truth for Refresh
# ============================================================

class ManifestManager:
    HEADERS = [
        "RequestID",
        "UserID",
        "Database",
        "Schema",
        "ObjectName",
        "ObjectType",
        "Mode",
        "VariantName",
        "ContextJson",
        "SheetName",
        "StartCell",
        "LoadedRows",
        "LoadedCols",
        "LoadStamp",
        "LastRefreshStamp",
        "Status",
        "ExecutableSQL",
        "SqlPG",
        "SelectClause",
        "FromClause",
        "WhereClause",
        "GroupByClause",
        "OrderByClause",
        "PivotBuild",
        "PivotSourceSQL",
        "PivotInList",
        "PivotColumn",
        "PivotValue",
        "PivotAgg",
        "ParamsJson",
        "DecompJson",
        # SaveData metadata
        "PrimaryKeysJson",
        "ColumnListJson",
        "ColumnTypesJson",
        "RowHashAlgorithm",
        # Audit trail
        "ActionType",
        "ParentRequestID",
        # Concurrency protection
        "RowHashMapJson"
    ]

    def __init__(self, xl: ExcelBridge):
        self.xl = xl
        self.gm = xl.get_sheet(GM_SHEET_NAME)
        # If no sheet, don't try to ensure table
        if self.gm:
             self.table = self._ensure_table()
        else:
             self.table = None

    def _ensure_table(self):
        for lo in self.gm.ListObjects:
            if lo.Name == MANIFEST_TABLE_NAME:
                # Ensure headers exist by NAME (never by position).
                # If the workbook has generic Column1/Column2... headers from prior runs,
                # rename them to the required headers in order, then append any missing.
                try:
                    cols = lo.ListColumns
                    existing_names = []
                    for i in range(1, int(cols.Count) + 1):
                        try:
                            existing_names.append(str(cols(i).Name or "").strip())
                        except Exception:
                            existing_names.append("")
                except Exception:
                    existing_names = []

                existing_lc = {n.lower(): idx for idx, n in enumerate(existing_names, start=1) if n}
                missing = [h for h in self.HEADERS if h.lower() not in existing_lc]

                # Find generic columns we can safely rename (Column1.., Column2.., or blank)
                generic_idxs = []
                for idx, n in enumerate(existing_names, start=1):
                    nn = (n or "").strip()
                    if (not nn) or re.match(r"^column\d+$", nn, flags=re.I):
                        generic_idxs.append(idx)

                # Rename generics to missing headers (keeps column order; avoids creating Column1..)
                for h in list(missing):
                    if generic_idxs:
                        gi = generic_idxs.pop(0)
                        try:
                            cols(gi).Name = h
                        except Exception:
                            pass
                        missing.remove(h)

                # Append any remaining missing headers
                for h in missing:
                    try:
                        cols.Add().Name = h
                    except Exception:
                        # If Excel refuses the name (rare), fall back to header cell assignment
                        try:
                            newc = cols.Add()
                            newc.Name = h
                        except Exception:
                            pass

                return lo

        # Create table if missing
        start = self.gm.Range("A10")
        for i, h in enumerate(self.HEADERS, start=1):
            start.Cells(1, i).Value = h
            start.Cells(1, i).Font.Bold = True
        rng = self.gm.Range(start, start.Cells(2, len(self.HEADERS)))
        lo = self.gm.ListObjects.Add(1, rng, None, 1)
        lo.Name = MANIFEST_TABLE_NAME
        return lo
        start = self.gm.Range("A10")
        for i, h in enumerate(self.HEADERS, start=1):
            start.Cells(1, i).Value = h
            start.Cells(1, i).Font.Bold = True
        rng = self.gm.Range(start, start.Cells(2, len(self.HEADERS)))
        lo = self.gm.ListObjects.Add(1, rng, None, 1)
        lo.Name = MANIFEST_TABLE_NAME
        return lo

    def purge_missing_sheets(self):
        if not self.table:
            return
        to_del = []
        rows = self.table.ListRows
        for i in range(1, rows.Count + 1):
            r = rows(i)
            sheet = str(r.Range.Cells(1, 10).Value or "").strip()
            if sheet and not self.xl.sheet_exists(sheet):
                to_del.append(i)
        for idx in reversed(to_del):
            # Excel ListObject quirk: deleting the only ListRow can throw COM errors.
            if rows.Count == 1:
                try:
                    if self.table.DataBodyRange is not None:
                        self.table.DataBodyRange.ClearContents()
                except Exception:
                    pass
                break
            rows(idx).Delete()

    def find_latest_by_sheet(self, sheet_name: str):
        if not self.table:
            return None
        rows = self.table.ListRows
        for i in range(rows.Count, 0, -1):
            r = rows(i)
            if str(r.Range.Cells(1, 10).Value or "").strip() == sheet_name:
                return r
        return None

    def get_last_footprint(self, sheet_name: str) -> Tuple[int, int]:
        r = self.find_latest_by_sheet(sheet_name)
        if not r:
            return 0, 0
        rr = int(r.Range.Cells(1, 12).Value or 0)
        cc = int(r.Range.Cells(1, 13).Value or 0)
        return rr, cc

    def insert(self, payload: Dict[str, Any]) -> Tuple[str, str]:
        req = str(uuid.uuid4())
        now = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        if not self.table:
             # Headless mode: just return success
             return req, now

        sheet_name = payload.get("SheetName", "")

        # 🔑 USER RULE: clear relevant manifest entry for same Sheet + Schema + ObjectName (do NOT wipe entire table)
        # This preserves other loads/variants on other sheets/objects.
        try:
            col_sheet = self.table.ListColumns("SheetName").Index
            col_schema = self.table.ListColumns("Schema").Index
            col_obj = self.table.ListColumns("ObjectName").Index
        except Exception:
            col_sheet = col_schema = col_obj = None

        target_schema = str(payload.get("Schema", "") or "")
        target_obj = str(payload.get("ObjectName", "") or "")
        target_sheet = str(payload.get("SheetName", "") or "")

        if col_sheet and col_schema and col_obj and target_sheet and target_obj:
            rows = self.table.ListRows
            cleared_single = False
            for i in range(rows.Count, 0, -1):
                r = rows(i)
                try:
                    s_sheet = str(r.Range.Cells(1, col_sheet).Value or "")
                    s_schema = str(r.Range.Cells(1, col_schema).Value or "")
                    s_obj = str(r.Range.Cells(1, col_obj).Value or "")
                except Exception:
                    continue
                if (s_sheet == target_sheet) and (s_schema == target_schema) and (s_obj == target_obj):
                    # Excel ListObject quirk: deleting the only ListRow can throw COM errors.
                    if rows.Count == 1:
                        try:
                            if self.table.DataBodyRange is not None:
                                self.table.DataBodyRange.ClearContents()
                                cleared_single = True
                        except Exception:
                            pass
                        break
                    r.Delete()

            # Insert fresh row (reuse cleared single row if applicable)
            if cleared_single and rows.Count >= 1:
                lr = rows(1)
            else:
                lr = self.table.ListRows.Add()
        else:
            # Insert fresh row (no key columns to match)
            lr = self.table.ListRows.Add()

        row = {
            "RequestID": req,
            "UserID": payload.get("UserID", ""),
            "Database": payload.get("Database", ""),
            "Schema": payload.get("Schema", ""),
            "ObjectName": payload.get("ObjectName", ""),
            "ObjectType": payload.get("ObjectType", ""),
            "Mode": payload.get("Mode", "RAW"),
            "VariantName": payload.get("VariantName", ""),
            "ContextJson": json.dumps(payload.get("Context", {}), ensure_ascii=False),
            "SheetName": payload.get("SheetName", ""),
            "StartCell": payload.get("StartCell", DEFAULT_START_CELL),
            "LoadedRows": int(payload.get("LoadedRows", 0)),
            "LoadedCols": int(payload.get("LoadedCols", 0)),
            "LoadStamp": now,
            "LastRefreshStamp": now,
            "Status": payload.get("Status", "LOADED"),
            # ---- Additive: query components (plain text, no formatting changes) ----
            "ExecutableSQL": payload.get("ExecutableSQL", ""),
            "SqlPG": payload.get("SqlPG", ""),
            "SelectClause": payload.get("SelectClause", ""),
            "FromClause": payload.get("FromClause", ""),
            "WhereClause": payload.get("WhereClause", ""),
            "GroupByClause": payload.get("GroupByClause", ""),
            "OrderByClause": payload.get("OrderByClause", ""),
            "PivotBuild": payload.get("PivotBuild", ""),
            "PivotSourceSQL": payload.get("PivotSourceSQL", ""),
            "PivotInList": payload.get("PivotInList", ""),
            "PivotColumn": payload.get("PivotColumn", ""),
            "PivotValue": payload.get("PivotValue", ""),
            "PivotAgg": payload.get("PivotAgg", ""),
            "ParamsJson": payload.get("ParamsJson", ""),
            "DecompJson": payload.get("DecompJson", ""),
            # SaveData metadata
            "PrimaryKeysJson": payload.get("PrimaryKeysJson", "[]"),
            "ColumnListJson": payload.get("ColumnListJson", "[]"),
            "ColumnTypesJson": payload.get("ColumnTypesJson", "{}"),
            "RowHashAlgorithm": payload.get("RowHashAlgorithm", "SHA256"),
            # Audit trail
            "ActionType": payload.get("ActionType", "LOAD"),
            "ParentRequestID": payload.get("ParentRequestID", ""),
            # Concurrency protection
            "RowHashMapJson": payload.get("RowHashMapJson", "{}"),
        }

        # Write by column name (prevents misalignment if user reorders columns)
        for col_name, value in row.items():
            try:
                col_idx = self.table.ListColumns(col_name).Index
            except Exception:
                continue
            lr.Range.Cells(1, col_idx).Value = value

        return req, now

# ============================================================
# SECTION 7 — FILTER & WHERE PARSER
# Converts filter text into SQL WHERE clauses
# ============================================================

# ============================================================
# FILTER PARSER - converts filter text into SQL WHERE clauses
# Supports: *, %, between, ranges, IN lists
# ============================================================
def normalize(val):
    """Normalize values to prevent Excel type-drift false positives."""
    if val is None:
        return None
    if isinstance(val, float) and val.is_integer():
        return int(val)
    if isinstance(val, str):
        return val.strip()
    return val

def compute_row_hash(row_dict: Dict[str, Any], columns: List[str]) -> str:
    """Compute SHA256 hash of row values in column order."""
    values = [str(normalize(row_dict.get(c))) for c in columns]
    payload = "|".join(values)
    return hashlib.sha256(payload.encode("utf-8")).hexdigest()

# ============================================================
# FILTER PARSER
# ============================================================
_NUM_RE = re.compile(r"^-?\d+(\.\d+)?$")
_BETWEEN_PATS = [
    re.compile(r"^\s*(.+?)\s*-\s*(.+?)\s*$", re.I),
    re.compile(r"^\s*(.+?)\s+to\s+(.+?)\s*$", re.I),
    re.compile(r"^\s*(.+?)\s*\.\.\s*(.+?)\s*$", re.I),
]


def _coerce(x: str) -> Any:
    x = str(x).strip()
    try:
        return dt.date.fromisoformat(x)
    except Exception:
        pass
    if _NUM_RE.match(x):
        if "." in x:
            try:
                return float(x)
            except Exception:
                return x
        try:
            return int(x)
        except Exception:
            return x
    return x


def parse_filter(col_sql: str, raw: str) -> Optional[Tuple[str, List[Any]]]:
    if raw is None:
        return None
    s = str(raw).strip()
    if s == "":
        return None
    low = s.lower()

    if low == "null":
        return (f"{col_sql} IS NULL", [])
    if low in ("!null", "<>null"):
        return (f"{col_sql} IS NOT NULL", [])

    for pat in _BETWEEN_PATS:
        m = pat.match(s)
        if m:
            a = _coerce(m.group(1))
            b = _coerce(m.group(2))
            # Cast column if comparing with numbers
            col_expr = f"CAST({col_sql} AS NUMERIC)" if isinstance(a, (int, float)) else col_sql
            return (f"{col_expr} BETWEEN %s AND %s", [a, b])

    if (s.startswith("!") or s.startswith("<>")) and ("*" in s or "%" in s):
        p = s[1:] if s.startswith("!") else s[2:]
        p = p.strip().replace("*", "%")
        return (f"{col_sql} NOT LIKE %s", [p])

    if "*" in s or "%" in s:
        p = s.replace("*", "%")
        return (f"{col_sql} LIKE %s", [p])

    for op in (">=", "<=", ">", "<"):
        if s.startswith(op):
            val = _coerce(s[len(op):])
            # Cast column if comparing with numbers
            col_expr = f"CAST({col_sql} AS NUMERIC)" if isinstance(val, (int, float)) else col_sql
            return (f"{col_expr} {op} %s", [val])

    if "," in s or "/" in s:
        sep = "," if "," in s else "/"
        vals = [_coerce(x) for x in s.split(sep) if str(x).strip() != ""]
        if not vals:
            return None
        # Cast column if any value is numeric
        col_expr = f"CAST({col_sql} AS NUMERIC)" if any(isinstance(v, (int, float)) for v in vals) else col_sql
        qs = ",".join(["%s"] * len(vals))
        return (f"{col_expr} IN ({qs})", vals)

    if s.startswith("<>"):
        val = _coerce(s[2:])
        col_expr = f"CAST({col_sql} AS NUMERIC)" if isinstance(val, (int, float)) else col_sql
        return (f"{col_expr} <> %s", [val])
    if s.startswith("!"):
        val = _coerce(s[1:])
        col_expr = f"CAST({col_sql} AS NUMERIC)" if isinstance(val, (int, float)) else col_sql
        return (f"{col_expr} <> %s", [val])

    # Default: equality
    val = _coerce(s)
    col_expr = f"CAST({col_sql} AS NUMERIC)" if isinstance(val, (int, float)) else col_sql
    return (f"{col_expr} = %s", [val])


def build_where(filter_map: Dict[str, str]) -> Tuple[str, List[Any]]:
    parts = []
    params: List[Any] = []
    for col, raw in filter_map.items():
        parsed = parse_filter(f'"{col}"', raw)
        if parsed:
            sqlp, p = parsed
            parts.append(sqlp)
            params.extend(p)
    if not parts:
        return ("", [])
    return ("WHERE\n    " + "\n    AND ".join(parts), params)


def _sql_lit(v: Any) -> str:
    if v is None:
        return "NULL"
    if isinstance(v, (dt.date, dt.datetime)):
        return f"'{v}'"
    if isinstance(v, str):
        return "'" + v.replace("'", "''") + "'"
    return str(v)


def render_pg_sql(sql: str, params: List[Any]) -> str:
    out = sql
    for p in params:
        out = out.replace("%s", _sql_lit(p), 1)
    return out


# ============================================================
# COLUMN LIST (checkbox + drag)
# ============================================================
class ColumnCheckDragList(QListWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setSelectionMode(QListWidget.SingleSelection)
        self.setDragEnabled(True)
        self.setAcceptDrops(False)

    def startDrag(self, supportedActions):
        it = self.currentItem()
        if not it:
            return
        name = it.text()
        mime = QMimeData()
        mime.setData(MIME_FIELD, QByteArray(name.encode("utf-8")))
        drag = QDrag(self)
        drag.setMimeData(mime)
        drag.exec(Qt.MoveAction)


# ============================================================
# PIVOT ZONE LIST (FIXED: drag between zones + dblclick remove)
# ============================================================
class PivotZoneList(QListWidget):
    def __init__(self, zone: str, drop_cb, remove_cb, parent=None):
        super().__init__(parent)
        self.zone = zone
        self._drop_cb = drop_cb
        self._remove_cb = remove_cb

        self.setAcceptDrops(True)
        self.setDragEnabled(True)
        self.setDefaultDropAction(Qt.MoveAction)
        self.setSelectionMode(QListWidget.SingleSelection)
        self.setMinimumHeight(110)  # >= 5 rows feel
        self.itemDoubleClicked.connect(self._on_double_click)

    def startDrag(self, supportedActions):
        it = self.currentItem()
        if not it:
            return
        name = it.text()
        mime = QMimeData()
        mime.setData(MIME_FIELD, QByteArray(name.encode("utf-8")))
        drag = QDrag(self)
        drag.setMimeData(mime)
        drag.exec(Qt.MoveAction)

    def dragEnterEvent(self, e):
        if e.mimeData().hasFormat(MIME_FIELD):
            e.acceptProposedAction()
        else:
            e.ignore()

    def dragMoveEvent(self, e):
        if e.mimeData().hasFormat(MIME_FIELD):
            e.acceptProposedAction()
        else:
            e.ignore()

    def dropEvent(self, e):
        if not e.mimeData().hasFormat(MIME_FIELD):
            e.ignore()
            return
        field = bytes(e.mimeData().data(MIME_FIELD)).decode("utf-8", errors="ignore").strip()
        if not field:
            e.ignore()
            return
        self._drop_cb(self.zone, field)
        e.acceptProposedAction()

    def _on_double_click(self, item: QListWidgetItem):
        field = item.text()
        self._remove_cb(self.zone, field)

# ============================================================
# SECTION 8 — QUERY BUILDER (RAW / AGG / PIVOT)
# Converts UI selections into SQL queries
# ============================================================

def build_order(sort_col: str, sort_dir: str) -> str:
    if not sort_col:
        return ""
    d = (sort_dir or "None").upper()
    if d == "NONE":
        return ""
    if d not in ("ASC", "DESC"):
        d = "ASC"
    return f'ORDER BY "{sort_col}" {d}'



def build_order_multi(sort_items: List[Tuple[str, str]]) -> str:
    """Build multi-column ORDER BY. sort_items = [(col, dir), ...]."""
    parts = []
    for col, d in (sort_items or []):
        if not col:
            continue
        dd = (d or "None").upper()
        if dd == "NONE":
            continue
        if dd not in ("ASC", "DESC"):
            dd = "ASC"
        parts.append(f'"{col}" {dd}')
    if not parts:
        return ""
    return "ORDER BY " + ", ".join(parts)



def _split_final_order_by(sql: str) -> Tuple[str, str]:
    """Split final ORDER BY (at end of statement) from SQL. Returns (base_sql, order_by_clause)."""
    matches = list(re.finditer(r"\bORDER\s+BY\b", sql, flags=re.IGNORECASE))
    if not matches:
        return sql, ""
    m = matches[-1]
    base = sql[:m.start()].rstrip()
    order = sql[m.start():].strip()
    return base, order

def sql_select_item(col: str, custom_expr: str) -> str:
    if custom_expr and custom_expr.strip():
        return f'{custom_expr.strip()} AS "{col}"'
    return f'"{col}"'


def build_raw(schema: str, obj: str, display_cols: List[str], custom_map: Dict[str, str], where_sql: str, order_sql: str) -> str:
    sel = ",\n    ".join([sql_select_item(c, custom_map.get(c, "")) for c in display_cols]) or "*"
    sql = f'SELECT\n    {sel}\nFROM "{schema}"."{obj}"\n'
    if where_sql:
        sql += where_sql + "\n"
    if order_sql:
        sql += order_sql + "\n"
    return sql.strip()


def build_agg(schema: str, obj: str, display_cols: List[str], agg_func_map: Dict[str, str], custom_map: Dict[str, str], where_sql: str, order_sql: str) -> str:
    group_cols = [c for c in display_cols if agg_func_map.get(c, "NONE") == "NONE"]
    agg_cols = [c for c in display_cols if agg_func_map.get(c, "NONE") != "NONE"]

    select_items = []
    for c in group_cols:
        select_items.append(sql_select_item(c, custom_map.get(c, "")))
    for c in agg_cols:
        func = agg_func_map.get(c, "NONE")
        if func == "NONE":
            continue
        base = custom_map.get(c, "").strip() or f'"{c}"'
        
        # For numeric aggregates (SUM, AVG), cast to NUMERIC to handle TEXT columns
        # For other aggregates (COUNT, MIN, MAX), casting is optional but safe
        if func in ("SUM", "AVG"):
            # Cast to NUMERIC, handling NULL and non-numeric values
            base = f"CAST({base} AS NUMERIC)"
        elif func in ("MIN", "MAX"):
            # Try numeric cast for MIN/MAX, but allow text comparison as fallback
            # Use NULLIF to handle empty strings
            base = f"CAST(NULLIF({base}, '') AS NUMERIC)"
        
        select_items.append(f'{func}({base}) AS "{c}"')

    if not select_items:
        select_items = ['COUNT(1) AS "Count"']

    sql = f'SELECT\n    ' + ",\n    ".join(select_items) + f'\nFROM "{schema}"."{obj}"\n'
    if where_sql:
        sql += where_sql + "\n"
    if group_cols:
        gb = ", ".join([f'"{c}"' for c in group_cols])
        sql += f"GROUP BY {gb}\n"
    if order_sql:
        sql += order_sql + "\n"
    return sql.strip()


def build_pivot(schema: str, obj: str, pivot_rows: List[str], pivot_col: str, pivot_val: str, agg_sql: str,
                custom_map: Dict[str, str], where_sql: str, pivot_in_list: List[str]) -> str:
    # Postgres "Case" Pivot
    val_expr = custom_map.get(pivot_val, "").strip() or f'"{pivot_val}"'
    
    # Cast to NUMERIC for SUM and AVG to handle TEXT columns
    if agg_sql in ("SUM", "AVG"):
        val_expr = f"CAST({val_expr} AS NUMERIC)"
    elif agg_sql in ("MIN", "MAX"):
        val_expr = f"CAST(NULLIF({val_expr}, '') AS NUMERIC)"
    
    row_exprs = [sql_select_item(r, custom_map.get(r, "")) for r in pivot_rows]
    
    select_parts = []
    if row_exprs:
        select_parts.extend(row_exprs)
    
    for v in pivot_in_list:
        safe_v = v.replace("'", "''") 
        alias_v = v.replace('"', '""')
        select_parts.append(f'{agg_sql}(CASE WHEN "{pivot_col}"=\'{safe_v}\' THEN {val_expr} END) AS "{alias_v}"')

    if not pivot_in_list:
        select_parts.append('NULL AS "__NO_VALUES__"')

    select_sql = ",\n    ".join(select_parts)
    
    group_by = ""
    if pivot_rows:
        group_by = "GROUP BY " + ", ".join([f'"{r}"' for r in pivot_rows])

    sql = f'SELECT\n    {select_sql}\nFROM "{schema}"."{obj}"\n'
    if where_sql:
        sql += where_sql + "\n"
    if group_by:
        sql += group_by + "\n"
        
    return sql.strip()

# ============================================================
# SECTION 9 — EXCEL WRITER
# Writes query results to Excel sheets
# ============================================================
class ExcelWriter:
    def __init__(self, xl: ExcelBridge):
        self.xl = xl

    def write(self, sheet_name: str, start_cell: str, headers: List[str], rows: List[Tuple[Any, ...]]):
        ws = self.xl.ensure_sheet(sheet_name)
        start = ws.Range(start_cell)
        r0, c0 = start.Row, start.Column

        for j, h in enumerate(headers):
            cell = ws.Cells(r0, c0 + j)
            cell.Value = h
            cell.Font.Bold = True
            cell.Interior.Color = HEADER_COLOR_RGB

        data = []
        for row in rows:
            out = []
            for v in row:
                if isinstance(v, (dt.date, dt.datetime)):
                    out.append(v.isoformat())
                else:
                    out.append(v)
            data.append(out)

        if data:
            trg = ws.Range(ws.Cells(r0 + 1, c0), ws.Cells(r0 + len(data), c0 + len(headers) - 1))
            trg.Value2 = data

        try:
            rng = ws.Range(ws.Cells(r0, c0), ws.Cells(r0, c0 + len(headers) - 1))
            rng.AutoFilter()
        except Exception:
            pass

        try:
            ws.Columns.AutoFit()
        except Exception:
            pass

        return ws, len(rows), len(headers)


# ============================================================
# ============================================================
# SECTION 10 — UI CLASSES
# User interface for data loading and configuration
# ============================================================
class LoadDataUI(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Load Data")
        self.resize(1280, 760)


        # Variant snapshot (for dirty detection)
        self.loaded_variant = ""
        self.loaded_variant_fp = ""

        self.xl = ExcelBridge()
        self._ensure_connected_or_prompt()
        self.sess = self.xl.get_session_from_gm()
        self.user_id = self.sess.get("UserID", "unknown")
        # Use database from config (set by login) instead of Excel session
        self.database = APP_CFG.get("DB", {}).get("NAME", "")
        if not self.database:
            # Fallback to Excel session if config doesn't have it
            self.database = self.sess.get("Database", "")
        
        print(f"[DEBUG] Using database: {self.database}")

        self.sqlc = SqlClient(cfg_server(), self.database)
        self.manifest = ManifestManager(self.xl)
        self.manifest.purge_missing_sheets()
        self.writer = ExcelWriter(self.xl)

        self.ctx = read_load_context()
        self.start_cell = str(self.ctx.get('StartCell') or self.ctx.get('TargetCell') or DEFAULT_START_CELL)
        # state
        self.obj_map: Dict[str, Tuple[str, str, str]] = {}
        self.obj_names: List[str] = []
        self.schema = ""
        self.obj = ""
        self.obj_type = ""
        self.sheet_name = ""
        self.pk_cols: List[str] = []

        self.all_cols: List[str] = []
        self.display_selected: List[str] = []

        self.filter_selected: List[str] = []
        self.filter_map: Dict[str, str] = {}

        self.sort_map: Dict[str, str] = {}
        self.agg_map: Dict[str, str] = {}
        self.custom_map: Dict[str, str] = {}

        self.pivot_rows: List[str] = []
        self.pivot_cols: List[str] = []
        self.pivot_vals: List[str] = []

        self.mode = "RAW"
        self.variant_name = ""
        
        # Store loaded data for export
        self.last_loaded_headers = []
        self.last_loaded_rows = []

        self._ui()
        self._load_objects()
        
        # Update window title to show active database
        self.setWindowTitle(f"Load Data - Database: {self.database}")

    # ---------------- connection check ----------------
    def _ensure_connected_or_prompt(self):
        # On Mac fallback, skip this check
        if not self.xl.wb and not self.xl.excel:
             return

        if not self.xl.sheet_exists(GM_SHEET_NAME):
            QMessageBox.critical(
                self,
                POPUP_TITLE,
                "Missing sheet 'gm' in active workbook.\n\n"
                "Create sheet named 'gm' and set:\n"
                "A2=1, B2=UserID, D2=Database.\n\n"
                "Then run again.",
            )
            raise SystemExit(1)

        sess = self.xl.get_session_from_gm()
        if sess["Flag"] != 1 or not sess["Database"]:
            self.xl.status("Not connected. Please connect first.")
            QMessageBox.warning(
                self,
                POPUP_TITLE,
                "Not connected (gm!A2 must be 1 and gm!D2 must have Database).\n\n"
                "Please run your Excel Connect macro, then run LoadData again.",
            )
            self.xl.run_macro_if_exists("Connect")
            self.xl.run_macro_if_exists("ConnectDB")
            self.xl.run_macro_if_exists("ConnectDatabase")
            raise SystemExit(1)

    def closeEvent(self, event):
        try:
            if not os.path.exists(LOAD_RESULT_PATH):
                write_load_result(
                    'CANCELLED',
                    'User closed Load Data UI.',
                    {
                        'Database': getattr(self, 'database', ''),
                        'Schema': getattr(self, 'schema', ''),
                        'ObjectName': getattr(self, 'obj', ''),
                        'Mode': getattr(self, 'mode', ''),
                        'SheetName': getattr(self, 'sheet_name', ''),
                        'StartCell': getattr(self, 'start_cell', DEFAULT_START_CELL),
                    }
                )
        except Exception:
            pass

        try:
            self.xl.safe_toggles(True)
        except Exception:
            pass

        super().closeEvent(event)


    def showEvent(self, event):
        super().showEvent(event)
        try:
            self.showMaximized()
        except Exception:
            pass

    def _status(self, text: str, pct: int = 0):
        if log: log.info(f"STATUS: {text}")
        self.lbl_status.setText(text)
        self.pbar.setValue(max(0, min(100, pct)))
        self.xl.status(text)

    # ---------------- UI layout ----------------
    def _ui(self):
        QApplication.instance().setFont(QFont("Segoe UI", 8))

        root = QVBoxLayout(self)
        root.setContentsMargins(4, 4, 4, 4)
        root.setSpacing(4)

        # TOP BAR
        top = QGridLayout()
        top.setHorizontalSpacing(6)
        top.setVerticalSpacing(4)

        top.addWidget(QLabel("<b>Load Data</b>"), 0, 0)

        top.addWidget(QLabel("Table / View:"), 0, 1)
        self.txt_table = SearchableLineEdit()
        self.txt_table.setPlaceholderText("Type table/view (smart search)...")
        self.txt_table.setMinimumWidth(280)
        top.addWidget(self.txt_table, 0, 2, 1, 3)

        mode_box = QHBoxLayout()
        mode_box.setContentsMargins(0, 0, 0, 0)
        mode_box.setSpacing(6)
        mode_box.addWidget(QLabel("Mode:"))
        self.rb_raw = QRadioButton("Raw")
        self.rb_agg = QRadioButton("Aggregate")
        self.rb_pivot = QRadioButton("Pivot")
        self.rb_raw.setChecked(True)
        self.mode_group = QButtonGroup()
        for rb in (self.rb_raw, self.rb_agg, self.rb_pivot):
            self.mode_group.addButton(rb)
            mode_box.addWidget(rb)
        mode_box.addStretch(1)
        w_mode = QWidget()
        w_mode.setLayout(mode_box)
        top.addWidget(w_mode, 0, 5, 1, 2)

        btn_row = QHBoxLayout()
        btn_row.setContentsMargins(0, 0, 0, 0)
        btn_row.setSpacing(6)
        self.btn_qs = QPushButton("Query+Stats")
        self.btn_save_variant = QPushButton("Save Variant")
        self.btn_load_variant = QPushButton("Load Variant")
        self.btn_reset = QPushButton("Reset")
        self.btn_load = QPushButton("Load Data")
        self.btn_close = QPushButton("Close")
        self.btn_upload = QPushButton("Upload Data")
        self.btn_upload.clicked.connect(self._on_upload_click)
        self.btn_export = QPushButton("Export to Excel")
        self.btn_export.clicked.connect(self._on_export_to_excel)
        self.btn_refresh = QPushButton("Refresh Data")
        if sys.platform != "win32":
            self.btn_refresh.setText("Refresh Data (Windows Only)")
            self.btn_refresh.setStyleSheet("color: #888;")
        self.btn_refresh.clicked.connect(self._on_refresh_data)
        self.btn_hard = QPushButton("Hard Stop") # Restored
        
        btn_row.addWidget(self.btn_qs)
        btn_row.addWidget(self.btn_save_variant)
        btn_row.addWidget(self.btn_load_variant)
        btn_row.addWidget(self.btn_reset)
        btn_row.addWidget(self.btn_load)
        btn_row.addWidget(self.btn_upload)
        btn_row.addWidget(self.btn_export)
        btn_row.addWidget(self.btn_refresh)
        btn_row.addWidget(self.btn_close)
        btn_row.addWidget(self.btn_hard)

        btn_row.addStretch(1)
        w_btn = QWidget()
        w_btn.setLayout(btn_row)
        top.addWidget(w_btn, 0, 7, 1, 4)

        self.lbl_status = QLabel("Ready")
        self.pbar = QProgressBar()
        self.pbar.setRange(0, 100)
        self.pbar.setValue(0)
        top.addWidget(self.lbl_status, 1, 0, 1, 2)
        top.addWidget(self.pbar, 1, 2, 1, 9)

        root.addLayout(top)

        # MAIN SPLITTER (3 panels)
        main_split = QSplitter(Qt.Horizontal)
        main_split.setHandleWidth(4)
        main_split.setChildrenCollapsible(False)

        # PANEL 1: Columns (with SelectAll/DeselectAll)
        col_panel = QWidget()
        col_layout = QVBoxLayout(col_panel)
        col_layout.setContentsMargins(4, 4, 4, 4)
        col_layout.setSpacing(4)

        gb_cols = QGroupBox("Display Columns")
        gb_cols_layout = QVBoxLayout()
        gb_cols_layout.setContentsMargins(6, 6, 6, 6)
        gb_cols_layout.setSpacing(4)

        self.txt_col_search = QLineEdit()
        self.txt_col_search.setPlaceholderText("Search columns...")

        btn_cols = QHBoxLayout()
        btn_cols.setContentsMargins(0, 0, 0, 0)
        btn_cols.setSpacing(6)
        self.btn_cols_all = QPushButton("Select All")
        self.btn_cols_none = QPushButton("Deselect All")
        btn_cols.addWidget(self.btn_cols_all)
        btn_cols.addWidget(self.btn_cols_none)
        btn_cols.addStretch(1)

        self.lst_cols_all = ColumnCheckDragList()
        self.lst_cols_all.setStyleSheet("QListWidget::item { height: 18px; }")

        gb_cols_layout.addWidget(self.txt_col_search)
        gb_cols_layout.addLayout(btn_cols)
        gb_cols_layout.addWidget(self.lst_cols_all)
        gb_cols.setLayout(gb_cols_layout)
        col_layout.addWidget(gb_cols)

        # PANEL 2: Filter + Sort/Agg/Custom (with SelectAll/DeselectAll for Filter selection)
        mid_panel = QWidget()
        mid_layout = QVBoxLayout(mid_panel)
        mid_layout.setContentsMargins(4, 4, 4, 4)
        mid_layout.setSpacing(4)

        gb_mid = QGroupBox("Filter / Sort / Aggregate / Custom")
        mid_in = QVBoxLayout()
        mid_in.setContentsMargins(6, 6, 6, 6)
        mid_in.setSpacing(4)

        mid_in.addWidget(QLabel("Filter Columns (select)"))
        btn_flt = QHBoxLayout()
        btn_flt.setContentsMargins(0, 0, 0, 0)
        btn_flt.setSpacing(6)
        self.btn_flt_all = QPushButton("Select All")
        self.btn_flt_none = QPushButton("Deselect All")
        btn_flt.addWidget(self.btn_flt_all)
        btn_flt.addWidget(self.btn_flt_none)
        btn_flt.addStretch(1)
        mid_in.addLayout(btn_flt)

        self.lst_filter_select = QListWidget()
        self.lst_filter_select.setStyleSheet("QListWidget::item { height: 18px; }")
        self.lst_filter_select.setMaximumHeight(150)
        mid_in.addWidget(self.lst_filter_select)

        mid_in.addWidget(QLabel("Filter Conditions (DATA FILTER -> WHERE)"))
        self.tbl_filters = QTableWidget(0, 2)
        self.tbl_filters.setHorizontalHeaderLabels(["Field", "Condition"])
        self.tbl_filters.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        self.tbl_filters.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.tbl_filters.verticalHeader().setDefaultSectionSize(18)
        self.tbl_filters.setMaximumHeight(160)
        mid_in.addWidget(self.tbl_filters)

        mid_in.addWidget(QLabel("Sort / Aggregate / Custom (for Display Columns)"))
        self.tbl_sac = QTableWidget(0, 4)
        self.tbl_sac.setHorizontalHeaderLabels(["Column", "Sort", "Aggregate", "Custom Expression"])
        self.tbl_sac.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        self.tbl_sac.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.tbl_sac.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeToContents)
        self.tbl_sac.horizontalHeader().setSectionResizeMode(3, QHeaderView.Stretch)
        self.tbl_sac.verticalHeader().setDefaultSectionSize(18)
        self.tbl_sac.setMaximumHeight(220)
        mid_in.addWidget(self.tbl_sac)

        btn_custom = QHBoxLayout()
        btn_custom.setContentsMargins(0, 0, 0, 0)
        btn_custom.setSpacing(6)
        self.btn_add_custom_row = QPushButton("Add Custom Row")
        btn_custom.addWidget(self.btn_add_custom_row)
        btn_custom.addStretch(1)
        w_custom = QWidget()
        w_custom.setLayout(btn_custom)
        mid_in.addWidget(w_custom)

        gb_mid.setLayout(mid_in)
        mid_layout.addWidget(gb_mid)

        # PANEL 3: Pivot + Output + Placeholder grid
        right_panel = QWidget()
        right_layout = QVBoxLayout(right_panel)
        right_layout.setContentsMargins(4, 4, 4, 4)
        right_layout.setSpacing(4)

        right_split = QSplitter(Qt.Vertical)
        right_split.setHandleWidth(4)
        right_split.setChildrenCollapsible(False)

        pivot_box = QGroupBox("Pivot Layout (drag columns here)")
        pv = QGridLayout()
        pv.setContentsMargins(6, 6, 6, 6)
        pv.setHorizontalSpacing(6)
        pv.setVerticalSpacing(4)

        self.zone_rows = PivotZoneList("ROWS", self.on_pivot_drop, self.on_pivot_remove, parent=self)
        self.zone_cols = PivotZoneList("COLUMNS", self.on_pivot_drop, self.on_pivot_remove, parent=self)
        self.zone_vals = PivotZoneList("VALUES", self.on_pivot_drop, self.on_pivot_remove, parent=self)

        pv.addWidget(QLabel("Rows"), 0, 0)
        pv.addWidget(QLabel("Columns (one only)"), 0, 1)
        pv.addWidget(QLabel("Values (one only)"), 0, 2)
        pv.addWidget(self.zone_rows, 1, 0)
        pv.addWidget(self.zone_cols, 1, 1)
        pv.addWidget(self.zone_vals, 1, 2)
        pivot_box.setLayout(pv)

        out_box = QGroupBox("Output")
        out_l = QVBoxLayout()
        out_l.setContentsMargins(6, 6, 6, 6)
        out_l.setSpacing(4)

        self.tabs = QTabWidget()
        self.txt_query = QTextEdit()
        self.txt_query.setReadOnly(True)
        self.txt_query.setFont(QFont("Consolas", 8))
        self.txt_query_pg = QTextEdit()
        self.txt_query_pg.setReadOnly(True)
        self.txt_query_pg.setFont(QFont("Consolas", 8))

        qtab = QWidget()
        ql = QVBoxLayout(qtab)
        ql.setContentsMargins(4, 4, 4, 4)
        ql.setSpacing(4)
        ql.addWidget(QLabel("Structured Query"))
        ql.addWidget(self.txt_query)
        ql.addWidget(QLabel("Copy-ready SQL (Postgres)"))
        ql.addWidget(self.txt_query_pg)
        self.tabs.addTab(qtab, "Query")

        self.txt_stats = QTextEdit()
        self.txt_stats.setReadOnly(True)
        self.tabs.addTab(self.txt_stats, "Stats")

        self.tbl_preview = QTableWidget(0, 0)
        self.tbl_preview.setEditTriggers(QTableWidget.NoEditTriggers)
        self.tbl_preview.verticalHeader().setDefaultSectionSize(18)
        self.tbl_preview.horizontalHeader().setStretchLastSection(True)
        self.tabs.addTab(self.tbl_preview, "Preview Top 10")

        out_l.addWidget(self.tabs)
        out_box.setLayout(out_l)

        ph_box = QGroupBox("Placeholder Grid (Future)")
        ph_l = QVBoxLayout()
        ph_l.setContentsMargins(6, 6, 6, 6)
        ph_l.setSpacing(4)
        self.tbl_placeholder = QTableWidget(0, 5)
        self.tbl_placeholder.setHorizontalHeaderLabels(["Col1", "Col2", "Col3", "Col4", "Col5"])
        self.tbl_placeholder.verticalHeader().setDefaultSectionSize(18)
        self.tbl_placeholder.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        ph_l.addWidget(self.tbl_placeholder)
        ph_box.setLayout(ph_l)

        right_split.addWidget(pivot_box)
        right_split.addWidget(out_box)
        right_split.addWidget(ph_box)
        right_split.setSizes([170, 360, 140])
        right_layout.addWidget(right_split)

        main_split.addWidget(col_panel)
        main_split.addWidget(mid_panel)
        main_split.addWidget(right_panel)
        main_split.setSizes([280, 380, 620])
        root.addWidget(main_split)

        doc_box = QGroupBox("Documentation / Notes")
        doc_l = QVBoxLayout()
        doc_l.setContentsMargins(6, 6, 6, 6)
        doc_l.setSpacing(4)
        self.txt_doc = QTextEdit()
        self.txt_doc.setPlaceholderText("Documentation / Notes (future). This area spans full screen width.")
        doc_l.addWidget(self.txt_doc)
        doc_box.setLayout(doc_l)
        doc_box.setMinimumHeight(130)
        root.addWidget(doc_box)

        # events
        self.txt_table.returnPressed.connect(self._on_table_enter)
        self.txt_table.editingFinished.connect(self._on_table_enter)
        self.txt_col_search.textChanged.connect(self._filter_columns)

        self.lst_cols_all.itemChanged.connect(self._on_display_col_checks)
        self.lst_filter_select.itemChanged.connect(self._on_filter_col_checks)
        self.tbl_filters.itemChanged.connect(lambda *_: self._sync_filter_map_from_grid())

        self.btn_add_custom_row.clicked.connect(self._add_custom_row)
        self.mode_group.buttonClicked.connect(self._on_mode_changed)

        self.btn_qs.clicked.connect(self._on_query_stats)
        self.btn_load.clicked.connect(self._on_load_data)
        self.btn_reset.clicked.connect(self._on_reset)
        self.btn_close.clicked.connect(self.close)
        self.btn_hard.clicked.connect(self._on_hard_stop)
        self.btn_save_variant.clicked.connect(self._on_save_variant)
        self.btn_load_variant.clicked.connect(self._on_load_variant)

        # NEW: Select all / none buttons
        self.btn_cols_all.clicked.connect(self._cols_select_all)
        self.btn_cols_none.clicked.connect(self._cols_deselect_all)
        self.btn_flt_all.clicked.connect(self._flt_select_all)
        self.btn_flt_none.clicked.connect(self._flt_deselect_all)

    # ---------------- Select all/none (SAFE) ----------------
    def _cols_select_all(self):
        self.lst_cols_all.blockSignals(True)
        for i in range(self.lst_cols_all.count()):
            self.lst_cols_all.item(i).setCheckState(Qt.Checked)
        self.lst_cols_all.blockSignals(False)
        self._on_display_col_checks()

    def _cols_deselect_all(self):
        self.lst_cols_all.blockSignals(True)
        for i in range(self.lst_cols_all.count()):
            self.lst_cols_all.item(i).setCheckState(Qt.Unchecked)
        self.lst_cols_all.blockSignals(False)
        self._on_display_col_checks()

    def _flt_select_all(self):
        self.lst_filter_select.blockSignals(True)
        for i in range(self.lst_filter_select.count()):
            self.lst_filter_select.item(i).setCheckState(Qt.Checked)
        self.lst_filter_select.blockSignals(False)
        self._on_filter_col_checks()

    def _flt_deselect_all(self):
        self.lst_filter_select.blockSignals(True)
        for i in range(self.lst_filter_select.count()):
            self.lst_filter_select.item(i).setCheckState(Qt.Unchecked)
        self.lst_filter_select.blockSignals(False)
        self._on_filter_col_checks()

    # ---------------- Load objects, set completer ----------------
    def _load_objects(self):
        self._status("Loading tables/views...", 10)
        self.obj_map.clear()
        self.obj_names.clear()
        try:
            objs = self.sqlc.list_objects()
        except Exception as e:
            QMessageBox.warning(self, POPUP_TITLE, f"Could not list objects.\n\n{e}")
            self._status("Ready", 0)
            return

        for schema, name, otype in objs:
            disp = name  # no dbo
            key = disp
            if key in self.obj_map:
                key = f"{schema}.{name}"
            self.obj_map[key] = (schema, name, otype)
            self.obj_names.append(key)

        self.obj_names.sort(key=lambda x: x.lower())
        completer = QCompleter(self.obj_names, self)
        completer.setCaseSensitivity(Qt.CaseInsensitive)
        completer.setFilterMode(Qt.MatchContains)
        self.txt_table.setCompleter(completer)
        self._status("Ready", 0)

    def find_table_schema(self, table: str) -> Optional[str]:
        """Find the schema for a given table name (case insensitive matching)"""
        cn = self.connect()
        cur = cn.cursor()
        cur.execute("""
            SELECT table_schema 
            FROM information_schema.tables 
            WHERE lower(table_name) = lower(%s)
            LIMIT 1
        """, (table,))
        res = cur.fetchone()
        cur.close()
        cn.close()
        return res[0] if res else None

    # ... (existing methods)

# ... In LoadDataUI ...

    def _resolve_table_input(self, text: str) -> Optional[Tuple[str, str, str]]:
        t = (text or "").strip()
        if not t:
            return None
        # 1. Exact match in map
        if t in self.obj_map:
            return self.obj_map[t]
        
        # 2. Case-insensitive strict match
        tl = t.lower()
        for k in self.obj_names:
            if k.lower() == tl:
                return self.obj_map[k]
        
        # 3. Dynamic Lookup in DB
        # User might have just created it or it's not in cache
        try:
            found_schema = self.sqlc.find_table_schema(t)
            if found_schema:
                # Add to map so next time it's fast
                key = f"{found_schema}.{t}"
                self.obj_map[key] = (found_schema, t, "TABLE")
                if key not in self.obj_names:
                    self.obj_names.append(key)
                return (found_schema, t, "TABLE")
        except Exception:
            pass

        # 4. Ultimate Fallback
        return ("public", t, "TABLE")

    def _on_table_enter(self):
        text = self.txt_table.text()
        resolved = self._resolve_table_input(text)
        if not resolved:
            return
        schema, obj, otype = resolved
        if schema == self.schema and obj == self.obj and otype == self.obj_type:
            return
        self._select_object(schema, obj, otype)

    def _select_object(self, schema: str, obj: str, obj_type: str):
        self.schema, self.obj, self.obj_type = schema, obj, obj_type
        self.sheet_name = self.obj  # sheet name = table/view

        self._status("Loading columns...", 20)
        try:
            self.all_cols = self.sqlc.list_columns(self.schema, self.obj)
            self.pk_cols = self.sqlc.primary_keys(self.schema, self.obj)
        except Exception as e:
            QMessageBox.critical(self, POPUP_TITLE, f"Could not load columns.\n\n{e}")
            return

        self.display_selected = []
        self.filter_selected = []
        self.filter_map = {}
        self.sort_map = {}
        self.agg_map = {}
        self.custom_map = {}
        self.pivot_rows, self.pivot_cols, self.pivot_vals = [], [], []
        self.zone_rows.clear()
        self.zone_cols.clear()
        self.zone_vals.clear()
        self.variant_name = ""

        self.lst_cols_all.blockSignals(True)
        self.lst_cols_all.clear()
        for c in self.all_cols:
            it = QListWidgetItem(c)
            it.setFlags(it.flags() | Qt.ItemIsUserCheckable | Qt.ItemIsEnabled | Qt.ItemIsSelectable)
            it.setCheckState(Qt.Unchecked)
            self.lst_cols_all.addItem(it)
        self.lst_cols_all.blockSignals(False)

        self.lst_filter_select.blockSignals(True)
        self.lst_filter_select.clear()
        for c in self.all_cols:
            it = QListWidgetItem(c)
            it.setFlags(it.flags() | Qt.ItemIsUserCheckable | Qt.ItemIsEnabled | Qt.ItemIsSelectable)
            it.setCheckState(Qt.Unchecked)
            self.lst_filter_select.addItem(it)
        self.lst_filter_select.blockSignals(False)

        self._rebuild_filter_grid()
        self._rebuild_sac_grid()
        self._clear_preview()
        self.txt_query.setPlainText("")
        self.txt_query_pg.setPlainText("")
        self.txt_stats.setPlainText("")
        self._status(f"Ready: {self.schema}.{self.obj}", 0)

    def _filter_columns(self, text: str):
        t = text.lower().strip()
        for i in range(self.lst_cols_all.count()):
            it = self.lst_cols_all.item(i)
            it.setHidden(bool(t) and (t not in it.text().lower()))

    # ---------------- display/filter selection ----------------
    def _on_display_col_checks(self):
        cols = []
        for i in range(self.lst_cols_all.count()):
            it = self.lst_cols_all.item(i)
            if it.checkState() == Qt.Checked:
                cols.append(it.text())
        self.display_selected = cols

        for c in cols:
            if c not in self.sort_map:
                self.sort_map[c] = "ASC" if (c in self.pk_cols and len(self.pk_cols) == 1) else "None"
            if c not in self.agg_map:
                self.agg_map[c] = "None"
            if c not in self.custom_map:
                self.custom_map[c] = ""

        for c in list(self.sort_map.keys()):
            if c.startswith("CUSTOM__"):
                continue
            if c not in cols:
                self.sort_map.pop(c, None)
                self.agg_map.pop(c, None)
                self.custom_map.pop(c, None)

        allowed = set(cols)
        self.pivot_rows = [x for x in self.pivot_rows if x in allowed]
        self.pivot_cols = [x for x in self.pivot_cols if x in allowed][:1]
        self.pivot_vals = [x for x in self.pivot_vals if x in allowed][:1]
        self._refresh_pivot_lists()

        self._rebuild_sac_grid()

    def _on_filter_col_checks(self):
        cols = []
        for i in range(self.lst_filter_select.count()):
            it = self.lst_filter_select.item(i)
            if it.checkState() == Qt.Checked:
                cols.append(it.text())
        self.filter_selected = cols
        for c in cols:
            self.filter_map.setdefault(c, "")
        self.filter_map = {k: v for k, v in self.filter_map.items() if k in cols}
        self._rebuild_filter_grid()

    def _rebuild_filter_grid(self):
        self.tbl_filters.blockSignals(True)
        self.tbl_filters.setRowCount(0)
        for c in self.filter_selected:
            r = self.tbl_filters.rowCount()
            self.tbl_filters.insertRow(r)
            ci = QTableWidgetItem(c)
            ci.setFlags(Qt.ItemIsSelectable | Qt.ItemIsEnabled)
            vi = QTableWidgetItem(self.filter_map.get(c, ""))
            self.tbl_filters.setItem(r, 0, ci)
            self.tbl_filters.setItem(r, 1, vi)
        self.tbl_filters.blockSignals(False)

    def _sync_filter_map_from_grid(self):
        out = {}
        for r in range(self.tbl_filters.rowCount()):
            col = self.tbl_filters.item(r, 0).text()
            cond = self.tbl_filters.item(r, 1).text() if self.tbl_filters.item(r, 1) else ""
            out[col] = cond
        self.filter_map.update(out)

    # ---------------- Sort/Agg/Custom grid ----------------
    def _rebuild_sac_grid(self):
        cols = list(self.display_selected)
        self.tbl_sac.blockSignals(True)
        self.tbl_sac.setRowCount(0)
        for c in cols:
            r = self.tbl_sac.rowCount()
            self.tbl_sac.insertRow(r)

            col_item = QTableWidgetItem(c)
            col_item.setFlags(Qt.ItemIsSelectable | Qt.ItemIsEnabled)
            self.tbl_sac.setItem(r, 0, col_item)

            cmb_sort = QComboBox()
            cmb_sort.addItems(SORT_DIRS)
            cmb_sort.setCurrentText(self.sort_map.get(c, "None"))
            self.tbl_sac.setCellWidget(r, 1, cmb_sort)

            cmb_agg = QComboBox()
            cmb_agg.addItems(list(AGG_MAP_UI_TO_SQL.keys()))
            cmb_agg.setCurrentText(self.agg_map.get(c, "None"))
            self.tbl_sac.setCellWidget(r, 2, cmb_agg)

            txt = QLineEdit()
            txt.setPlaceholderText("e.g., Qty * 1.1  OR  Qty + Price")
            txt.setText(self.custom_map.get(c, ""))
            self.tbl_sac.setCellWidget(r, 3, txt)

            cmb_sort.currentTextChanged.connect(lambda *_: self._sync_sac_maps())
            cmb_agg.currentTextChanged.connect(lambda *_: self._sync_sac_maps())
            txt.textChanged.connect(lambda *_: self._sync_sac_maps())

        self.tbl_sac.blockSignals(False)

    def _sync_sac_maps(self):
        for r in range(self.tbl_sac.rowCount()):
            col = self.tbl_sac.item(r, 0).text()
            cmb_sort = self.tbl_sac.cellWidget(r, 1)
            cmb_agg = self.tbl_sac.cellWidget(r, 2)
            txt = self.tbl_sac.cellWidget(r, 3)
            if cmb_sort:
                self.sort_map[col] = cmb_sort.currentText()
            if cmb_agg:
                self.agg_map[col] = cmb_agg.currentText()
            if txt:
                self.custom_map[col] = txt.text()

    def _add_custom_row(self):
        alias, ok = QInputDialog.getText(self, POPUP_TITLE, "Custom Column Name (alias):")
        if not ok or not alias.strip():
            return
        QMessageBox.information(self, POPUP_TITLE, "Custom rows are reserved for next phase (kept for future).")

    # ---------------- Pivot: helpers ----------------
    def _refresh_pivot_lists(self):
        self.zone_rows.clear()
        self.zone_cols.clear()
        self.zone_vals.clear()
        for x in self.pivot_rows:
            self.zone_rows.addItem(x)
        for x in self.pivot_cols[:1]:
            self.zone_cols.addItem(x)
        for x in self.pivot_vals[:1]:
            self.zone_vals.addItem(x)

    def _is_checked_display(self, field: str) -> bool:
        for i in range(self.lst_cols_all.count()):
            it = self.lst_cols_all.item(i)
            if it.text() == field:
                return it.checkState() == Qt.Checked
        return False

    def _remove_from_all_pivot(self, field: str):
        self.pivot_rows = [x for x in self.pivot_rows if x != field]
        self.pivot_cols = [x for x in self.pivot_cols if x != field]
        self.pivot_vals = [x for x in self.pivot_vals if x != field]

    def on_pivot_drop(self, zone: str, field: str):
        # must be checked
        if not self._is_checked_display(field):
            QMessageBox.warning(self, POPUP_TITLE, "Pivot fields must be checked in Display Columns first.")
            return

        # IMPORTANT FIX: allow moving between zones by removing from all first
        self._remove_from_all_pivot(field)

        if zone == "COLUMNS":
            if len(self.pivot_cols) >= 1:
                QMessageBox.warning(self, POPUP_TITLE, "Pivot Columns allows only ONE field.")
                return
            self.pivot_cols = [field]
        elif zone == "VALUES":
            if len(self.pivot_vals) >= 1:
                QMessageBox.warning(self, POPUP_TITLE, "Pivot Values allows only ONE field.")
                return
            self.pivot_vals = [field]
        else:
            self.pivot_rows.append(field)

        self._refresh_pivot_lists()

    def on_pivot_remove(self, zone: str, field: str):
        self._remove_from_all_pivot(field)
        self._refresh_pivot_lists()

    # ---------------- mode ----------------
    def _on_mode_changed(self):
        if self.rb_raw.isChecked():
            self.mode = "RAW"
        elif self.rb_agg.isChecked():
            self.mode = "AGG"
        else:
            self.mode = "PIVOT"
        self._status(f"Mode set to {self.mode}", 0)

    # ---------------- Query context ----------------
        """
    INPUT:
        - Current UI selections:
            * Display columns
            * Filter columns + filter text
            * Sort rules
            * Aggregate rules
            * Pivot configuration
            * Mode (RAW / AGG / PIVOT)

    OUTPUT:
        - ContextJson (dict)
            * SINGLE source of truth
            * Saved in Manifest
            * Saved in Variants
            * Used for Refresh

    SIDE EFFECTS:
        - None (pure context construction)

    WHY THIS MATTERS:
        - If Refresh or Variant behaves incorrectly,
          this function is the FIRST place to check.
    """

    def _context(self) -> Dict[str, Any]:
        self._sync_filter_map_from_grid()
        self._sync_sac_maps()
        return {
            "Mode": self.mode,
            "DisplaySelected": list(self.display_selected),
            "FilterSelected": list(self.filter_selected),
            "Filters": dict(self.filter_map),
            "Sort": dict(self.sort_map),
            "Aggregate": dict(self.agg_map),
            "Custom": dict(self.custom_map),
            "Pivot": {"Rows": list(self.pivot_rows), "Columns": list(self.pivot_cols), "Values": list(self.pivot_vals)},
        }

    # ---------------- Query build ----------------
    def _pivot_distinct_values(self, pivot_col: str, where_sql: str, params: List[Any]) -> List[str]:
        cn = self.sqlc.connect()
        cur = cn.cursor()
        q = f'SELECT DISTINCT "{pivot_col}" FROM "{self.schema}"."{self.obj}" {where_sql}'.strip()
        cur.execute(q, params)
        vals = []
        for (v,) in cur.fetchall():
            if v is None:
                continue
            vals.append(str(v))
        cur.close()
        cn.close()
        vals.sort(key=lambda x: x.lower())
        return vals

    def _build_queries(self) -> Tuple[str, str, str, List[Any]]:
        if not self.schema or not self.obj:
            raise RuntimeError("Select a table/view first (type in the Table/View box).")

        ctx = self._context()
        where_sql, params = build_where(ctx["Filters"])
        display_cols = ctx["DisplaySelected"]
        custom_map_sql: Dict[str, str] = {c: (ctx["Custom"].get(c, "") or "").strip() for c in display_cols}
        sort_items: List[Tuple[str, str]] = []
        for c in display_cols:
            d = ctx["Sort"].get(c, "None")
            if d and d != "None":
                sort_items.append((c, d))
        order_sql = build_order_multi(sort_items)

        # Persist components for future Save/Refresh/Variant use
        self.last_select_cols = list(display_cols)
        self.last_where_sql = where_sql
        self.last_order_by_sql = order_sql
        self.last_params = list(params)
        if ctx["Mode"] == "RAW":
            sql = build_raw(self.schema, self.obj, display_cols, custom_map_sql, where_sql, order_sql)
            pg_sql = render_pg_sql(sql, params)
            self.last_group_by_sql = ""
            return sql, pg_sql, "RAW", params

        if ctx["Mode"] == "AGG":
            agg_func_map = {c: AGG_MAP_UI_TO_SQL.get(ctx["Aggregate"].get(c, "None"), "NONE") for c in display_cols}
            sql = build_agg(self.schema, self.obj, display_cols, agg_func_map, custom_map_sql, where_sql, order_sql)
            pg_sql = render_pg_sql(sql, params)
            group_cols = [c for c in display_cols if AGG_MAP_UI_TO_SQL.get(ctx["Aggregate"].get(c, "None"), "NONE") == "NONE"]
            self.last_group_by_sql = ("GROUP BY " + ", ".join([f'"{c}"' for c in group_cols])) if group_cols else ""
            return sql, pg_sql, "AGG", params

        if len(self.pivot_cols) != 1:
            raise RuntimeError("Pivot Columns must have exactly ONE field.")
        if len(self.pivot_vals) != 1:
            raise RuntimeError("Pivot Values must have exactly ONE field.")
        pivot_col = self.pivot_cols[0]
        pivot_val = self.pivot_vals[0]
        ui_agg = ctx["Aggregate"].get(pivot_val, "None")
        agg_sql = AGG_MAP_UI_TO_SQL.get(ui_agg, "NONE")
        if agg_sql == "NONE":
            agg_sql = "COUNT"
        pivot_in_list = self._pivot_distinct_values(pivot_col, where_sql, params)
        self._last_pivot_in_list = list(pivot_in_list)
        sql = build_pivot(self.schema, self.obj, self.pivot_rows, pivot_col, pivot_val, agg_sql, custom_map_sql, where_sql, pivot_in_list)

        # Apply ORDER BY only on Pivot ROW fields (safe; pivot columns are dynamic)
        pivot_sort_items = [(c, d) for (c, d) in (sort_items or []) if c in self.pivot_rows]
        pivot_order_sql = build_order_multi(pivot_sort_items)
        if pivot_order_sql:
            sql = f"{sql}\n{pivot_order_sql}"

        if pivot_order_sql:
            sql = f"{sql}\n{pivot_order_sql}"

        pg_sql = render_pg_sql(sql, params)
        self.last_group_by_sql = ("GROUP BY " + ", ".join([f'"{c}"' for c in self.pivot_rows])) if self.pivot_rows else ""
        return sql, pg_sql, "PIVOT", params

    # ---------------- Stats + Preview ----------------
    def _count_rows(self, where_sql: str, params: List[Any]) -> int:
        cn = self.sqlc.connect()
        cur = cn.cursor()
        q = f'SELECT COUNT(1) FROM "{self.schema}"."{self.obj}" {where_sql}'.strip()
        cur.execute(q, params)
        rc = int(cur.fetchone()[0])
        cur.close()
        cn.close()
        return rc

    def _exec_scalar(self, sql: str, params: List[Any]) -> int:
        cn = self.sqlc.connect()
        cur = cn.cursor()
        cur.execute(sql, params)
        val = cur.fetchone()
        cur.close()
        cn.close()
        return int(val[0]) if val and val[0] is not None else 0

    def _count_distinct_rows(self, cols: List[str], where_sql: str, params: List[Any]) -> int:
        # Counts output rows for GROUP/PIVOT by counting distinct combinations of the given columns.
        if not cols:
            return 1
        cols_sql = ", ".join([f'"{c}"' for c in cols])
        q = f"""SELECT COUNT(*) FROM (
    SELECT DISTINCT {cols_sql}
    FROM "{self.schema}"."{self.obj}"
    {where_sql}
) t"""
        return self._exec_scalar(q, params)

    def _count_result_rows(self, mode: str, where_sql: str, params: List[Any]) -> int:
        # Industry-correct: RAW counts base rows; AGG counts grouped result rows; PIVOT counts distinct pivot-row combinations.
        m = (mode or "RAW").upper()
        if m == "RAW":
            return self._count_rows(where_sql, params)
        if m == "AGG":
            group_cols = []
            for c in self.display_selected:
                ui = self.agg_map.get(c, "None")
                if AGG_MAP_UI_TO_SQL.get(ui, "NONE") == "NONE":
                    group_cols.append(c)
            return self._count_distinct_rows(group_cols, where_sql, params)
        # PIVOT
        return self._count_distinct_rows(list(self.pivot_rows), where_sql, params)


    def _preview_top10(self, sql: str, params: List[Any]) -> Tuple[List[str], List[Tuple[Any, ...]]]:
        cn = self.sqlc.connect()
        cur = cn.cursor()

        # Postgres LIMIT
        q = f"SELECT * FROM ( {sql} ) AS q LIMIT 10"

        cur.execute(q, params)
        cols = [d[0] for d in cur.description]
        rows = cur.fetchall()
        cur.close()
        cn.close()
        return cols, rows

    def _fill_preview(self, cols: List[str], rows: List[Tuple[Any, ...]]):
        self.tbl_preview.setColumnCount(len(cols))
        self.tbl_preview.setHorizontalHeaderLabels(cols)
        self.tbl_preview.setRowCount(len(rows))
        for i, row in enumerate(rows):
            for j, v in enumerate(row):
                self.tbl_preview.setItem(i, j, QTableWidgetItem("" if v is None else str(v)))
        self.tbl_preview.resizeColumnsToContents()

    def _clear_preview(self):
        self.tbl_preview.setRowCount(0)
        self.tbl_preview.setColumnCount(0)

    def _display_in_preview(self, headers, rows):
        """Display query results in the preview table (limited to top 10 rows and 10 columns)"""
        # Limit to first 10 columns
        preview_headers = headers[:10]
        preview_rows = []
        
        # Limit to first 10 rows and first 10 columns
        for row in rows[:10]:
            preview_rows.append(row[:10])
        
        self.tbl_preview.clear()
        self.tbl_preview.setColumnCount(len(preview_headers))
        self.tbl_preview.setRowCount(len(preview_rows))
        self.tbl_preview.setHorizontalHeaderLabels(preview_headers)

        for row_idx, row in enumerate(preview_rows):
            for col_idx, value in enumerate(row):
                item = QTableWidgetItem(str(value) if value is not None else "")
                self.tbl_preview.setItem(row_idx, col_idx, item)
        
        # Switch to Preview tab
        self.tabs.setCurrentWidget(self.tbl_preview)
        
        # Update stats to show actual counts
        col_info = f"{len(headers)} total" if len(headers) > 10 else f"{len(headers)}"
        row_info = f"{len(rows):,} total" if len(rows) > 10 else f"{len(rows)}"
        self.txt_stats.setPlainText(
            f"Loaded {row_info} rows, {col_info} columns\n"
            f"Showing first 10 rows and first 10 columns in preview"
        )


    # ---------------- Buttons ----------------
    def _on_query_stats(self):
        try:
            self._status("Building query...", 20)
            sql, pg_sql, mode, params = self._build_queries()
            self.txt_query.setPlainText(sql)
            self.txt_query_pg.setPlainText(pg_sql)

            self._status("Counting rows...", 45)
            where_sql, p = build_where(self.filter_map)
            rc = self._count_result_rows(mode, where_sql, p)

            if mode == "RAW":
                cc = len(self.display_selected)
            elif mode == "AGG":
                cc = max(1, len(self.display_selected))
            else:
                distinct = len(self._pivot_distinct_values(self.pivot_cols[0], where_sql, p)) if self.pivot_cols else 0
                cc = len(self.pivot_rows) + max(1, distinct)

            cells = rc * max(1, cc)
            warnings = []
            if rc > MAX_ROW:
                warnings.append(f"WARNING: RowCount {rc:,} > MaxRowCount {MAX_ROW:,}")
            if cells > MAX_CELL:
                warnings.append(f"WARNING: CellCount {cells:,} > MaxCellCount {MAX_CELL:,}")

            self.txt_stats.setPlainText(
                f"Object: {self.schema}.{self.obj} ({self.obj_type})\n"
                f"Mode: {mode}\n"
                f"RowCount: {rc:,}\n"
                f"ColCount(est): {cc:,}\n"
                f"CellCount(est): {cells:,}\n\n" + ("\n".join(warnings) if warnings else "OK")
            )


            # Live limits board (always visible; turns RED if limits exceeded)
            try:
                self.tbl_placeholder.setHorizontalHeaderLabels(["Metric", "Value", "Limit", "Status", "Notes"])
                self.tbl_placeholder.setRowCount(0)

                def add_row(metric: str, value: int, limit: Optional[int]):
                    r = self.tbl_placeholder.rowCount()
                    self.tbl_placeholder.insertRow(r)
                    self.tbl_placeholder.setItem(r, 0, QTableWidgetItem(metric))
                    self.tbl_placeholder.setItem(r, 1, QTableWidgetItem(f"{value:,}"))
                    self.tbl_placeholder.setItem(r, 2, QTableWidgetItem(f"{limit:,}" if limit is not None else "-"))
                    ok = (limit is None) or (value <= limit)
                    status = "OK" if ok else "EXCEEDED"
                    si = QTableWidgetItem(status)
                    if not ok:
                        si.setForeground(Qt.red)
                        si.setFont(QFont("Segoe UI", 8, QFont.Bold))
                    self.tbl_placeholder.setItem(r, 3, si)
                    self.tbl_placeholder.setItem(r, 4, QTableWidgetItem(""))
                add_row("Rows", int(rc), MAX_ROW)
                add_row("Columns (est)", int(cc), None)
                add_row("Cells (est)", int(cells), MAX_CELL)
            except Exception:
                pass

            self._status("Previewing top 10...", 75)
            cols, rows = self._preview_top10(sql, params)
            self._fill_preview(cols, rows)

            self._status("Ready", 0)
            self.tabs.setCurrentIndex(0)

        except Exception as e:
            QMessageBox.critical(self, POPUP_TITLE, f"Query + Stats failed:\n\n{e}")
            self._status("Ready", 0)
# ============================================================
# SECTION 11 — MAIN ORCHESTRATOR
# PURPOSE:
#   - Glue all steps together
# FLOW:
#   UI → Context → Variant → SQL → Excel → Manifest
# ============================================================

    def _on_load_data(self):
        self.manifest.purge_missing_sheets()
        if not self.schema or not self.obj:
            QMessageBox.warning(self, POPUP_TITLE, "Type/select a table/view first.")
            return
        if not self.display_selected:
            QMessageBox.warning(self, POPUP_TITLE, "Select at least one Display column (checkbox).")
            return

        try:
            self._status("Building query...", 20)
            sql, pg_sql, mode, params = self._build_queries()

            where_sql, p = build_where(self.filter_map)
            self._status("Checkpoint: counting rows...", 35)
            rc = self._count_result_rows(mode, where_sql, p)

            if mode == "RAW":
                cc = len(self.display_selected)
            elif mode == "AGG":
                cc = max(1, len(self.display_selected))
            else:
                distinct = len(self._pivot_distinct_values(self.pivot_cols[0], where_sql, p)) if self.pivot_cols else 0
                cc = len(self.pivot_rows) + max(1, distinct)

            cells = rc * max(1, cc)

            if rc > MAX_ROW:
                ans = QMessageBox.question(
                    self, POPUP_TITLE,
                    f"RowCount {rc:,} > MaxRowCount {MAX_ROW:,}.\n\nLoad anyway?",
                    QMessageBox.Yes | QMessageBox.No
                )
                if ans != QMessageBox.Yes:
                    write_load_result('CANCELLED', 'User cancelled load due to row limit.', {
                        'Database': self.database, 'Schema': self.schema, 'ObjectName': self.obj,
                        'Mode': mode, 'SheetName': self.sheet_name, 'StartCell': self.start_cell,
                        'RowCount': int(rc), 'ColCountEst': int(cc), 'CellCountEst': int(cells)
                    })
                    return

            if cells > MAX_CELL:
                ans = QMessageBox.question(
                    self, POPUP_TITLE,
                    f"CellCount {cells:,} > MaxCellCount {MAX_CELL:,}.\n\nLoad anyway?",
                    QMessageBox.Yes | QMessageBox.No
                )
                if ans != QMessageBox.Yes:
                    write_load_result('CANCELLED', 'User cancelled load due to cell limit.', {
                        'Database': self.database, 'Schema': self.schema, 'ObjectName': self.obj,
                        'Mode': mode, 'SheetName': self.sheet_name, 'StartCell': self.start_cell,
                        'RowCount': int(rc), 'ColCountEst': int(cc), 'CellCountEst': int(cells)
                    })
                    return

            # Try Excel operations if available, otherwise skip
            excel_available = False
            try:
                self.xl.safe_toggles(False)
                self._status("Preparing sheet...", 50)
                ws = self.xl.ensure_sheet(self.sheet_name)
                if ws:
                    excel_available = True
                else:
                    excel_available = False
    
                last_r, last_c = self.manifest.get_last_footprint(self.sheet_name)
                if last_r > 0 and last_c > 0:
                    try:
                        if ws.AutoFilterMode:
                            ws.AutoFilterMode = False
                    except Exception:
                        pass
                    try:
                        start = ws.Range(self.start_cell)
                        ws.Range(start, ws.Cells(start.Row + last_r, start.Column + last_c - 1)).ClearContents()
                    except Exception:
                        pass
            except Exception:
                # Excel not available (headless mode) - continue without it
                excel_available = False
    
            self._status("Executing query...", 70)
            cn = self.sqlc.connect()
            # Capture primary keys for save operations
            self.pk_cols = self.sqlc.primary_keys(self.schema, self.obj)
            
            # Capture column types for data validation
            col_types = self.sqlc.column_types(self.schema, self.obj)

            # Execute query and execute
            rows, headers = self.sqlc.exec_query_pg(
                sql,
                params,
            )
            loaded_rows = len(rows)
            loaded_cols = len(headers)

            # Store data for export
            self.last_loaded_headers = headers
            self.last_loaded_rows = rows

            # Display results in preview table (works in both Excel and headless mode)
            self._display_in_preview(headers, rows)
            
            # Capture context for future refresh or variant save
            ctx = self._context()
            
            # Write to Excel if available
            if excel_available:
                try:
                    self._status("Writing to Excel...", 90)
                    ws, loaded_rows, loaded_cols = self.writer.write(self.sheet_name, self.start_cell, headers, rows)
                except Exception as e:
                    QMessageBox.warning(self, POPUP_TITLE, f"Could not write to Excel: {e}\n\nResults displayed in Preview tab.")
            elif sys.platform == "darwin" or not excel_available:
                # Fallback for macOS / Headless: Prompt to update existing file
                import pandas as pd
                from PySide6.QtWidgets import QFileDialog
                fname, _ = QFileDialog.getSaveFileName(
                    self, 
                    "Update Excel File", 
                    "", 
                    "Excel Files (*.xlsx)",
                    options=QFileDialog.Option.DontConfirmOverwrite
                )
                if fname:
                    try:
                        self._status("Saving to Excel file...", 90)
                        df = pd.DataFrame(rows, columns=headers)
                        
                        # Determine mode based on file existence
                        mode = 'a' if os.path.exists(fname) else 'w'
                        if_sheet_exists = 'replace' if mode == 'a' else None
                        
                        # Use openpyxl to write without Excel
                        with pd.ExcelWriter(fname, engine='openpyxl', mode=mode, if_sheet_exists=if_sheet_exists) as writer:
                            df.to_excel(writer, sheet_name=self.sheet_name or "Sheet1", index=False)
                            
                        QMessageBox.information(self, "Success", f"Updated file:\n{fname}\n\nSheet: {self.sheet_name}")
                    except Exception as e:
                        QMessageBox.critical(self, "Save Failed", f"Could not write to file:\n{e}")

            # Detect dirty state vs last loaded variant (no event wiring needed)
            _dirty = False
            if getattr(self, 'loaded_variant', ''):
                try:
                    _dirty = (_variant_fingerprint(self._context()) != getattr(self, 'loaded_variant_fp', ''))
                except Exception:
                    _dirty = True
        
            # Variant rule:
            # - If user did NOT specify a variant for this load, auto-create 'TempDefault' and persist it.
            _orig_variant = str(getattr(self, 'variant_name', '') or '').strip()
            _auto_temp_variant = False
            if _dirty:
                # User changed UI after loading a variant without saving -> treat as TempDefault
                self.variant_name = 'TempDefault'
                _auto_temp_variant = True
            elif not _orig_variant:
                self.variant_name = 'TempDefault'
                _auto_temp_variant = True

            ctx = self._context()
            # --- PERSIST SQL CONTRACT (REQUIRED FOR REFRESH & SAVE) ---
            ctx["SQL"] = {
                "Select": ", ".join(self.last_select_cols) if hasattr(self, "last_select_cols") else "",
                "Where": self.last_where_sql if hasattr(self, "last_where_sql") else "",
                "GroupBy": self.last_group_by_sql if hasattr(self, "last_group_by_sql") else "",
                "OrderBy": self.last_order_by_sql if hasattr(self, "last_order_by_sql") else "",
                "FinalSQL": sql
            }

            # Auto-save TempDefault variant (silent overwrite) to support Refresh screen.
            if _auto_temp_variant:
                try:
                    self.sqlc.save_variant(self.user_id, self.schema, self.obj, self.obj_type, self.variant_name, ctx)
                except Exception:
                    # Do not fail load if variant persistence fails
                    pass


                        # ------------------------------------------------------------
            # Manifest: runnable SQL + each component used to build query
            # RULES:
            #   - Copy/paste into Postgres tool must work
            #   - Do NOT parse SQL text again; reuse ctx + params
            #   - Do NOT change formatting of the manifest table
            # ------------------------------------------------------------
            try:
                params_list = list(getattr(self, "last_params", []))
            except Exception:
                params_list = []

            where_clause_pg = render_pg_sql(ctx.get("SQL", {}).get("Where", "") or "", params_list) if (ctx.get("SQL", {}).get("Where", "") or "") else ""

            pivot_source_sql = ""
            pivot_build = ""
            pivot_in_list_txt = ""
            pivot_col_txt = ""
            pivot_val_txt = ""
            pivot_agg_txt = ""

            if mode == "PIVOT":
                pivot_col_txt = (self.pivot_cols[0] if getattr(self, "pivot_cols", []) else "")
                pivot_val_txt = (self.pivot_vals[0] if getattr(self, "pivot_vals", []) else "")
                ui_agg = ctx.get("Aggregate", {}).get(pivot_val_txt, "None")
                pivot_agg_txt = AGG_MAP_UI_TO_SQL.get(ui_agg, "NONE")
                if pivot_agg_txt == "NONE":
                    pivot_agg_txt = "COUNT"

                try:
                    piv_vals = list(getattr(self, "_last_pivot_in_list", []))
                except Exception:
                    piv_vals = []
                pivot_in_list_txt = ", ".join([f'"{v.replace('"', '""')}"' for v in piv_vals]) if piv_vals else ""

                val_expr = (ctx.get("Custom", {}).get(pivot_val_txt, "") or "").strip() or f'"{pivot_val_txt}"'
                row_exprs = [sql_select_item(r, (ctx.get("Custom", {}).get(r, "") or "")) for r in (getattr(self, "pivot_rows", []) or [])]
                base_parts = []
                if row_exprs:
                    base_parts.append(", ".join(row_exprs))
                base_parts.append(f'"{pivot_col_txt}"')
                base_parts.append(f'{val_expr} AS "Value"')
                base_select = ", ".join([p for p in base_parts if p])

                pivot_source_sql_param = f"""SELECT {base_select}
    FROM "{self.schema}"."{self.obj}"
    {ctx.get('SQL', {}).get('Where', '')}""".strip()
                pivot_source_sql = render_pg_sql(pivot_source_sql_param, params_list) if pivot_source_sql_param else ""
                # Store "Case" pivot equivalent or keep empty since we no longer use PIVOT syntax
                # For manifest purpose, capturing the CASE logic is hard. 
                # We'll just store a descriptive string or the actual PIVOT SQL if we wanted.
                # But since we generate CASE statements, 'PivotBuild' metadata is less relevant or different.
                # Let's just use a placeholder or the simplified logic representation.
                pivot_build = f"PIVOT (CASE logic for {pivot_agg_txt} on {pivot_col_txt})"

            try:
                params_json = json.dumps(params_list, ensure_ascii=False)
            except Exception:
                params_json = "[]"

            try:
                decomp_json = json.dumps({
                    "Mode": mode,
                    "SQL": ctx.get("SQL", {}),
                    "Pivot": ctx.get("Pivot", {}),
                    "Aggregate": ctx.get("Aggregate", {}),
                    "Sort": ctx.get("Sort", {}),
                    "Filters": ctx.get("Filters", {}),
                }, ensure_ascii=False)
            except Exception:
                decomp_json = "{}"

            payload = {
                "UserID": self.user_id,
                "Database": self.database,
                "Schema": self.schema,
                "ObjectName": self.obj,
                "ObjectType": self.obj_type,
                "Mode": mode,
                "VariantName": self.variant_name,
                "Context": ctx,
                "SheetName": self.sheet_name,
                "StartCell": self.start_cell,
                "LoadedRows": loaded_rows,
                "LoadedCols": loaded_cols,
                "Status": "LOADED",
                "ExecutableSQL": pg_sql,
                "SqlPG": pg_sql,
                "WhereClause": where_clause_pg,
                "GroupByClause": ctx.get("SQL", {}).get("GroupBy", "") or "",
                "OrderByClause": ctx.get("SQL", {}).get("OrderBy", "") or "",
                "SelectClause": ctx.get("SQL", {}).get("Select", "") or "",
                "FromClause": f"{self.schema}.{self.obj}",
                "PivotBuild": pivot_build,
                "PivotSourceSQL": pivot_source_sql,
                "PivotInList": pivot_in_list_txt,
                "PivotColumn": pivot_col_txt,
                "PivotValue": pivot_val_txt,
                "PivotAgg": pivot_agg_txt,
                "ParamsJson": params_json,
                "DecompJson": decomp_json,
                # SaveData metadata
                "PrimaryKeysJson": json.dumps(self.pk_cols, ensure_ascii=False),
                "ColumnListJson": json.dumps(headers, ensure_ascii=False),
                "ColumnTypesJson": json.dumps(col_types, ensure_ascii=False),
                "RowHashAlgorithm": "SHA256",
                # Audit trail
                "ActionType": "LOAD",
                "ParentRequestID": "",
            }
            
            # Compute and store row hashes for concurrency detection
            if self.pk_cols:
                row_hashes = {}
                try:
                    for row in rows:
                        row_dict = dict(zip(headers, row))
                        pk_tuple = tuple(normalize(row_dict.get(pk)) for pk in self.pk_cols)
                        # Skip rows with NULL PKs
                        if not any(pk is None for pk in pk_tuple):
                            # Convert pk_tuple to string for JSON serialization
                            pk_key = json.dumps(list(pk_tuple), ensure_ascii=False)
                            # Compute hash with type-aware normalization
                            # Normalize values based on column types
                            normalized_row = {}
                            for col in headers:
                                val = row_dict.get(col)
                                dtype = col_types.get(col, "").lower()
                                # Apply same normalization logic as SaveData
                                if val is None or val == "":
                                    normalized_row[col] = None
                                elif dtype in ("integer", "bigint", "smallint", "int", "int2", "int4", "int8"):
                                    try:
                                        normalized_row[col] = int(float(val))
                                    except:
                                        normalized_row[col] = val
                                elif dtype in ("numeric", "decimal", "double precision", "real", "float", "float4", "float8"):
                                    try:
                                        normalized_row[col] = float(val)
                                    except:
                                        normalized_row[col] = val
                                elif isinstance(val, str):
                                    normalized_row[col] = val.strip()
                                else:
                                    normalized_row[col] = val
                            
                            # Compute hash from normalized values
                            values = [str(normalized_row.get(c)) for c in headers]
                            payload = "|".join(values)
                            row_hashes[pk_key] = hashlib.sha256(payload.encode("utf-8")).hexdigest()
                    payload["RowHashMapJson"] = json.dumps(row_hashes, ensure_ascii=False)
                except Exception:
                    # Don't fail load if hash computation fails
                    payload["RowHashMapJson"] = "{}"
            else:
                payload["RowHashMapJson"] = "{}"
            
            req, stamp = self.manifest.insert(payload)

            # Excel-driven: write result JSON for Excel to display final message
            write_load_result('SUCCESS', 'Load completed successfully.', {
                'Database': self.database,
                'Schema': self.schema,
                'ObjectName': self.obj,
                'ObjectType': self.obj_type,
                'Mode': mode,
                'VariantName': self.variant_name,
                'SheetName': self.sheet_name,
                'StartCell': self.start_cell,
                'LoadedRows': int(loaded_rows),
                'LoadedCols': int(loaded_cols),
                'RequestID': req,
                'LoadStamp': stamp,
                'SelectCols': getattr(self, 'last_select_cols', []),
                'WhereSql': getattr(self, 'last_where_sql', ''),
                'GroupBySql': getattr(self, 'last_group_by_sql', ''),
                'OrderBySql': getattr(self, 'last_order_by_sql', ''),
                'Params': getattr(self, 'last_params', []),
                'SqlStructured': sql,
                'SqlPG': pg_sql,
            })

            self.xl.status(f"Loaded {self.schema}.{self.obj} -> {self.sheet_name} ({loaded_rows}x{loaded_cols})")
            QMessageBox.information(
                self, POPUP_TITLE,
                f"Load Complete\n\nObject: {self.schema}.{self.obj}\nMode: {mode}\nSheet: {self.sheet_name}\n"
                f"Rows: {loaded_rows}\nCols: {loaded_cols}\nRequestID: {req}\nTime: {stamp}"
            )
            # v13: remember ONLY the variant actually used to load
            save_last_variant(self.user_id, self.database, self.schema, self.obj, self.variant_name)
            self.loaded_variant = self.variant_name
            self.loaded_variant_fp = _variant_fingerprint(self._context())

            self._status("Ready", 0)
            self.tabs.setCurrentIndex(0)

        except Exception as e:
            write_load_result('ERROR', f'Load failed: {e}', {
                'Database': getattr(self, 'database', ''),
                'Schema': getattr(self, 'schema', ''),
                'ObjectName': getattr(self, 'obj', ''),
                'Mode': getattr(self, 'mode', ''),
                'SheetName': getattr(self, 'sheet_name', ''),
                'StartCell': getattr(self, 'start_cell', DEFAULT_START_CELL),
                'SqlPG': self.txt_query_pg.toPlainText() if hasattr(self, 'txt_query_pg') else '',
            })
            QMessageBox.critical(self, POPUP_TITLE, f"Load failed:\n\n{e}")
            self._status("Ready", 0)
        finally:
            self.xl.safe_toggles(True)

    def _on_reset(self):
        self.variant_name = ""
        self.display_selected = []
        self.filter_selected = []
        self.filter_map = {}
        self.sort_map = {}
        self.agg_map = {}
        self.custom_map = {}
        self.pivot_rows, self.pivot_cols, self.pivot_vals = [], [], []
        self._refresh_pivot_lists()

        self.lst_cols_all.blockSignals(True)
        for i in range(self.lst_cols_all.count()):
            self.lst_cols_all.item(i).setCheckState(Qt.Unchecked)
        self.lst_cols_all.blockSignals(False)

        self.lst_filter_select.blockSignals(True)
        for i in range(self.lst_filter_select.count()):
            self.lst_filter_select.item(i).setCheckState(Qt.Unchecked)
        self.lst_filter_select.blockSignals(False)

        self._rebuild_filter_grid()
        self._rebuild_sac_grid()
        self.txt_query.setPlainText("")
        self.txt_query_pg.setPlainText("")
        self.txt_stats.setPlainText("")
        self._clear_preview()

        self.rb_raw.setChecked(True)
        self.mode = "RAW"
        self._status("Reset done", 0)

    def _on_hard_stop(self):
        ans = QMessageBox.question(
            self, POPUP_TITLE,
            "Hard Stop will kill the Python program immediately.\n\nProceed?",
            QMessageBox.Yes | QMessageBox.No
        )
        if ans == QMessageBox.Yes:
            try:
                self.xl.safe_toggles(True)
            except Exception:
                pass
            os._exit(1)

    # ---------------- Variants ----------------
    def _on_save_variant(self):
        if not self.schema or not self.obj:
            QMessageBox.warning(self, POPUP_TITLE, "Select a table/view first.")
            return

        # If a variant was loaded last, default to it (user can change).
        default_name = str(getattr(self, 'variant_name', '') or '')
        vname, ok = QInputDialog.getText(self, POPUP_TITLE, "Variant Name:", QLineEdit.Normal, default_name)
        if not ok:
            return
        vname = (vname or '').strip()
        if not vname:
            return

        try:
            # If already exists, ask overwrite / rename / cancel
            if self.sqlc.variant_exists(self.user_id, self.schema, self.obj, vname):
                msg = (
                    f"Variant '{vname}' already exists for {self.schema}.{self.obj}.\n\n"
                    "Yes = Overwrite\nNo = Change Name\nCancel = No action"
                )
                ans = QMessageBox.question(
                    self, POPUP_TITLE, msg,
                    QMessageBox.Yes | QMessageBox.No | QMessageBox.Cancel, QMessageBox.Cancel
                )
                if ans == QMessageBox.Cancel:
                    return
                if ans == QMessageBox.No:
                    # loop until new unique name or cancel
                    while True:
                        v2, ok2 = QInputDialog.getText(self, POPUP_TITLE, "Enter New Variant Name:", QLineEdit.Normal, vname)
                        if not ok2:
                            return
                        v2 = (v2 or '').strip()
                        if not v2:
                            return
                        if self.sqlc.variant_exists(self.user_id, self.schema, self.obj, v2):
                            QMessageBox.information(self, POPUP_TITLE, f"Variant '{v2}' already exists. Choose a different name.")
                            continue
                        vname = v2
                        break
                # Yes -> overwrite (fall through)

            ctx = self._context()
            self.sqlc.save_variant(self.user_id, self.schema, self.obj, self.obj_type, vname, ctx)
            self.variant_name = vname
            QMessageBox.information(self, POPUP_TITLE, f"Variant '{vname}' saved.")
            # Saved variant now matches current UI state
            self.variant_name = vname
            self.loaded_variant = vname
            self.loaded_variant_fp = _variant_fingerprint(self._context())
        except Exception as e:
            QMessageBox.critical(self, POPUP_TITLE, f"Save Variant failed:\n\n{e}")
    
    def _on_load_variant(self):
        if not self.schema or not self.obj:
            QMessageBox.warning(self, POPUP_TITLE, "Select a table/view first.")
            return
        try:
            items = self.sqlc.list_variants(self.user_id, self.schema, self.obj)
            if not items:
                QMessageBox.information(self, POPUP_TITLE, "No variants found.")
                return

            last = load_last_variant(self.user_id, self.database, self.schema, self.obj)
            idx = 0
            if last and last in items:
                idx = items.index(last)

            pick, ok = QInputDialog.getItem(self, POPUP_TITLE, "Select Variant:", items, idx, False)
            if not ok or not pick:
                return

            ctx = self.sqlc.load_variant(self.user_id, self.schema, self.obj, pick)
            self._apply_context(ctx)
            self.variant_name = pick
            self.loaded_variant = pick
            self.loaded_variant_fp = _variant_fingerprint(self._context())
            QMessageBox.information(self, POPUP_TITLE, f"Variant '{pick}' loaded.")
            self._status("Variant applied to UI", 0)

        except Exception as e:
            QMessageBox.critical(self, POPUP_TITLE, f"Load Variant failed:\n\n{e}")
    def _apply_context(self, ctx: Dict[str, Any]):
        m = (ctx.get("Mode", "RAW") or "RAW").upper()
        if m == "RAW":
            self.rb_raw.setChecked(True)
        elif m == "AGG":
            self.rb_agg.setChecked(True)
        else:
            self.rb_pivot.setChecked(True)
        self.mode = m

        disp = ctx.get("DisplaySelected", []) or []
        self.lst_cols_all.blockSignals(True)
        for i in range(self.lst_cols_all.count()):
            it = self.lst_cols_all.item(i)
            it.setCheckState(Qt.Checked if it.text() in disp else Qt.Unchecked)
        self.lst_cols_all.blockSignals(False)
        self.display_selected = list(disp)

        self.custom_map = ctx.get("Custom", {}) or {}
        self.sort_map = ctx.get("Sort", {}) or {}
        self.agg_map = ctx.get("Aggregate", {}) or {}

        self._rebuild_sac_grid()

        filt_sel = ctx.get("FilterSelected", []) or []
        filt_map = ctx.get("Filters", {}) or {}
        self.lst_filter_select.blockSignals(True)
        for i in range(self.lst_filter_select.count()):
            it = self.lst_filter_select.item(i)
            it.setCheckState(Qt.Checked if it.text() in filt_sel else Qt.Unchecked)
        self.lst_filter_select.blockSignals(False)
        self.filter_selected = list(filt_sel)
        self.filter_map = dict(filt_map)
        self._rebuild_filter_grid()

        pv = ctx.get("Pivot", {}) or {}
        self.pivot_rows = pv.get("Rows", []) or []
        self.pivot_cols = (pv.get("Columns", []) or [])[:1]
        self.pivot_vals = (pv.get("Values", []) or [])[:1]
        self._refresh_pivot_lists()
        self._status("Variant applied to UI", 0)


    def _on_upload_click(self):
        """Handle Upload Data click"""
        from PySide6.QtWidgets import QFileDialog
        import os
        fname, _ = QFileDialog.getOpenFileName(
            self, 
            "Open File to Upload", 
            "", 
            "Data Files (*.csv *.xlsx *.xls);;CSV Files (*.csv);;Excel Files (*.xlsx *.xls);;All Files (*)"
        )
        if not fname:
            return

        # Get sheet names if it's an Excel file (.xlsx or .xls)
        sheet_names = []
        if fname.lower().endswith(('.xlsx', '.xls')):
            try:
                import pandas as pd
                excel_file = pd.ExcelFile(fname)
                sheet_names = excel_file.sheet_names
            except Exception as e:
                QMessageBox.warning(self, "Warning", f"Could not read Excel sheets: {e}")
                return

        # If Excel file, show dropdown of sheets with "All Sheets" option
        if sheet_names:
            # Add "All Sheets" option at the beginning
            options = ["[Upload All Sheets]"] + sheet_names
            selection, ok = QInputDialog.getItem(
                self, 
                "Select Sheet", 
                "Select sheet to upload (or upload all):", 
                options, 
                0,  # default to "All Sheets"
                False  # not editable
            )
            
            if not ok:
                return
            
            # If user selected "All Sheets", upload each sheet as a separate table
            if selection == "[Upload All Sheets]":
                try:
                    uploaded_count = 0
                    for sheet_name in sheet_names:
                        self._perform_upload(fname, sheet_name)
                        uploaded_count += 1
                    
                    self._load_objects()  # Refresh table list
                    QMessageBox.information(
                        self, 
                        "Success", 
                        f"Uploaded {uploaded_count} sheets:\n" + "\n".join(f"• {s}" for s in sheet_names)
                    )
                except Exception as e:
                    QMessageBox.critical(self, "Upload Failed", str(e))
                return
            else:
                table = selection
        else:
            # For CSV files, just suggest the filename as the table name
            # User specifically requested NOT to see existing DB tables
            suggested_name = os.path.splitext(os.path.basename(fname))[0]
            
            # Just offer the filename as an option (editable so they can change it)
            options = [suggested_name]
            
            selection, ok = QInputDialog.getItem(
                self,
                "Target Table",
                "Enter or confirm table name:",
                options,
                0,    # default to first item
                True  # editable=True so they can type a different name
            )
            
            if not ok:
                return
            
            table = selection
            
        try:
            self._perform_upload(fname, table)
            self._load_objects() # Refresh table list
            QMessageBox.information(self, "Success", f"Data uploaded to {table}")
        except Exception as e:
            QMessageBox.critical(self, "Upload Failed", str(e))

    def _on_export_to_excel(self):
        """Export data to a new Excel file (executes query like Load Data)"""
        try:
            # Validation: Check if table/view is selected
            if not self.obj:
                QMessageBox.warning(self, "No Table Selected", "Please select a table or view first.")
                return
            
            # Check if at least one column is selected for display
            if not self.display_selected:
                QMessageBox.warning(self, "No Columns", "Select at least one Display column (checkbox).")
                return
            
            # Ask user where to save the file FIRST
            from PySide6.QtWidgets import QFileDialog
            import pandas as pd
            
            suggested_name = f"{self.obj}_{self.database}.xlsx" if self.obj else "export.xlsx"
            
            fname, _ = QFileDialog.getSaveFileName(
                self,
                "Export to Excel",
                suggested_name,
                "Excel Files (*.xlsx);;All Files (*)"
            )
            
            if not fname:
                return
            
            # Ensure .xlsx extension
            if not fname.lower().endswith('.xlsx'):
                fname += '.xlsx'
            
            self._status("Fetching data from database...", 10)
            
            # Execute query using the SAME method as Load Data
            sql, pg_sql, mode, params = self._build_queries()
            
            cn = self.sqlc.connect()
            rows, headers = self.sqlc.exec_query_pg(sql, params)
            
            self._status(f"Exporting {len(rows):,} rows to Excel...", 50)
            
            # Convert to DataFrame
            df = pd.DataFrame(rows, columns=headers)
            
            # Auto-convert columns to appropriate types
            for col in df.columns:
                try:
                    df[col] = pd.to_numeric(df[col], errors='ignore')
                except:
                    pass
                
                if df[col].dtype == 'object':
                    try:
                        df[col] = pd.to_datetime(df[col], errors='ignore')
                    except:
                        pass
            
            # Export to Excel
            df.to_excel(fname, index=False, sheet_name=self.sheet_name or 'Data')
            
            self._status("Export complete!", 100)
            
            QMessageBox.information(
                self,
                "Export Successful",
                f"Exported {len(rows):,} rows to:\n{fname}"
            )
            
        except Exception as e:
            import traceback
            error_msg = f"Export error: {str(e)}\n\n{traceback.format_exc()}"
            self._status("Export failed", 0)
            QMessageBox.critical(self, "Export Failed", error_msg)

    def _perform_upload(self, fname, table):
        import csv
        import pandas as pd
        
        rows = []
        headers = []
        
        if fname.lower().endswith(('.xlsx', '.xls')):
            # Read Excel using pandas from the sheet that matches table name
            try:
                # Try to read the sheet with the same name as the table
                df = pd.read_excel(fname, sheet_name=table)
            except Exception:
                # If that fails, read the first sheet
                df = pd.read_excel(fname)
            
            # Convert to list of lists, treating NaN as None
            df = df.where(pd.notnull(df), None)
            headers = list(df.columns)
            rows = df.values.tolist()
        else:
            # Read CSV
            with open(fname, 'r', encoding='utf-8') as f:
                # Analyze sample to guess delimiter
                sample = f.read(1024)
                f.seek(0)
                try:
                    dialect = csv.Sniffer().sniff(sample)
                except csv.Error:
                    dialect = csv.get_dialect('excel')
                    
                reader = csv.reader(f, dialect)
                headers = next(reader)
                rows = list(reader)
            
        if not rows:
            return
        # Insert
        self.sqlc.upload_data(table, headers, rows)


    def _on_refresh_data(self):
        """GAP #3: Launch RefreshData.py"""
        import sys
        import subprocess
        import os
        from PySide6.QtWidgets import QMessageBox

        if sys.platform != "win32":
            QMessageBox.information(
                self, 
                "Windows Only Feature", 
                "Refresh Data requires Excel automation which is only available on Windows.\n\n"
                "On macOS/Linux, please use 'Load Data' to refresh the sheet from the database."
            )
            return
        
        try:
            script_dir = os.path.dirname(os.path.abspath(__file__))
            refresh_script = os.path.join(script_dir, "RefreshData.py")
            if not os.path.exists(refresh_script):
                QMessageBox.warning(self, "Refresh Unavailable", "RefreshData.py not found.")
                return
            python_exe = sys.executable
            if sys.platform == "darwin":
                subprocess.Popen([python_exe, refresh_script])
            elif sys.platform == "win32":
                subprocess.Popen([python_exe, refresh_script], creationflags=subprocess.CREATE_NEW_CONSOLE)
            else:
                subprocess.Popen([python_exe, refresh_script])
            QMessageBox.information(self, "Refresh Launched", "RefreshData window opened.")
        except Exception as e:
            QMessageBox.critical(self, "Refresh Error", f"Failed:\n{e}")

# ============================================================
# MAIN
# ============================================================
def main():
    app_id = "LoadData_SingleInstance_Key"
    
    # Try to connect to existing instance
    socket = QLocalSocket()
    socket.connectToServer(app_id)
    if socket.waitForConnected(500):
        # Connected -> Instance exists -> Wake it up
        socket.write(b"WAKEUP")
        socket.flush()
        socket.waitForBytesWritten(1000)
        sys.exit(0)
    
    # No instance -> Start new one
    app = QApplication(sys.argv)
    app.setFont(QFont("Segoe UI", 8))
    
    # Create server for future instances
    server = QLocalServer()
    server.removeServer(app_id) # Cleanup stale
    if not server.listen(app_id):
        # Fallback if listen fails (rare)
        pass
        
    # AUTHENTICATION
    login = LoginDialog()
    if login.exec() != QDialog.Accepted:
        sys.exit(0)
        
    ui = LoadDataUI()
    
    def handle_new_connection():
        # Read signal from new instance
        client_socket = server.nextPendingConnection()
        if client_socket.waitForReadyRead(100):
            # msg = client_socket.readAll()
            pass
        
        # Activate Window
        ui.showNormal()
        ui.raise_()
        ui.activateWindow()
        
    server.newConnection.connect(handle_new_connection)
    
    ui.show()
    ui.txt_table.setFocus()
    sys.exit(app.exec())

# ============================================================
# SECTION 12 — APPLICATION ENTRY POINT
# PURPOSE:
#   - Launch UI in detached mode
#   - Ensure single instance
# ============================================================

# ============================================================
# APPLICATION ENTRY POINT  (DO NOT MODIFY)
# ============================================================
def fatal_error(msg: str):
    app = QApplication.instance() or QApplication(sys.argv)
    QMessageBox.critical(None, POPUP_TITLE, msg)
    sys.exit(1)

if __name__ == "__main__":
    try:
        # Always run from script folder
        os.chdir(os.path.dirname(os.path.abspath(__file__)))
        main()

    except Exception:
        fatal_error(traceback.format_exc())