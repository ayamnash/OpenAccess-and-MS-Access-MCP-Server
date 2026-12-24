import os
import json
import shutil
import tempfile
import re
import gc
import time
import logging
from contextlib import contextmanager
from typing import Callable, Tuple, Optional, List, Dict, Any

from fastmcp import FastMCP

try:
    import pyodbc
except ImportError:
    pyodbc = None  # Optional legacy ODBC fallback

try:
    import win32com.client
    from win32com.client import Dispatch
except ImportError:
    win32com = None
    Dispatch = None

try:
    import pythoncom
except ImportError:
    pythoncom = None

import core_bridge
from graph_tools import AccessGraphEngine
import oa_tools

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)

mcp = FastMCP("Flexible Access DB MCP")


# --- Configuration ---
class Config:
    """Configuration settings for the MCP server."""
    LOCK_TIMEOUT = 10      # seconds to wait for lock release
    CLEANUP_DELAY = 0.35   # seconds to wait after COM close
    MAX_RETRIES = 3        # maximum retry attempts for transient errors
    RETRY_DELAY = 1.0      # seconds between retries
    POLL_INTERVAL = 0.5    # seconds between lock file checks
    DEFAULT_MAX_ROWS = 100 # default row limit for SELECT queries


# --- Batch Mode State ---
_batch_mode_db: Optional[str] = None
_batch_mode_access = None


# --- COM & Path Helpers ---

@contextmanager
def _com_apartment():
    """Safely initialize and uninitialize COM for the current thread."""
    co_inited = False
    if pythoncom is not None:
        try:
            pythoncom.CoInitialize()
            co_inited = True
        except Exception as e:
            logger.debug(f"CoInitialize skipped/already initialized: {e}")
    try:
        yield
    finally:
        gc.collect()
        if co_inited and pythoncom is not None:
            try:
                pythoncom.CoUninitialize()
            except Exception as e:
                logger.debug(f"CoUninitialize warning: {e}")


def _close_owned_access(access_obj, save_changes: bool = True) -> None:
    """Close ONLY the Access.Application instance created by this server (never kills user's other Access windows)."""
    if access_obj is None:
        return
    quit_flag = 1 if save_changes else 2  # 1 = acQuitSaveAll, 2 = acQuitSaveNone (NEVER 0 = acQuitPrompt!)
    try:
        try:
            access_obj.CloseCurrentDatabase()
        except Exception:
            pass
        access_obj.Quit(quit_flag)
    except Exception as e:
        logger.debug(f"Access Quit({quit_flag}) warning: {e}")
    finally:
        del access_obj
        gc.collect()
        time.sleep(Config.CLEANUP_DELAY)


def _with_access_database(db_name: str, operation_func: Callable) -> Any:
    """Execute a COM Access.Application operation with strict cleanup and thread-safe COM lifecycle."""
    global _batch_mode_access, _batch_mode_db
    path = get_db_path(db_name)

    if _batch_mode_access is not None and _batch_mode_db and get_db_path(_batch_mode_db).lower() == path.lower():
        logger.debug(f"Using existing batch connection for {path}")
        return operation_func(_batch_mode_access)

    with _com_apartment():
        access = None
        try:
            logger.info(f"Opening database via COM: {path}")
            access = win32com.client.Dispatch("Access.Application")
            access.Visible = False
            access.OpenCurrentDatabase(path)

            result = operation_func(access)

            try:
                access.DoCmd.Save()
            except Exception as e:
                logger.debug(f"DoCmd.Save skipped: {e}")

            _close_owned_access(access, save_changes=True)
            access = None
            return result
        except win32com.client.pywintypes.com_error as e:
            logger.error(f"COM error in database operation: {e}")
            raise Exception(f"COM error: {str(e)}")
        finally:
            if access is not None:
                _close_owned_access(access, save_changes=False)


def _get_lock_file_path(db_path: str) -> str:
    """Return the matching Jet/ACE lock file path (.laccdb for .accdb, .ldb for .mdb), case-insensitive."""
    root, ext = os.path.splitext(db_path)
    if ext.lower() == ".mdb":
        return root + ".ldb"
    return root + ".laccdb"


def is_database_locked(db_path: str) -> bool:
    """Check if database has an active lock file (.laccdb or .ldb)."""
    lock_file = _get_lock_file_path(db_path)
    locked = os.path.exists(lock_file)
    if locked:
        logger.warning(f"Database is locked: {lock_file}")
    return locked


def wait_for_lock_release(db_path: str, timeout: Optional[int] = None) -> Tuple[bool, str]:
    """Wait for lock file (.laccdb / .ldb) to be released."""
    if timeout is None:
        timeout = Config.LOCK_TIMEOUT

    lock_file = _get_lock_file_path(db_path)
    if not os.path.exists(lock_file):
        return True, "Database is not locked"

    logger.info(f"Waiting for lock release: {lock_file} (timeout: {timeout}s)")
    start_time = time.time()
    while os.path.exists(lock_file):
        if (time.time() - start_time) > timeout:
            msg = f"Timeout: Database still locked after {timeout} seconds ({lock_file}). Please close MS Access or OpenAccess Studio."
            logger.error(msg)
            return False, msg
        time.sleep(Config.POLL_INTERVAL)

    logger.info(f"Lock released after {time.time() - start_time:.1f} seconds")
    return True, "Lock released"


def _validate_database_name(db_name: str) -> Tuple[bool, str]:
    """Validate database name or path."""
    if not db_name or not db_name.strip():
        return False, "Database name cannot be empty"
    if '..' in db_name:
        return False, "Database name cannot contain '..' (path traversal)"
    return True, ""


def _quote_ident(name: str) -> str:
    """Safely wrap an Access identifier in square brackets."""
    clean = str(name or "").strip()
    if clean.startswith("[") and clean.endswith("]"):
        clean = clean[1:-1].strip()
    if not clean or "]" in clean or "\x00" in clean:
        raise ValueError(f"Invalid SQL identifier: {name!r}")
    return f"[{clean}]"


def get_db_path(db_name: str) -> str:
    """Resolve full path for an Access database (.accdb or .mdb), preserving existing extensions."""
    raw = str(db_name or "").strip().strip('"').strip("'")
    low = raw.lower()
    has_db_ext = low.endswith(".accdb") or low.endswith(".mdb")

    if os.path.isabs(raw):
        return raw if has_db_ext else raw + ".accdb"

    target = raw if has_db_ext else raw + ".accdb"

    current_dir_path = os.path.join(os.getcwd(), target)
    if os.path.exists(current_dir_path):
        return current_dir_path

    home_dir_path = os.path.join(os.path.expanduser("~"), target)
    if os.path.exists(home_dir_path):
        return home_dir_path

    return current_dir_path


def get_driver() -> str:
    """Find a suitable Microsoft Access ODBC driver."""
    if pyodbc is None:
        raise RuntimeError(
            "pyodbc is not installed and OpenAccess Studio executable was not found. "
            "Set OPENACCESS_EXE to OpenAccessStudio_win64.exe (or OpenAccessStudio_win32.exe)."
        )
    drivers = pyodbc.drivers()
    for d in (
        "Microsoft Access Driver (*.mdb, *.accdb)",
        "Microsoft Access Driver (*.accdb)",
        "Microsoft Access Driver (*.mdb)"
    ):
        if d in drivers:
            return d
    raise Exception("Microsoft Access ODBC driver not found")


def _format_query_table(columns: List[str], rows: List[List[Any]], limit: int, truncated: bool) -> str:
    if rows:
        header_note = (
            f"{len(rows)}+ rows (showing first {limit}; pass max_rows to see more)"
            if truncated
            else f"{len(rows)} rows"
        )
        result = f"Query Results ({header_note}):\n"
        result += " | ".join(f"{col:<15}" for col in columns) + "\n"
        result += "-" * (len(columns) * 17) + "\n"
        for row in rows:
            result += " | ".join(f"{str(val):<15}" for val in row) + "\n"
        return result
    return "No results found"


def _is_action_sql(sql: str) -> bool:
    s = sql.lstrip()
    if not s:
        return False
    first = re.split(r"\s+", s, maxsplit=1)[0].upper()
    return first in ("INSERT", "UPDATE", "DELETE", "CREATE", "ALTER", "DROP", "GRANT", "REVOKE")


def _run_query_internal(db_name: str, sql: str, max_rows: int = Config.DEFAULT_MAX_ROWS) -> str:
    """Execute any SQL query with row-cap protection and support for SELECT / PARAMETERS / TRANSFORM."""
    path = get_db_path(db_name)
    limit = max(1, min(5000, int(max_rows or Config.DEFAULT_MAX_ROWS)))

    if core_bridge.is_available():
        try:
            client = core_bridge.get_client()
            clean_sql = sql.strip()
            if _is_action_sql(clean_sql):
                res = client.execute_command(path, clean_sql)
                affected = res.get("recordsAffected")
                if affected is not None and int(affected) >= 0:
                    return f"Query executed successfully ({int(affected)} row(s) affected)"
                return "Query executed successfully"
            res = client.query_page(path, clean_sql, offset=0, limit=limit, include_total=False)
            columns = [str(c.get("name") or "") for c in (res.get("columns") or [])]
            raw_rows = res.get("rows") or []
            rows = [list(r.get("values") or []) for r in raw_rows]
            truncated = bool(res.get("hasMore"))
            return _format_query_table(columns, rows, limit, truncated)
        except Exception as e:
            return f"Error: {str(e)}"

    driver = get_driver()
    conn_str = f"DRIVER={{{driver}}};DBQ={path};"

    try:
        with pyodbc.connect(conn_str) as conn:
            cursor = conn.cursor()
            cursor.execute(sql)

            if cursor.description is not None:
                columns = [col[0] for col in cursor.description]
                rows = cursor.fetchmany(limit + 1)
                truncated = len(rows) > limit
                if truncated:
                    rows = rows[:limit]

                if rows:
                    header_note = f"{len(rows)}+ rows (showing first {limit}; pass max_rows to see more)" if truncated else f"{len(rows)} rows"
                    result = f"Query Results ({header_note}):\n"
                    result += " | ".join(f"{col:<15}" for col in columns) + "\n"
                    result += "-" * (len(columns) * 17) + "\n"
                    for row in rows:
                        result += " | ".join(f"{str(val):<15}" for val in row) + "\n"
                    return result
                return "No results found"
            else:
                affected = cursor.rowcount
                conn.commit()
                if affected is not None and affected >= 0:
                    return f"Query executed successfully ({affected} row(s) affected)"
                return "Query executed successfully"
    except Exception as e:
        return f"Error: {str(e)}"


def sanitize_access_schema(schema: str) -> str:
    """Translate common SQL DDL types to MS Access DDL syntax."""
    replacements = {
        r"\bAUTOINCREMENT\b": "COUNTER",
        r"\bINTEGER\b": "LONG",
        r"\bINT\b": "LONG",
        r"\bBIGINT\b": "LONG",
        r"\bBOOLEAN\b": "YESNO",
        r"\bBIT\b": "YESNO",
        r"\bLONGTEXT\b": "MEMO",
        r"\bTEXT\(MAX\)": "MEMO",
        r"\bDECIMAL\([^)]+\)": "CURRENCY",
        r"\bNUMERIC\([^)]+\)": "CURRENCY",
    }
    for pattern, repl in replacements.items():
        schema = re.sub(pattern, repl, schema, flags=re.IGNORECASE)

    schema = re.sub(r"DEFAULT\s+NOW\(\)", "", schema, flags=re.IGNORECASE)
    schema = re.sub(r"DEFAULT\s+CURRENT_TIMESTAMP", "", schema, flags=re.IGNORECASE)
    schema = re.sub(r"DEFAULT\s+TRUE", "", schema, flags=re.IGNORECASE)
    schema = re.sub(r"DEFAULT\s+-1", "", schema, flags=re.IGNORECASE)
    schema = re.sub(r"DEFAULT\s+0", "", schema, flags=re.IGNORECASE)
    schema = re.sub(r"DEFAULT\s+'[^']*'", "", schema, flags=re.IGNORECASE)

    reserved_words = ["Status", "Notes", "Description", "Name", "Date", "User"]
    for word in reserved_words:
        schema = re.sub(rf"(?<!\[)\b{word}\b(?!\])", f"[{word}]", schema, flags=re.IGNORECASE)

    schema = re.sub(r"\s{2,}", " ", schema)
    schema = re.sub(r",\s*\)", ")", schema)
    schema = re.sub(r"\(\s*,", "(", schema)
    return schema.strip()


# --- MS Access Session & Database Core Tools ---

@mcp.tool()
def save_and_close_access_database(db_name: str, force_close: bool = False) -> dict:
    """Save all changes and close the active OpenAccess Core handle and any MS Access window matching db_name."""
    core_closed = core_bridge.close_active_db()
    if win32com is None:
        return {
            "success": True,
            "message": "OpenAccess Core database handle closed cleanly." if core_closed else "No active database handle was open.",
            "lock_file_released": True,
            "core_bridge_closed": core_closed,
        }
    with _com_apartment():
        try:
            access_app = win32com.client.GetActiveObject("Access.Application")
            current_db = access_app.CurrentDb()
            if current_db is None:
                return {"success": False, "message": "No database is currently open in Access."}

            current_path = current_db.Name
            if db_name.lower() not in current_path.lower():
                return {
                    "success": False,
                    "message": f"The open database '{current_path}' does not match '{db_name}'."
                }

            save_attempted = False
            save_error = None
            try:
                access_app.DoCmd.Save()
                save_attempted = True
            except Exception as save_ex:
                save_error = str(save_ex)
                if not force_close:
                    return {
                        "success": False,
                        "message": f"Cannot save database (VBA compilation errors?): {save_error}. Use force_close=True to close without saving.",
                        "vba_error": True
                    }

            close_method = "force_close_no_save" if (force_close or save_error) else "normal_close_with_save"
            _close_owned_access(access_app, save_changes=not (force_close or save_error))
            lock_released = not is_database_locked(current_path)

            return {
                "success": True,
                "message": f"'{current_path}' closed successfully using {close_method}.",
                "lock_file_released": lock_released,
                "save_attempted": save_attempted,
                "save_error": save_error,
                "force_close_used": force_close,
                "warning": "Database closed without saving due to VBA errors" if save_error else None
            }
        except win32com.client.pywintypes.com_error:
            return {"success": True, "message": "MS Access was not running. Nothing to close."}
        except Exception as e:
            logger.error(f"Unexpected error in save_and_close: {e}")
            return {"success": False, "message": f"Unexpected error: {str(e)}"}


@mcp.tool()
def force_close_access(db_name: Optional[str] = None) -> dict:
    """Release the OpenAccess Core database handle and force close MS Access if running."""
    core_closed = core_bridge.close_active_db()
    if win32com is None:
        return {
            "success": True,
            "message": "OpenAccess Core database handle closed cleanly." if core_closed else "No active database handle was open.",
            "core_bridge_closed": core_closed,
        }
    with _com_apartment():
        try:
            access_app = win32com.client.GetActiveObject("Access.Application")
            if db_name:
                current_db = access_app.CurrentDb()
                if current_db and db_name.lower() not in current_db.Name.lower():
                    return {
                        "success": False,
                        "message": f"The open database '{current_db.Name}' does not match '{db_name}'."
                    }
            _close_owned_access(access_app, save_changes=False)
            return {
                "success": True,
                "message": "Access force closed successfully (no save).",
                "warning": "Database was NOT saved before closing"
            }
        except win32com.client.pywintypes.com_error:
            return {"success": True, "message": "MS Access was not running. Nothing to close."}
        except Exception as e:
            logger.error(f"Unexpected error in force_close: {e}")
            return {"success": False, "message": f"Unexpected error: {str(e)}"}


@mcp.tool()
def create_database(db_name: str, overwrite: bool = False) -> str:
    """Create an empty Access .accdb database. Refuses to delete an existing file unless overwrite=True."""
    is_valid, err = _validate_database_name(db_name)
    if not is_valid:
        return f"Error: {err}"

    path = get_db_path(db_name)
    if os.path.exists(path):
        if not overwrite:
            return f"Error: Database already exists at '{path}'. Pass overwrite=True to replace it."
        core_bridge.close_active_db()
        if is_database_locked(path):
            return f"Error: Database '{path}' is currently locked and cannot be overwritten."
        os.remove(path)

    parent_dir = os.path.dirname(path)
    if parent_dir:
        os.makedirs(parent_dir, exist_ok=True)

    # 1. Zero-Office template copy (OPENACCESS_EMPTY_TEMPLATE or empty_template.accdb next to server.py)
    template_candidates = [
        os.environ.get("OPENACCESS_EMPTY_TEMPLATE", "").strip().strip('"'),
        os.path.join(os.path.dirname(os.path.abspath(__file__)), "empty_template.accdb"),
    ]
    for tpl in template_candidates:
        if tpl and os.path.isfile(tpl):
            shutil.copyfile(tpl, path)
            return f"Database created at: {path}"

    # 2. Optional legacy ADOX.Catalog fallback (requires matching-bitness ACE OLEDB)
    if Dispatch is not None:
        try:
            with _com_apartment():
                adox = Dispatch("ADOX.Catalog")
                conn_str = f"Provider=Microsoft.ACE.OLEDB.12.0;Data Source={path};"
                adox.Create(conn_str)
            return f"Database created at: {path}"
        except Exception as e:
            return (
                f"Error: Could not create blank .accdb without an empty template ({e}). "
                f"Place a blank 'empty_template.accdb' next to server.py, set OPENACCESS_EMPTY_TEMPLATE, "
                f"or create the blank database in OpenAccess Studio first."
            )

    return (
        "Error: Creating a brand-new .accdb requires an empty template file ('empty_template.accdb' "
        "next to server.py or OPENACCESS_EMPTY_TEMPLATE), or creating the blank file in OpenAccess Studio first."
    )


@mcp.tool()
def create_table(db_name: str, table_name: str, schema: str) -> str:
    """Create a table in the Access database (automatically registers FOREIGN KEY relations in OpenAccess Core)."""
    db_path = get_db_path(db_name)
    sanitized_schema = sanitize_access_schema(schema)

    if core_bridge.is_available():
        try:
            client = core_bridge.get_client()
            clean_schema, fk_specs = core_bridge.parse_create_table_fks(table_name, sanitized_schema)
            sql = f"CREATE TABLE {_quote_ident(table_name)} ({clean_schema})"
            client.execute_command(db_path, sql)
            fk_created = 0
            fk_warnings: List[str] = []
            for fk in fk_specs:
                try:
                    client.create_relation(
                        db_path,
                        fk["name"],
                        fk["table"],
                        fk["foreignTable"],
                        fk["fields"],
                        fk["attributes"],
                    )
                    fk_created += 1
                except Exception as rel_ex:
                    fk_warnings.append(f"{fk['table']}.{fk['fields'][0]['name']} -> {fk['fields'][0]['foreignName']}: {rel_ex}")
            logger.info(f"Table '{table_name}' created successfully via OpenAccess Core ({fk_created} FK(s))")
            msg = f"Table '{table_name}' created successfully."
            if fk_created:
                msg += f" Registered {fk_created} foreign key relationship(s)."
            if fk_warnings:
                msg += " FK warning(s): " + "; ".join(fk_warnings)
            return msg
        except Exception as e:
            logger.error(f"Error creating table '{table_name}' via OpenAccess Core: {e}")
            return f"Error creating table '{table_name}': {str(e)}"

    sql = f"CREATE TABLE {_quote_ident(table_name)} ({sanitized_schema})"
    try:
        driver = get_driver()
        conn_str = f"DRIVER={{{driver}}};DBQ={db_path};"
        with pyodbc.connect(conn_str) as conn:
            cursor = conn.cursor()
            cursor.execute(sql)
            conn.commit()
            cursor.close()
        logger.info(f"Table '{table_name}' created successfully")
        return f"Table '{table_name}' created successfully."
    except Exception as e:
        logger.error(f"Error creating table '{table_name}': {e}")
        return f"Error creating table '{table_name}': {str(e)}"


@mcp.tool()
def insert_data(db_name: str, table: str, rows: List[dict]) -> str:
    """Insert rows into a table safely using bracketed identifiers. Example: [{'Name': 'Ali'}]"""
    if not rows:
        return "No rows provided to insert."
    path = get_db_path(db_name)
    if core_bridge.is_available():
        try:
            client = core_bridge.get_client()
            for row in rows:
                client.insert_row(path, table, row)
            return f"Inserted {len(rows)} rows into '{table}'"
        except Exception as e:
            return f"Error inserting rows into '{table}': {str(e)}"
    driver = get_driver()
    conn_str = f"DRIVER={{{driver}}};DBQ={path};"
    quoted_table = _quote_ident(table)
    try:
        with pyodbc.connect(conn_str) as conn:
            cursor = conn.cursor()
            for row in rows:
                columns = ', '.join(_quote_ident(c) for c in row.keys())
                placeholders = ', '.join('?' for _ in row)
                values = list(row.values())
                sql = f"INSERT INTO {quoted_table} ({columns}) VALUES ({placeholders})"
                cursor.execute(sql, values)
            conn.commit()
        return f"Inserted {len(rows)} rows into '{table}'"
    except Exception as e:
        return f"Error inserting rows into '{table}': {str(e)}"


@mcp.tool()
def run_query(db_name: str, sql: str, max_rows: int = Config.DEFAULT_MAX_ROWS) -> str:
    """Run a SELECT, PARAMETERS, TRANSFORM, or action query (INSERT, UPDATE, DELETE) with a row limit."""
    return _run_query_internal(db_name, sql, max_rows=max_rows)


@mcp.tool()
def find_database(db_name: str) -> str:
    """Debug tool to locate where a database file (.accdb / .mdb) exists."""
    possible_paths = []
    resolved_path = get_db_path(db_name)
    possible_paths.append(("get_db_path() result", resolved_path, os.path.exists(resolved_path)))

    low = db_name.lower()
    with_ext = db_name if (low.endswith('.accdb') or low.endswith('.mdb')) else db_name + '.accdb'
    current_dir = os.path.join(os.getcwd(), with_ext)
    home_dir = os.path.join(os.path.expanduser("~"), with_ext)
    possible_paths.append(("Current directory", current_dir, os.path.exists(current_dir)))
    possible_paths.append(("Home directory", home_dir, os.path.exists(home_dir)))

    if os.path.isabs(db_name):
        possible_paths.append(("Absolute path (as-is)", db_name, os.path.exists(db_name)))

    lines = [f"Database search results for '{db_name}':", f"Current working directory: {os.getcwd()}\n"]
    found_any = False
    for desc, p, exists in possible_paths:
        lines.append(f"{desc}: {'EXISTS' if exists else 'Not found'}\n  {p}\n")
        if exists:
            found_any = True
    lines.append("Database found in at least one location." if found_any else "Database not found in any checked location.")
    return "\n".join(lines)


@mcp.tool()
def list_tables(db_name: str, include_system: bool = False) -> str:
    """List user tables in the database (hides MSys*, USys*, ~*, and OA_Sys* internal tables by default)."""
    path = get_db_path(db_name)
    if core_bridge.is_available():
        try:
            raw = core_bridge.get_client().list_tables(path, include_system=include_system)
            table_names = [str(t.get("name") or "") for t in raw if t.get("name")]
            if table_names:
                return "Tables:\n" + "\n".join(f"- {name}" for name in sorted(table_names, key=str.lower))
            return "No tables found"
        except Exception as e:
            return f"Error: {str(e)}"
    driver = get_driver()
    conn_str = f"DRIVER={{{driver}}};DBQ={path};"
    try:
        with pyodbc.connect(conn_str) as conn:
            cursor = conn.cursor()
            tables = cursor.tables(tableType='TABLE')
            table_names = []
            for row in tables:
                tname = str(row.table_name or "")
                low = tname.lower()
                if not include_system and (low.startswith("msys") or low.startswith("usys") or low.startswith("~") or low.startswith("oa_sys")):
                    continue
                table_names.append(tname)
            if table_names:
                return "Tables:\n" + "\n".join(f"- {name}" for name in sorted(table_names, key=str.lower))
            return "No tables found"
    except Exception as e:
        return f"Error: {str(e)}"


@mcp.tool()
def list_queries(db_name: str) -> str:
    """List saved queries (QueryDefs) in the database."""
    path = get_db_path(db_name)
    if not os.path.exists(path):
        return f"Error: Database not found at {path}"
    if core_bridge.is_available():
        try:
            names = core_bridge.get_client().list_queries(path)
            if names:
                return "Queries:\n" + "\n".join(f"- {n}" for n in sorted(set(names), key=str.lower))
            return "No saved queries found"
        except Exception as e:
            return f"Error: {str(e)}"
    names: List[str] = []
    # 1. Headless DAO path (returns all Access QueryDefs cleanly)
    try:
        with _com_apartment():
            for progid in ("DAO.DBEngine.120", "DAO.DBEngine.36", "DAO.DBEngine"):
                try:
                    dbe = win32com.client.Dispatch(progid)
                    db = dbe.OpenDatabase(path, False, True)
                    try:
                        for qd in db.QueryDefs:
                            qname = str(qd.Name or "")
                            if qname and not qname.startswith("~"):
                                names.append(qname)
                    finally:
                        db.Close()
                        del db
                        del dbe
                    break
                except Exception:
                    continue
    except Exception:
        pass
    # 2. Fallback via pyodbc VIEW catalog
    if not names:
        try:
            driver = get_driver()
            with pyodbc.connect(f"DRIVER={{{driver}}};DBQ={path};") as conn:
                cursor = conn.cursor()
                for row in cursor.tables(tableType='VIEW'):
                    qname = str(row.table_name or "")
                    if qname and not qname.startswith("~"):
                        names.append(qname)
        except Exception as e:
            return f"Error: {str(e)}"
    if names:
        return "Queries:\n" + "\n".join(f"- {n}" for n in sorted(set(names), key=str.lower))
    return "No saved queries found"


@mcp.tool()
def describe_table(db_name: str, table_name: str) -> dict:
    """Inspect columns, data types, and foreign keys of a table or saved query."""
    path = get_db_path(db_name)
    if not os.path.exists(path):
        return {"success": False, "error": f"Database not found at {path}"}
    cols, fks = _oa_inspect_source_schema(path, table_name)
    return {
        "success": True,
        "source": table_name,
        "columns_count": len(cols),
        "columns": cols,
        "foreign_keys": fks
    }


def fix_access_sql_syntax(sql: str) -> str:
    """Fix common Access SQL syntax issues (double-quoted literals & multi-JOIN parentheses) without corrupting Format()."""
    protected_patterns = []

    format_pattern = r'(Format\s*\([^,]+,\s*)"([^"]+)"'
    def protect_format(match):
        placeholder = f"__PROTECTED_QUOTE_{len(protected_patterns)}__"
        protected_patterns.append(f'"{match.group(2)}"')
        return f'{match.group(1)}{placeholder}'

    sql = re.sub(format_pattern, protect_format, sql, flags=re.IGNORECASE)
    sql = re.sub(r'=\s*"([^"]*)"', r"= '\1'", sql)
    sql = re.sub(r'<>\s*"([^"]*)"', r"<> '\1'", sql)
    sql = re.sub(r'IN\s*\(\s*"([^"]*)"', r"IN ('\1'", sql, flags=re.IGNORECASE)
    sql = re.sub(r'LIKE\s*"([^"]*)"', r"LIKE '\1'", sql, flags=re.IGNORECASE)

    from_pattern = r'FROM\s+([^()]+?)\s+INNER\s+JOIN\s+([^()]+?)\s+ON\s+([^()]+?)\s+INNER\s+JOIN'
    if re.search(from_pattern, sql, re.IGNORECASE):
        sql = re.sub(from_pattern, r'FROM (\1 INNER JOIN \2 ON \3) INNER JOIN', sql, flags=re.IGNORECASE)

    from_pattern_left = r'FROM\s+([^()]+?)\s+LEFT\s+JOIN\s+([^()]+?)\s+ON\s+([^()]+?)\s+(INNER|LEFT)\s+JOIN'
    if re.search(from_pattern_left, sql, re.IGNORECASE):
        sql = re.sub(from_pattern_left, r'FROM (\1 LEFT JOIN \2 ON \3) \4 JOIN', sql, flags=re.IGNORECASE)

    for i, protected in enumerate(protected_patterns):
        sql = sql.replace(f"__PROTECTED_QUOTE_{i}__", protected)
    return sql


@mcp.tool()
def save_query(db_name: str, query_name: str, sql: str) -> str:
    """Save or overwrite a named query (QueryDef) in an Access database.
    Uses headless DAO.DBEngine first (fast, no GUI) with Access.Application fallback.
    Preserves double quotes cleanly without breaking Format() or SQL literals.
    """
    is_valid, error_msg = _validate_database_name(db_name)
    if not is_valid:
        return f"Error: {error_msg}"
    if not query_name or not query_name.strip():
        return "Error: Query name cannot be empty"
    if not sql or not sql.strip():
        return "Error: SQL cannot be empty"

    path = get_db_path(db_name)
    if not os.path.exists(path):
        return f"Error: Database not found at {path}"

    if is_database_locked(path):
        ok, msg = wait_for_lock_release(path)
        if not ok:
            return f"Error: {msg}"

    sql_fixed = fix_access_sql_syntax(sql)

    # 0. Primary: Native OpenAccess Studio --pipe bridge (0% Office/DAO)
    if core_bridge.is_available():
        try:
            core_bridge.get_client().save_query_def(path, query_name, sql_fixed)
            return f"Query '{query_name}' saved successfully"
        except Exception as e:
            logger.error(f"Error saving query '{query_name}' via OpenAccess Core: {e}")
            return f"Error saving query '{query_name}': {str(e)}"

    # 1. Fast headless DAO path (does not corrupt quotes or spawn Access GUI)
    with _com_apartment():
        for progid in ("DAO.DBEngine.120", "DAO.DBEngine.36", "DAO.DBEngine"):
            try:
                dbe = win32com.client.Dispatch(progid)
                db = dbe.OpenDatabase(path)
                try:
                    try:
                        db.QueryDefs.Delete(query_name)
                    except Exception:
                        pass
                    db.CreateQueryDef(query_name, sql_fixed)
                    return f"Query '{query_name}' saved successfully"
                finally:
                    db.Close()
                    del db
                    del dbe
            except Exception as e:
                logger.debug(f"{progid} save_query failed: {e}")

    # 2. Fallback: Access.Application COM
    def operation(access):
        dao = access.CurrentDb()
        try:
            dao.QueryDefs.Delete(query_name)
        except Exception:
            pass
        dao.CreateQueryDef(query_name, sql_fixed)
        return f"Query '{query_name}' saved successfully"

    try:
        return _with_access_database(db_name, operation)
    except Exception as e:
        logger.error(f"Error saving query '{query_name}': {e}")
        return f"Error saving query '{query_name}': {str(e)}"


# --- COM Batch Session Management (for multi-object migration/cloning) ---

@mcp.tool()
def begin_batch_operation(db_name: str) -> str:
    """Start a COM batch operation — keeps database open until commit_batch_operation() or rollback_batch_operation()."""
    global _batch_mode_db, _batch_mode_access
    if _batch_mode_access is not None:
        return f"Error: Batch operation already in progress for '{_batch_mode_db}'"

    try:
        path = get_db_path(db_name)
        if is_database_locked(path):
            ok, msg = wait_for_lock_release(path, timeout=10)
            if not ok:
                return f"Error: {msg}"
        try:
            pythoncom.CoInitialize()
        except Exception:
            pass
        _batch_mode_access = win32com.client.Dispatch("Access.Application")
        _batch_mode_access.Visible = False
        _batch_mode_access.OpenCurrentDatabase(path)
        _batch_mode_db = path
        return f"Batch operation started for '{db_name}'. Database will stay open until commit_batch_operation()."
    except Exception as e:
        _batch_mode_access = None
        _batch_mode_db = None
        return f"Error starting batch operation: {str(e)}"


@mcp.tool()
def commit_batch_operation() -> str:
    """End COM batch operation, save all changes, and close database."""
    global _batch_mode_db, _batch_mode_access
    if _batch_mode_access is None:
        return "Error: No batch operation in progress"

    db_name = _batch_mode_db
    access = _batch_mode_access
    _batch_mode_access = None
    _batch_mode_db = None

    try:
        try:
            access.DoCmd.Save()
        except Exception:
            pass
        _close_owned_access(access, save_changes=True)
        return f"Batch operation committed successfully for '{db_name}'. Database closed and saved."
    except Exception as e:
        _close_owned_access(access, save_changes=False)
        return f"Error committing batch operation: {str(e)}"


@mcp.tool()
def rollback_batch_operation() -> str:
    """Cancel COM batch operation without saving (acQuitSaveNone = 2, never blocks on hidden prompt)."""
    global _batch_mode_db, _batch_mode_access
    if _batch_mode_access is None:
        return "Error: No batch operation in progress"

    db_name = _batch_mode_db
    access = _batch_mode_access
    _batch_mode_access = None
    _batch_mode_db = None

    try:
        _close_owned_access(access, save_changes=False)  # Quit(2) = acQuitSaveNone
        return f"Batch operation rolled back for '{db_name}'. Changes discarded."
    except Exception as e:
        return f"Error rolling back batch operation: {str(e)}"


# --- Graph & Knowledge Tools (Graphify-like Token Reduction & Visualization) ---

_graph_cache: Dict[str, Tuple[float, AccessGraphEngine]] = {}


def _get_or_build_graph(db_name: str, force_refresh: bool = False) -> AccessGraphEngine:
    """Build or retrieve cached AccessGraphEngine for the database (thread-safe COM + per-DB JSON cache)."""
    if db_name.lower().endswith(".json"):
        json_path = os.path.abspath(db_name)
        if os.path.exists(json_path):
            return AccessGraphEngine.from_graphify_json(json_path)

    path = get_db_path(db_name)
    if not os.path.exists(path):
        raise FileNotFoundError(f"Database not found at {path}")

    mtime = os.path.getmtime(path)
    if not force_refresh and path in _graph_cache:
        cached_mtime, engine = _graph_cache[path]
        if cached_mtime == mtime:
            return engine

    # Check per-DB or matching pre-computed graph.json
    if not force_refresh:
        db_base = os.path.basename(path)
        db_stem = os.path.splitext(db_base)[0]
        db_dir = os.path.dirname(path)
        for cand in (
            os.path.join(db_dir, "graphify-out", f"{db_stem}.graph.json"),
            os.path.join(db_dir, "graphify-out", "graph.json"),
        ):
            if os.path.exists(cand) and os.path.getmtime(cand) >= mtime:
                try:
                    with open(cand, "r", encoding="utf-8") as f:
                        meta_head = json.load(f)
                    if str(meta_head.get("database", "")).lower() == db_base.lower():
                        engine = AccessGraphEngine.from_graphify_json(cand)
                        _graph_cache[path] = (mtime, engine)
                        return engine
                except Exception as e:
                    logger.debug(f"Could not reuse cached graph {cand}: {e}")

    engine = AccessGraphEngine(path)
    extracted = False

    # 0. Primary: Native OpenAccess Studio --pipe bridge (0% Office/ODBC)
    if core_bridge.is_available():
        try:
            engine.extract_from_core(core_bridge.get_client(), path)
            extracted = True
            logger.info(f"Graph extracted via OpenAccess Core bridge for {db_name}")
        except Exception as e:
            logger.warning(f"OpenAccess Core graph extraction failed: {e}")

    # 1. Legacy fallback: Headless DAO.DBEngine inside safe COM apartment
    if not extracted and win32com is not None:
      with _com_apartment():
        for engine_progid in ("DAO.DBEngine.120", "DAO.DBEngine.36", "DAO.DBEngine"):
            try:
                dbe = win32com.client.Dispatch(engine_progid)
                db = dbe.OpenDatabase(path)
                try:
                    engine.extract_from_dao(db)
                    extracted = True
                    logger.info(f"Graph extracted via {engine_progid} for {db_name}")
                    break
                finally:
                    db.Close()
                    del db
                    del dbe
            except Exception as e:
                logger.debug(f"{engine_progid} extraction failed: {e}")

    # 2. Secondary: pyodbc (headless, also extracts USysOA_AppStore)
    if not extracted:
        try:
            driver = get_driver()
            conn_str = f"DRIVER={{{driver}}};DBQ={path};"
            with pyodbc.connect(conn_str) as conn:
                engine.extract_from_pyodbc(conn)
            extracted = True
            logger.info(f"Graph extracted via pyodbc for {db_name}")
        except Exception as e:
            logger.warning(f"pyodbc extraction failed: {e}")

    # 3. Tertiary: Access.Application COM fallback
    if not extracted:
        def op(access):
            engine.extract_from_dao(access)
            return True
        _with_access_database(db_name, op)

    engine.compute_metrics_and_communities()
    _graph_cache[path] = (mtime, engine)
    return engine


@mcp.tool()
def export_graphify_graph(db_name: str, output_path: str = "") -> dict:
    """Export an MS Access + OpenAccess Studio dependency graph in Graphify JSON format + interactive HTML."""
    try:
        engine = _get_or_build_graph(db_name, force_refresh=True)
        graph_data = engine.to_graphify_json()
        metrics = engine.compute_metrics_and_communities()

        db_dir = os.path.dirname(engine.db_path)
        db_stem = os.path.splitext(os.path.basename(engine.db_path))[0]
        if not output_path:
            output_path = os.path.join(db_dir, "graphify-out", f"{db_stem}.graph.json")
        elif not os.path.isabs(output_path):
            output_path = os.path.join(db_dir, output_path)
        output_path = os.path.normpath(output_path)

        out_dir = os.path.dirname(output_path) or "."
        os.makedirs(out_dir, exist_ok=True)

        tmp_json = output_path + ".tmp"
        with open(tmp_json, "w", encoding="utf-8") as f:
            json.dump(graph_data, f, indent=2, ensure_ascii=False)
        os.replace(tmp_json, output_path)

        html_path = os.path.join(out_dir, f"{db_stem}.index.html")
        engine.generate_interactive_html(html_path)

        return {
            "success": True,
            "database": os.path.basename(engine.db_path),
            "graph_json_path": os.path.abspath(output_path),
            "interactive_html_path": os.path.abspath(html_path),
            "total_nodes": metrics["total_nodes"],
            "total_edges": metrics["total_edges"],
            "tables": graph_data["metadata"]["total_tables"],
            "relationships": graph_data["metadata"]["total_relationships"],
            "queries": graph_data["metadata"]["total_queries"],
            "forms": graph_data["metadata"]["total_forms"],
            "reports": graph_data["metadata"]["total_reports"],
            "god_nodes": metrics["god_nodes"],
            "communities_count": metrics["communities_count"],
            "message": f"Exported knowledge graph and viewer to {output_path} and {html_path}"
        }
    except Exception as e:
        logger.error(f"Error exporting graph for {db_name}: {e}")
        return {"success": False, "error": str(e)}


@mcp.tool()
def query_database_context(
    db_name: str,
    task_description: str,
    relevant_tables: str = "",
    depth: int = 1,
    token_budget: int = 1500
) -> str:
    """Return a compact, targeted subgraph schema cheat sheet (English & Arabic aware) to minimize LLM token usage."""
    try:
        engine = _get_or_build_graph(db_name)
        return engine.get_subgraph_context(
            task_description=task_description,
            relevant_tables=relevant_tables,
            depth=depth,
            token_budget=token_budget
        )
    except Exception as e:
        return f"Error querying database context: {str(e)}"


@mcp.tool()
def get_table_neighborhood(db_name: str, table_name: str, depth: int = 1) -> str:
    """Inspect a table's columns, PK/FK links, queries, and connected OpenAccess Forms/Reports."""
    try:
        engine = _get_or_build_graph(db_name)
        return engine.get_subgraph_context(
            task_description=f"Inspect table {table_name}",
            relevant_tables=table_name,
            depth=depth,
            token_budget=2000
        )
    except Exception as e:
        return f"Error getting table neighborhood for '{table_name}': {str(e)}"


@mcp.tool()
def find_relationship_path(db_name: str, source_table: str, target_table: str) -> dict:
    """Find the shortest FK relationship path between two tables and generate parenthesized Access INNER JOIN SQL."""
    try:
        engine = _get_or_build_graph(db_name)
        return engine.find_path(source_table, target_table)
    except Exception as e:
        return {"success": False, "error": str(e)}


@mcp.tool()
def generate_interactive_graph_html(db_name: str, output_file: str = "database_graph.html") -> str:
    """Generate a standalone, XSS-safe interactive HTML knowledge graph visualization."""
    try:
        engine = _get_or_build_graph(db_name, force_refresh=True)
        if not os.path.isabs(output_file):
            output_file = os.path.join(os.path.dirname(engine.db_path), output_file)
        abs_path = engine.generate_interactive_html(os.path.normpath(output_file))
        return f"Interactive database graph generated successfully at: {abs_path}"
    except Exception as e:
        return f"Error generating interactive HTML graph: {str(e)}"


# --- OpenAccess Studio Native Object Management (Single-File USysOA_AppStore — slice-9.0) ---

def _oa_inspect_source_schema(db_path: str, source_name: str) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
    """Read columns and enriched foreign keys (including smart display_column from parent table)."""
    cols: List[Dict[str, Any]] = []
    fks: List[Dict[str, Any]] = []
    if not source_name or not os.path.exists(db_path):
        return cols, fks

    if core_bridge.is_available():
        client = core_bridge.get_client()
        try:
            tinfo = client.get_table(db_path, source_name)
            for c in (tinfo.get("columns") or []):
                ctype = str(c.get("dataType") or "TEXT")
                cols.append({
                    "name": str(c.get("name") or ""),
                    "type": ctype,
                    "is_autonumber": bool(c.get("autoNumber")) or ("counter" in ctype.lower()),
                })
        except Exception:
            pass
        if not cols:
            try:
                qp = client.query_page(db_path, source_name, offset=0, limit=1, include_total=False)
                for c in (qp.get("columns") or []):
                    cols.append({
                        "name": str(c.get("name") or ""),
                        "type": str(c.get("dataType") or "TEXT"),
                        "is_autonumber": False,
                    })
            except Exception:
                pass
        try:
            parent_cols_cache: Dict[str, List[Dict[str, Any]]] = {}
            for rel in client.list_relations(db_path):
                ftbl = str(rel.get("foreignTable") or "")
                if ftbl.lower() != source_name.lower():
                    continue
                ptbl = str(rel.get("table") or "")
                if ptbl not in parent_cols_cache:
                    try:
                        pinfo = client.get_table(db_path, ptbl)
                        parent_cols_cache[ptbl] = [
                            {"name": str(pc.get("name") or ""), "type": str(pc.get("dataType") or "TEXT")}
                            for pc in (pinfo.get("columns") or [])
                        ]
                    except Exception:
                        parent_cols_cache[ptbl] = []
                for fld in (rel.get("fields") or []):
                    pcol = str(fld.get("name") or "")
                    fcol = str(fld.get("foreignName") or "")
                    if pcol and fcol:
                        disp_col = oa_tools.pick_smart_display_column(parent_cols_cache[ptbl], pcol)
                        fks.append({
                            "primary_table": ptbl,
                            "primary_column": pcol,
                            "foreign_column": fcol,
                            "display_column": disp_col,
                        })
        except Exception:
            pass
        return cols, fks

    driver = get_driver()
    conn_str = f"DRIVER={{{driver}}};DBQ={db_path};"
    with pyodbc.connect(conn_str) as conn:
        cursor = conn.cursor()
        try:
            for c in cursor.columns(table=source_name):
                cols.append({
                    "name": c.column_name,
                    "type": c.type_name,
                    "is_autonumber": "counter" in str(c.type_name).lower() or "auto" in str(c.type_name).lower()
                })
        except Exception:
            pass
        if not cols:
            try:
                cursor.execute(f"SELECT TOP 1 * FROM {_quote_ident(source_name)}")
                if cursor.description:
                    for desc in cursor.description:
                        tname = getattr(desc[1], "__name__", str(desc[1]))
                        cols.append({"name": desc[0], "type": tname, "is_autonumber": False})
            except Exception:
                pass
        try:
            raw_fks = list(cursor.foreignKeys(foreignTable=source_name))
            parent_cols_cache: Dict[str, List[Dict[str, Any]]] = {}
            for fk in raw_fks:
                ptbl = fk.pktable_name
                pcol = fk.pkcolumn_name
                fcol = fk.fkcolumn_name
                if ptbl not in parent_cols_cache:
                    try:
                        parent_cols_cache[ptbl] = [
                            {"name": pc.column_name, "type": pc.type_name}
                            for pc in cursor.columns(table=ptbl)
                        ]
                    except Exception:
                        parent_cols_cache[ptbl] = []
                disp_col = oa_tools.pick_smart_display_column(parent_cols_cache[ptbl], pcol)
                fks.append({
                    "primary_table": ptbl,
                    "primary_column": pcol,
                    "foreign_column": fcol,
                    "display_column": disp_col
                })
        except Exception:
            pass
    if not cols:
        # Headless DAO fallback for Saved Queries / Views that pyodbc cannot introspect
        _dao_type_names = {
            1: "YESNO", 2: "BYTE", 3: "INTEGER", 4: "LONG", 5: "CURRENCY",
            6: "SINGLE", 7: "DOUBLE", 8: "DATETIME", 9: "BINARY", 10: "TEXT",
            11: "LONGBINARY", 12: "MEMO", 16: "BIGINT", 20: "DECIMAL",
        }
        try:
            with _com_apartment():
                for progid in ("DAO.DBEngine.120", "DAO.DBEngine.36", "DAO.DBEngine"):
                    try:
                        dbe = win32com.client.Dispatch(progid)
                        db = dbe.OpenDatabase(db_path, False, True)
                        try:
                            target_def = None
                            for qd in db.QueryDefs:
                                if str(qd.Name).lower() == source_name.lower():
                                    target_def = qd
                                    break
                            if target_def is None:
                                for td in db.TableDefs:
                                    if str(td.Name).lower() == source_name.lower():
                                        target_def = td
                                        break
                            if target_def is not None:
                                for fld in target_def.Fields:
                                    ft = int(getattr(fld, "Type", 10))
                                    attrs = int(getattr(fld, "Attributes", 0))
                                    cols.append({
                                        "name": str(fld.Name),
                                        "type": _dao_type_names.get(ft, "TEXT"),
                                        "is_autonumber": bool(attrs & 16),
                                    })
                        finally:
                            db.Close()
                            del db
                            del dbe
                        if cols:
                            break
                    except Exception:
                        continue
        except Exception:
            pass
    return cols, fks


@mcp.tool()
def oa_list_objects(db_name: str, object_type: str = "all") -> dict:
    """List all OpenAccess Studio forms, reports, and modules stored in USysOA_AppStore inside the .accdb."""
    return oa_tools.list_oa_objects(get_db_path(db_name), object_type)


@mcp.tool()
def oa_get_form(db_name: str, form_name: str) -> dict:
    """Read an OpenAccess form definition (JSON schema v3) from USysOA_AppStore."""
    return oa_tools.get_oa_form(get_db_path(db_name), form_name)


@mcp.tool()
def oa_save_form(db_name: str, form_name: str, definition: Any) -> dict:
    """Save an OpenAccess form definition (JSON schema v3) directly into USysOA_AppStore (with auto-snapshot).
    IMPORTANT: All dimensions (width, section height, control left/top/width/height) MUST be in CSS Pixels (NOT MS Access Twips; 1 px = 15 twips). Typical form width is 756-1100 px and control height is 24-36 px."""
    return oa_tools.save_oa_form(get_db_path(db_name), form_name, definition)


@mcp.tool()
def oa_get_report(db_name: str, report_name: str) -> dict:
    """Read an OpenAccess report definition (JSON schema v2 + treeMode) from USysOA_AppStore."""
    return oa_tools.get_oa_report(get_db_path(db_name), report_name)


@mcp.tool()
def oa_save_report(db_name: str, report_name: str, definition: Any) -> dict:
    """Save an OpenAccess report definition (JSON schema v2 + treeMode) directly into USysOA_AppStore (with auto-snapshot)."""
    return oa_tools.save_oa_report(get_db_path(db_name), report_name, definition)


@mcp.tool()
def oa_get_module(db_name: str, module_name: str) -> dict:
    """Read an OpenAccess VBA module from USysOA_AppStore."""
    return oa_tools.get_oa_module(get_db_path(db_name), module_name)


@mcp.tool()
def oa_save_module(db_name: str, module_name: str, code: str) -> dict:
    """Save an OpenAccess VBA module directly into USysOA_AppStore (with auto-snapshot)."""
    return oa_tools.save_oa_module(get_db_path(db_name), module_name, code)


@mcp.tool()
def oa_delete_object(db_name: str, object_name: str, object_type: str) -> dict:
    """Delete an OpenAccess Form, Report, or Module from USysOA_AppStore (records pre_delete snapshot first)."""
    return oa_tools.delete_oa_object(get_db_path(db_name), object_name, object_type)


@mcp.tool()
def oa_get_config(db_name: str) -> dict:
    """Read OpenAccess Studio app_config (startupForm, appTitle, runtimeMode, theme, tableLookups) from USysOA_AppStore."""
    return oa_tools.get_oa_config(get_db_path(db_name))


@mcp.tool()
def oa_save_config(db_name: str, config: Any, merge: bool = True) -> dict:
    """Save or merge OpenAccess Studio app_config (startupForm, appTitle, runtimeMode, theme, tableLookups) into USysOA_AppStore."""
    return oa_tools.save_oa_config(get_db_path(db_name), config, merge=merge)


@mcp.tool()
def oa_list_snapshots(db_name: str, object_name: str = "", object_type: str = "") -> dict:
    """List version snapshots stored inside USysOA_Snapshots for Forms, Reports, and Modules."""
    return oa_tools.list_oa_snapshots(get_db_path(db_name), object_name=object_name, object_type=object_type)


@mcp.tool()
def oa_restore_snapshot(db_name: str, snap_id: Any, object_name: str = "", object_type: str = "") -> dict:
    """Restore a Form, Report, or Module version from USysOA_Snapshots back into USysOA_AppStore."""
    return oa_tools.restore_oa_snapshot(get_db_path(db_name), snap_id=snap_id, object_name=object_name, object_type=object_type)


@mcp.tool()
def oa_migrate_sidecar_to_db(db_name: str) -> dict:
    """Import legacy <db>.oa_app/ forms, reports, modules, and app_config into the embedded USysOA_AppStore table."""
    return oa_tools.migrate_sidecar_to_db(get_db_path(db_name))


@mcp.tool()
def oa_generate_form(
    db_name: str,
    form_name: str,
    record_source: str,
    form_type: str = "single",
    include_treeview: bool = False,
    treeview_config: Optional[dict] = None,
    include_search: bool = False,
    include_crud_buttons: bool = True,
    bg_effect: str = "None",
    include_map_field: str = "",
    border_radius: int = 6,
    custom_instructions: str = ""
) -> dict:
    """Generate and save a complete OpenAccess Form (schema v3) directly in USysOA_AppStore.
    Auto-configures smart FK ComboBoxes (displaying name columns with 0";2" widths), Modern DatePickers for DATETIME columns,
    Rounded Corners (borderRadius), optional bound Google Map control (include_map_field), optional TreeView with
    built-in Print Tree bar, optional animated background (Rain/SunClouds/Aurora/NightStars/Particles), and CRUD buttons.
    """
    path = get_db_path(db_name)
    cols, fks = _oa_inspect_source_schema(path, record_source)

    form_def = oa_tools.generate_oa_form(
        db_path=path, form_name=form_name, record_source=record_source,
        columns_info=cols, foreign_keys=fks, form_type=form_type,
        include_treeview=include_treeview, treeview_config=treeview_config,
        include_search=include_search, include_crud_buttons=include_crud_buttons,
        bg_effect=bg_effect, include_map_field=include_map_field, border_radius=border_radius
    )
    if "qrcode" in (custom_instructions or "").lower() or "qr" in (custom_instructions or "").lower():
        ctrls = form_def.get("controls", [])
        max_y = max([c.get("top", 0) + c.get("height", 24) for c in ctrls if c.get("section") == "detail"] + [12])
        ctrls.append(oa_tools.make_form_control(
            ctrl_type="qrcode", ctrl_id=f"c_{len(ctrls) + 1}", name="qrCodePreview",
            section="detail", left=12, top=max_y + 12, width=144, height=144,
            extra={"sourceControl": cols[0]["name"] if cols else "", "ecLevel": "L"}
        ))
        form_def["sections"]["detail"]["height"] = max(form_def["sections"]["detail"].get("height", 360), max_y + 172)

    save_res = oa_tools.save_oa_form(path, form_name, form_def)
    if not save_res.get("success"):
        return save_res
    return {
        "success": True,
        "form_name": form_name,
        "record_source": record_source,
        "controls_count": len(form_def.get("controls", [])),
        "storage": save_res.get("storage"),
        "definition": form_def,
        "message": f"Form '{form_name}' generated and saved in USysOA_AppStore."
    }


@mcp.tool()
def oa_generate_report(
    db_name: str,
    report_name: str,
    record_source: str,
    report_type: str = "tabular",
    group_field: Optional[str] = None,
    aggregates: Optional[list] = None,
    page_size: str = "A4",
    orientation: str = "portrait",
    right_to_left: bool = False,
    tree_mode: Optional[dict] = None
) -> dict:
    """Generate and save a 7-band OpenAccess Report (schema v2) in USysOA_AppStore.
    Pass tree_mode={'enabled': True, 'keyField': 'Ref_ID', 'parentField': 'AccParent', 'displayField': 'AccName', 'maxLevel': 2}
    to generate an in-memory Hierarchical Tree Report (zero temp tables).
    """
    path = get_db_path(db_name)
    cols, _ = _oa_inspect_source_schema(path, record_source)

    report_def = oa_tools.generate_oa_report(
        db_path=path, report_name=report_name, record_source=record_source,
        columns_info=cols, report_type=report_type, group_field=group_field,
        aggregates=aggregates, page_size=page_size, orientation=orientation,
        right_to_left=right_to_left, tree_mode=tree_mode
    )
    save_res = oa_tools.save_oa_report(path, report_name, report_def)
    if not save_res.get("success"):
        return save_res
    return {
        "success": True,
        "report_name": report_name,
        "record_source": record_source,
        "tree_mode_enabled": bool(report_def.get("treeMode", {}).get("enabled")),
        "controls_count": len(report_def.get("controls", [])),
        "storage": save_res.get("storage"),
        "definition": report_def,
        "message": f"Report '{report_name}' generated and saved in USysOA_AppStore."
    }


@mcp.tool()
def oa_clone_access_form(
    db_name: str,
    access_form_name: str,
    oa_form_name: Optional[str] = None,
    target_db: Optional[str] = None
) -> dict:
    """Clone an existing MS Access form into OpenAccess Studio's USysOA_AppStore."""
    path = get_db_path(db_name)
    save_path = get_db_path(target_db) if target_db else path
    target_name = oa_tools.sanitize_oa_name(oa_form_name or access_form_name)

    def op(access):
        with tempfile.NamedTemporaryFile(mode='w+', delete=False, suffix=".txt") as tf:
            tmp_txt = tf.name
        try:
            access.SaveAsText(2, access_form_name, tmp_txt)
            with open(tmp_txt, "rb") as f:
                raw_bytes = f.read()
            return oa_tools.decode_access_text(raw_bytes)
        finally:
            if os.path.exists(tmp_txt):
                os.remove(tmp_txt)

    form_raw = _with_access_database(db_name, op)
    rec_match = re.search(r'^\s*RecordSource\s*=\s*"([^"]+)"', form_raw, re.MULTILINE)
    src_cols: List[str] = []
    if rec_match:
        c_list, _ = _oa_inspect_source_schema(path, rec_match.group(1))
        src_cols = [c["name"] for c in c_list]

    parsed = oa_tools.parse_msaccess_form_text_v2(form_raw, source_columns=src_cols)
    form_def = oa_tools.create_blank_form_def(target_name, parsed["recordSource"])
    if parsed["caption"]:
        form_def["caption"] = parsed["caption"]
    form_def["controls"] = parsed["controls"]

    if parsed["vba_code"] and parsed["vba_code"].strip():
        mod_name = f"Form_{target_name}"
        mres = oa_tools.save_oa_module(save_path, mod_name, parsed["vba_code"])
        if mres.get("success"):
            form_def["hasModule"] = True
            form_def["moduleName"] = mod_name

    save_res = oa_tools.save_oa_form(save_path, target_name, form_def)
    if not save_res.get("success"):
        return save_res
    return {
        "success": True,
        "cloned_from": access_form_name,
        "oa_form_name": target_name,
        "controls_count": len(form_def["controls"]),
        "has_module": form_def["hasModule"],
        "native_tree_used": parsed.get("has_tree", False),
        "kept_procedures": parsed.get("kept_procedures", []),
        "removed_tree_procedures": parsed.get("removed_tree_procedures", []),
        "storage": save_res.get("storage"),
        "message": f"Cloned Access form '{access_form_name}' to OpenAccess form '{target_name}' in USysOA_AppStore."
    }


@mcp.tool()
def oa_clone_access_report(
    db_name: str,
    access_report_name: str,
    oa_report_name: Optional[str] = None,
    target_db: Optional[str] = None
) -> dict:
    """Clone an existing MS Access report (including GroupLevels and CodeBehindReport VBA) into USysOA_AppStore."""
    path = get_db_path(db_name)
    save_path = get_db_path(target_db) if target_db else path
    target_name = oa_tools.sanitize_oa_name(oa_report_name or access_report_name)

    def op(access):
        with tempfile.NamedTemporaryFile(mode='w+', delete=False, suffix=".txt") as tf:
            tmp_txt = tf.name
        try:
            access.SaveAsText(3, access_report_name, tmp_txt)
            with open(tmp_txt, "rb") as f:
                raw_bytes = f.read()
            return oa_tools.decode_access_text(raw_bytes)
        finally:
            if os.path.exists(tmp_txt):
                os.remove(tmp_txt)

    report_raw = _with_access_database(db_name, op)
    parsed = oa_tools.parse_msaccess_report_text(report_raw)

    report_def = oa_tools.create_blank_report_def(target_name, parsed["recordSource"])
    if parsed.get("caption"):
        report_def["caption"] = parsed["caption"]
    report_def["controls"] = parsed["controls"]
    if parsed.get("groups"):
        report_def["groups"] = parsed["groups"]
        if any(g.get("kind") == "group" for g in parsed["groups"]):
            report_def["sections"]["groupHeader"]["visible"] = True
            report_def["sections"]["groupFooter"]["visible"] = True

    if parsed.get("vba_code") and parsed["vba_code"].strip():
        mod_name = f"Report_{target_name}"
        mres = oa_tools.save_oa_module(save_path, mod_name, parsed["vba_code"])
        if mres.get("success"):
            report_def["hasModule"] = True
            report_def["moduleName"] = mod_name

    save_res = oa_tools.save_oa_report(save_path, target_name, report_def)
    if not save_res.get("success"):
        return save_res
    return {
        "success": True,
        "cloned_from": access_report_name,
        "oa_report_name": target_name,
        "controls_count": len(report_def["controls"]),
        "groups_count": len(report_def.get("groups", [])),
        "has_module": report_def.get("hasModule", False),
        "storage": save_res.get("storage"),
        "message": f"Cloned Access report '{access_report_name}' to OpenAccess report '{target_name}' in USysOA_AppStore."
    }


@mcp.tool()
def oa_create_form_from_spec(db_name: str, form_name: str, spec: Any) -> dict:
    """Create a complete OpenAccess Form (schema v3) directly in USysOA_AppStore.
    Supports bgEffect, TreeView Print, Rounded Corners (borderRadius: 0-64), Modern DatePicker (type: 'datepicker',
    showDatePicker: 'For Dates'|'Always'|'Never'), and native Google Map (type: 'googlemap', controlSource, sourceControl,
    mapZoom, mapType: 'Roadmap'|'Satellite'|'Hybrid'|'Terrain', mapShowToolbar, mapDefaultLocation).
    IMPORTANT:
    1) All dimensions (width, sections.*.height, controls[*].left/top/width/height) MUST be in CSS Pixels (NOT Twips). Typical form width is 860-1100 px and control height is 28-36 px.
    2) Pass controls in top-level spec['controls'] as a list of dicts, e.g.:
       {"caption": "Main Menu", "width": 960, "bgEffect": "Aurora", "bgOpacity": 85,
        "sections": {"header": {"height": 56, "visible": True}, "detail": {"height": 540, "visible": True}},
        "controls": [
          {"type": "label", "name": "lblTitle", "section": "header", "caption": "ERP Main Menu", "left": 24, "top": 12, "width": 400, "height": 32, "fontSize": 18, "fontWeight": "bold"},
          {"type": "textbox", "name": "txtKpi", "section": "detail", "controlSource": "=DCount('*','Customers')", "left": 24, "top": 24, "width": 180, "height": 32, "borderRadius": 10},
          {"type": "datepicker", "name": "dtpOrderDate", "section": "detail", "controlSource": "OrderDate", "left": 24, "top": 68, "width": 180, "height": 28, "showDatePicker": "For Dates", "borderRadius": 6},
          {"type": "googlemap", "name": "mapCustomer", "section": "detail", "controlSource": "MapLocation", "left": 240, "top": 24, "width": 360, "height": 240, "mapZoom": 15, "mapType": "Roadmap", "mapShowToolbar": True, "borderRadius": 10},
          {"type": "button", "name": "btnCustomers", "section": "detail", "caption": "Customers", "left": 24, "top": 112, "width": 180, "height": 36, "borderRadius": 8}
        ]}"""
    path = get_db_path(db_name)
    if isinstance(spec, str):
        spec = json.loads(spec)
    rec_src = str(spec.get("recordSource", "") or "")
    cols, fks = _oa_inspect_source_schema(path, rec_src) if (spec.get("auto_fields") and rec_src) else ([], [])
    return oa_tools.create_form_from_spec(path, form_name, spec, columns_info=cols, foreign_keys=fks)


@mcp.tool()
def oa_create_master_detail_form(
    db_name: str,
    form_name: str,
    master_source: str,
    detail_source: str,
    link_master_field: str = "",
    link_child_field: str = "",
    include_qrcode_field: str = "",
    include_crud_buttons: bool = True,
    include_map_field: str = "",
    border_radius: int = 6
) -> dict:
    """Create a Master-Detail OpenAccess Form with embedded linked Subform, Modern DatePickers, Rounded Corners, and optional QR/Google Map in USysOA_AppStore (zero COM)."""
    path = get_db_path(db_name)
    m_cols, m_fks = _oa_inspect_source_schema(path, master_source)
    d_cols, _ = _oa_inspect_source_schema(path, detail_source)
    return oa_tools.create_master_detail_form(
        db_path=path, form_name=form_name, master_source=master_source, detail_source=detail_source,
        master_cols=m_cols, detail_cols=d_cols, master_fks=m_fks,
        link_master_field=link_master_field, link_child_field=link_child_field,
        include_qrcode_field=include_qrcode_field, include_crud_buttons=include_crud_buttons,
        include_map_field=include_map_field, border_radius=border_radius
    )


@mcp.tool()
def oa_create_tree_crud_form(
    db_name: str,
    form_name: str,
    table_name: str,
    key_field: str = "",
    parent_field: str = "",
    display_field: str = "",
    code_field: str = "",
    root_parent_value: str = "0",
    include_search: bool = True,
    include_crud_buttons: bool = True
) -> dict:
    """Create a native OpenAccess TreeView CRUD Form (with built-in Print Tree bar, zero TempTreeDisplay) in USysOA_AppStore."""
    path = get_db_path(db_name)
    cols, fks = _oa_inspect_source_schema(path, table_name)
    return oa_tools.create_tree_crud_form(
        db_path=path, form_name=form_name, table_name=table_name,
        columns_info=cols, foreign_keys=fks, key_field=key_field,
        parent_field=parent_field, display_field=display_field, code_field=code_field,
        root_parent_value=root_parent_value, include_search=include_search,
        include_crud_buttons=include_crud_buttons
    )


@mcp.tool()
def oa_patch_form_control(
    db_name: str,
    form_name: str,
    action: str,
    control_name: str = "",
    properties: Any = None
) -> dict:
    """Surgically add, update, or delete a control inside an OpenAccess Form in USysOA_AppStore, or update form properties."""
    return oa_tools.patch_form_control(get_db_path(db_name), form_name, action, control_name, properties)


@mcp.tool()
def oa_attach_event_vba(
    db_name: str,
    object_name: str,
    object_type: str,
    control_name: str,
    event_name: str,
    vba_body: str,
    replace_existing: bool = True
) -> dict:
    """Bind an event to '[Event Procedure]' and inject/update the VBA procedure inside USysOA_AppStore."""
    return oa_tools.attach_event_vba(
        get_db_path(db_name), object_name, object_type, control_name, event_name, vba_body, replace_existing
    )


@mcp.tool()
def oa_create_report_from_spec(db_name: str, report_name: str, spec: Any) -> dict:
    """Create a 7-band OpenAccess Report (schema v2 + optional treeMode) directly in USysOA_AppStore.
    Supports native Google Map QR cards (type: 'googlemap' with controlSource, mapLinkMode: 'directions'|'search',
    mapShowCaption: True, mapDefaultLocation, ecLevel: 'M'; or shortcut spec['include_map_field']),
    Rounded Corners (borderRadius), and pagination modes (detailForceNewPage, groupForceNewPage, reportHeaderMode,
    pageHeaderMode, pageFooterMode)."""
    path = get_db_path(db_name)
    if isinstance(spec, str):
        spec = json.loads(spec)
    rec_src = str(spec.get("recordSource", "") or "")
    tree_cfg = spec.get("treeMode") or spec.get("tree_mode")
    need_cols = bool(rec_src and (spec.get("auto_fields") or (isinstance(tree_cfg, dict) and tree_cfg.get("enabled"))))
    cols, _ = _oa_inspect_source_schema(path, rec_src) if need_cols else ([], [])
    return oa_tools.create_report_from_spec(path, report_name, spec, columns_info=cols)


@mcp.tool()
def oa_patch_report_control(
    db_name: str,
    report_name: str,
    action: str,
    control_name: str = "",
    properties: Any = None
) -> dict:
    """Surgically add, update, or delete a control inside an OpenAccess Report in USysOA_AppStore, or update report/treeMode properties."""
    return oa_tools.patch_report_control(get_db_path(db_name), report_name, action, control_name, properties)


@mcp.tool()
def oa_inspect_object(db_name: str, object_name: str, object_type: str = "Form") -> dict:
    """Return a compact, token-efficient summary of an OpenAccess Form or Report from USysOA_AppStore."""
    return oa_tools.inspect_oa_object(get_db_path(db_name), object_name, object_type)


@mcp.tool()
def oa_validate_app_object(db_name: str, object_name: str, object_type: str = "Form") -> dict:
    """Validate an OpenAccess Form or Report in USysOA_AppStore against live DB tables/queries and attached VBA modules."""
    path = get_db_path(db_name)
    available_sources: Dict[str, List[str]] = {}
    if os.path.exists(path) and core_bridge.is_available():
        try:
            client = core_bridge.get_client()
            for t in client.list_tables(path, include_system=False):
                tname = str(t.get("name") or "")
                if not tname:
                    continue
                try:
                    tinfo = client.get_table(path, tname)
                    available_sources[tname] = [str(c.get("name") or "") for c in (tinfo.get("columns") or []) if c.get("name")]
                except Exception:
                    available_sources[tname] = []
            for qname in client.list_queries(path):
                if not available_sources.get(qname):
                    try:
                        qp = client.query_page(path, qname, offset=0, limit=1, include_total=False)
                        available_sources[qname] = [str(c.get("name") or "") for c in (qp.get("columns") or []) if c.get("name")]
                    except Exception:
                        available_sources[qname] = []
        except Exception as e:
            logger.warning(f"Core schema scan warning during validation: {e}")
    elif os.path.exists(path):
        try:
            driver = get_driver()
            conn_str = f"DRIVER={{{driver}}};DBQ={path};"
            with pyodbc.connect(conn_str) as conn:
                cursor = conn.cursor()
                tbls = [
                    r.table_name for r in cursor.tables()
                    if not str(r.table_name or "").lower().startswith(("msys", "usys", "~", "oa_sys"))
                ]
                for t in tbls:
                    t_cols = [c.column_name for c in cursor.columns(table=t)]
                    if not t_cols:
                        try:
                            cursor.execute(f"SELECT TOP 1 * FROM {_quote_ident(t)}")
                            if cursor.description:
                                t_cols = [d[0] for d in cursor.description]
                        except Exception:
                            pass
                    available_sources[t] = t_cols
            # DAO fallback for saved queries whose columns pyodbc missed or returned empty
            try:
                with _com_apartment():
                    for progid in ("DAO.DBEngine.120", "DAO.DBEngine.36", "DAO.DBEngine"):
                        try:
                            dbe = win32com.client.Dispatch(progid)
                            db = dbe.OpenDatabase(path, False, True)
                            try:
                                for qd in db.QueryDefs:
                                    qname = str(qd.Name)
                                    if qname.startswith("~"):
                                        continue
                                    if not available_sources.get(qname):
                                        available_sources[qname] = [str(f.Name) for f in qd.Fields]
                            finally:
                                db.Close()
                                del db
                                del dbe
                            break
                        except Exception:
                            continue
            except Exception:
                pass
        except Exception as e:
            logger.warning(f"Schema scan warning during validation: {e}")
    return oa_tools.validate_oa_object(path, object_name, object_type, available_sources)


if __name__ == "__main__":
    mcp.run()

