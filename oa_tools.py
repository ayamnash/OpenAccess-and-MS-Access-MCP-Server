"""
OpenAccess Studio Object Engine & Migration Tools (Single-File OA_SysAppStore Edition — slice-9.0).
Provides native management of OpenAccess Forms (JSON schema v3), Reports (JSON schema v2 + Tree Mode),
VBA Modules, App Config (app_config), and Version Snapshots (OA_SysSnapshots) stored directly inside
the database's embedded OA_SysAppStore table, with seamless fallback read & migration from legacy
~OAApplicationStore tables and <database>.oa_app/ sidecar folders.
Strictly English code, comments, and identifiers.
"""

import os
import re
import json
import uuid
import time
import logging
from datetime import datetime, timezone
from typing import Dict, List, Any, Optional, Tuple

try:
    import pyodbc
except ImportError:
    pyodbc = None  # Optional legacy ODBC fallback

try:
    import core_bridge
except ImportError:
    core_bridge = None  # Optional native OpenAccess Studio --pipe bridge

logger = logging.getLogger(__name__)

# Exact table & sentinel constants matching OpenAccessCore_v1.twin (slice-9.0)
EMBEDDED_APP_TABLE = "USysOA_AppStore"
LEGACY_APP_TABLE = "~OAApplicationStore"
SNAPSHOTS_TABLE = "USysOA_Snapshots"
PROTECTED_ENC_PREFIX = "OAENC1:"
PROTECTED_META_KEY = "Meta:Protected"

_DEFAULT_APP_CONFIG = {
    "startupForm": "",
    "runtimeMode": False,
    "appTitle": "",
    "hideNavPane": False,
    "lockDesign": False,
    "autoBackupOnDdl": True,
    "singleWindowMode": True,
    "theme": "",
    "tableLookups": {}
}

# Optional injectable connection factory for unit tests
_connection_factory = None


def set_connection_factory(factory) -> None:
    """Override DB connection factory (useful for automated tests)."""
    global _connection_factory
    _connection_factory = factory


def _use_core_bridge() -> bool:
    """Use native OpenAccess Studio --pipe bridge whenever available and no test connection factory is injected."""
    return _connection_factory is None and core_bridge is not None and core_bridge.is_available()


def _get_odbc_driver() -> str:
    if pyodbc is None:
        raise RuntimeError("pyodbc is not installed.")
    drivers = pyodbc.drivers()
    for d in (
        "Microsoft Access Driver (*.mdb, *.accdb)",
        "Microsoft Access Driver (*.accdb)",
        "Microsoft Access Driver (*.mdb)",
    ):
        if d in drivers:
            return d
    raise RuntimeError("Microsoft Access ODBC driver not found.")


def _connect_db(db_path: str):
    if _connection_factory is not None:
        return _connection_factory(db_path)
    if not os.path.exists(db_path):
        raise FileNotFoundError(f"Database file not found: {db_path}")
    driver = _get_odbc_driver()
    conn_str = f"DRIVER={{{driver}}};DBQ={db_path};"
    return pyodbc.connect(conn_str)


def _utc_stamp() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%S")


def _snapshot_stamp(tag: str = "mcp") -> str:
    base = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
    micro = f"{int((time.time() % 1) * 1000000):06d}"
    clean_tag = sanitize_oa_name(tag)
    return f"{base}_{micro}_{clean_tag}" if clean_tag else f"{base}_{micro}"


def _table_exists(conn, table_name: str) -> bool:
    cur = conn.cursor()
    try:
        for row in cur.tables():
            if str(row.table_name or "").lower() == table_name.lower():
                return True
    except Exception:
        pass
    try:
        cur.execute(f"SELECT TOP 1 * FROM [{table_name}]")
        return True
    except Exception:
        return False


def _resolve_read_store_table(conn) -> Optional[str]:
    if _table_exists(conn, EMBEDDED_APP_TABLE):
        return EMBEDDED_APP_TABLE
    if _table_exists(conn, LEGACY_APP_TABLE):
        return LEGACY_APP_TABLE
    return None


def _ensure_app_store_table(conn) -> str:
    if not _table_exists(conn, EMBEDDED_APP_TABLE):
        cur = conn.cursor()
        cur.execute(
            f"CREATE TABLE [{EMBEDDED_APP_TABLE}] ("
            f"[StoreId] COUNTER PRIMARY KEY, "
            f"[ObjKey] TEXT(200), "
            f"[ObjType] TEXT(20), "
            f"[ObjName] TEXT(128), "
            f"[Payload] MEMO, "
            f"[UpdatedUtc] TEXT(32))"
        )
        conn.commit()
    return EMBEDDED_APP_TABLE


def _ensure_snapshots_table(conn) -> str:
    if not _table_exists(conn, SNAPSHOTS_TABLE):
        cur = conn.cursor()
        cur.execute(
            f"CREATE TABLE [{SNAPSHOTS_TABLE}] ("
            f"[SnapId] COUNTER PRIMARY KEY, "
            f"[ObjKey] TEXT(200), "
            f"[ObjType] TEXT(20), "
            f"[ObjName] TEXT(128), "
            f"[Stamp] TEXT(64), "
            f"[Tag] TEXT(32), "
            f"[Payload] MEMO, "
            f"[SizeBytes] LONG)"
        )
        conn.commit()
    return SNAPSHOTS_TABLE


def _is_protected_runtime_db(conn, store_tbl: Optional[str]) -> bool:
    if not store_tbl:
        return False
    cur = conn.cursor()
    try:
        cur.execute(f"SELECT [ObjKey], [Payload] FROM [{store_tbl}]")
        for row in cur.fetchall():
            okey = str(row[0] or "").strip()
            payload = str(row[1] or "")
            if okey.lower() == PROTECTED_META_KEY.lower() or payload.startswith(PROTECTED_ENC_PREFIX):
                return True
    except Exception:
        pass
    return False


def _read_store_payload(conn, obj_type: str, obj_name: str) -> Tuple[Optional[str], Optional[str], Optional[str]]:
    """Return (payload, updated_utc, store_table_name) or (None, None, None)."""
    store_tbl = _resolve_read_store_table(conn)
    if not store_tbl:
        return None, None, None
    cur = conn.cursor()
    cur.execute(f"SELECT [ObjType], [ObjName], [Payload], [UpdatedUtc] FROM [{store_tbl}]")
    for row in cur.fetchall():
        rt = str(row[0] or "").strip()
        rn = str(row[1] or "").strip()
        if rt.lower() == obj_type.lower() and rn.lower() == obj_name.lower():
            return str(row[2] or ""), str(row[3] or ""), store_tbl
    return None, None, store_tbl


def _write_store_payload(
    conn,
    obj_type: str,
    obj_name: str,
    payload: str,
    create_snapshot: bool = True,
    snapshot_tag: str = "mcp_save"
) -> Dict[str, Any]:
    """Upsert payload into OA_SysAppStore with Protected Runtime guard and auto-snapshot."""
    existing_tbl = _resolve_read_store_table(conn)
    if _is_protected_runtime_db(conn, existing_tbl):
        return {
            "success": False,
            "error": "Database is a Protected Runtime (.oade). Application objects are encrypted and cannot be modified."
        }

    tbl = _ensure_app_store_table(conn)
    cur = conn.cursor()
    obj_key = f"{obj_type}:{obj_name}"
    now_utc = _utc_stamp()

    # Check if row exists (case-insensitive)
    cur.execute(f"SELECT [StoreId], [ObjType], [ObjName], [Payload] FROM [{tbl}]")
    existing_id = None
    old_payload = None
    for row in cur.fetchall():
        if str(row[1] or "").strip().lower() == obj_type.lower() and str(row[2] or "").strip().lower() == obj_name.lower():
            existing_id = row[0]
            old_payload = str(row[3] or "")
            break

    snap_created = False
    if create_snapshot and existing_id is not None and old_payload and obj_type.lower() in ("form", "report", "module"):
        try:
            _insert_snapshot_row(conn, obj_type, obj_name, old_payload, snapshot_tag)
            snap_created = True
        except Exception as e:
            logger.debug(f"Snapshot skipped for {obj_key}: {e}")

    if existing_id is not None:
        cur.execute(
            f"UPDATE [{tbl}] SET [ObjKey] = ?, [ObjType] = ?, [ObjName] = ?, [Payload] = ?, [UpdatedUtc] = ? WHERE [StoreId] = ?",
            (obj_key, obj_type, obj_name, payload, now_utc, existing_id)
        )
    else:
        cur.execute(
            f"INSERT INTO [{tbl}] ([ObjKey], [ObjType], [ObjName], [Payload], [UpdatedUtc]) VALUES (?, ?, ?, ?, ?)",
            (obj_key, obj_type, obj_name, payload, now_utc)
        )
    conn.commit()
    return {"success": True, "table": tbl, "updated_utc": now_utc, "snapshot_created": snap_created}


def _delete_store_payload(conn, obj_type: str, obj_name: str) -> Tuple[bool, Optional[str]]:
    store_tbl = _resolve_read_store_table(conn)
    if not store_tbl:
        return False, None
    if _is_protected_runtime_db(conn, store_tbl):
        raise PermissionError("Database is a Protected Runtime (.oade) and cannot be modified.")
    cur = conn.cursor()
    cur.execute(f"SELECT [StoreId], [ObjType], [ObjName], [Payload] FROM [{store_tbl}]")
    target_ids = []
    for row in cur.fetchall():
        if str(row[1] or "").strip().lower() == obj_type.lower() and str(row[2] or "").strip().lower() == obj_name.lower():
            target_ids.append((row[0], str(row[3] or "")))
    if not target_ids:
        return False, store_tbl
    for sid, old_payload in target_ids:
        if old_payload and obj_type.lower() in ("form", "report", "module"):
            try:
                _insert_snapshot_row(conn, obj_type, obj_name, old_payload, "pre_delete")
            except Exception:
                pass
        cur.execute(f"DELETE FROM [{store_tbl}] WHERE [StoreId] = ?", (sid,))
    conn.commit()
    return True, store_tbl


def _insert_snapshot_row(conn, obj_type: str, obj_name: str, payload: str, tag: str = "mcp_save") -> str:
    snap_tbl = _ensure_snapshots_table(conn)
    stamp = _snapshot_stamp(tag)
    obj_key = f"{obj_type}:{obj_name}"
    size_bytes = len(payload.encode("utf-8"))
    cur = conn.cursor()
    cur.execute(
        f"INSERT INTO [{snap_tbl}] ([ObjKey], [ObjType], [ObjName], [Stamp], [Tag], [Payload], [SizeBytes]) "
        f"VALUES (?, ?, ?, ?, ?, ?, ?)",
        (obj_key, obj_type, obj_name, stamp, tag[:32], payload, size_bytes)
    )
    conn.commit()
    return stamp


def get_oa_app_dir(db_path: str, subfolder: str = "", create: bool = False) -> str:
    """Get legacy <db>.oa_app sidecar directory path (only created if create=True)."""
    base_dir = db_path + ".oa_app"
    target_dir = os.path.join(base_dir, subfolder) if subfolder else base_dir
    if create:
        os.makedirs(target_dir, exist_ok=True)
    return target_dir


def sanitize_oa_name(name: str) -> str:
    """Sanitize object name to match OpenAccessCore SanitizeObjectFileName rules."""
    s = str(name or "").strip()
    for ch in ['\\', '/', ':', '*', '?', '"', '<', '>', '|']:
        s = s.replace(ch, '_')
    return s


def _atomic_write_text(file_path: str, content: str) -> None:
    tmp_path = f"{file_path}.{uuid.uuid4().hex[:6]}.tmp"
    with open(tmp_path, "w", encoding="utf-8") as f:
        f.write(content)
    os.replace(tmp_path, file_path)


# --- Modern slice-9.0 Schema Constructors ---

def default_tree_mode() -> Dict[str, Any]:
    """Default in-memory Hierarchical Tree Report configuration (zero temp tables)."""
    return {
        "enabled": False,
        "keyField": "",
        "parentField": "",
        "displayField": "",
        "codeField": "",
        "rootParentValue": "0",
        "maxLevel": 0,
        "indentPx": 20,
        "showMarkers": True,
        "boldParents": True,
        "shadeParents": True
    }


def create_blank_form_def(form_name: str, record_source: str = "") -> Dict[str, Any]:
    """Create a pristine OpenAccess Form definition conforming to schemaVersion 3 (slice-9.0)."""
    clean_name = sanitize_oa_name(form_name)
    return {
        "schemaVersion": 3,
        "name": clean_name,
        "caption": clean_name,
        "recordSource": record_source,
        "defaultView": "Single Form",
        "rightToLeft": False,
        "width": 756,
        "maximizeOnOpen": False,
        "bgEffect": "None",
        "bgOpacity": 85,
        "bgSpeed": "Normal",
        "bgTarget": "Whole Form",
        "scrollBars": "Both",
        "recordSelectors": True,
        "navigationButtons": True,
        "dividingLines": True,
        "autoResize": True,
        "autoCenter": True,
        "borderStyle": "Sizable",
        "controlBox": True,
        "minMaxButtons": "Both Enabled",
        "modal": False,
        "popUp": False,
        "gridX": 12,
        "gridY": 12,
        "filter": "",
        "filterOn": False,
        "orderBy": "",
        "orderByOn": False,
        "allowFilters": True,
        "allowEdits": True,
        "allowAdditions": True,
        "allowDeletions": True,
        "dataEntry": False,
        "allowDatasheetView": True,
        "recordsetType": "Dynaset",
        "recordLocks": "No Locks",
        "cycle": "All Records",
        "keyPreview": False,
        "timerInterval": 0,
        "hasModule": False,
        "moduleName": "",
        "onOpen": "",
        "onLoad": "",
        "onCurrent": "",
        "beforeUpdate": "",
        "afterUpdate": "",
        "onClose": "",
        "onUnload": "",
        "onResize": "",
        "onTimer": "",
        "onError": "",
        "tag": "",
        "sections": {
            "header": {"height": 60, "backColor": "#F8FAFC", "visible": True},
            "pageHeader": {"height": 36, "backColor": "#FFFFFF", "visible": False},
            "detail": {"height": 360, "backColor": "#FFFFFF", "visible": True},
            "pageFooter": {"height": 36, "backColor": "#FFFFFF", "visible": False},
            "footer": {"height": 48, "backColor": "#F8FAFC", "visible": True}
        },
        "controls": []
    }


def create_blank_report_def(report_name: str, record_source: str = "") -> Dict[str, Any]:
    """Create a pristine OpenAccess Report definition conforming to schemaVersion 2 (slice-9.0 + Tree Mode)."""
    clean_name = sanitize_oa_name(report_name)
    return {
        "schemaVersion": 2,
        "name": clean_name,
        "caption": clean_name,
        "recordSource": record_source,
        "width": 684,
        "paperSize": "A4",
        "orientation": "portrait",
        "rightToLeft": False,
        "detailForceNewPage": "none",
        "groupForceNewPage": "none",
        "reportHeaderMode": "first",
        "pageHeaderMode": "all",
        "pageFooterMode": "all",
        "onOpen": "",
        "onLoad": "",
        "hasModule": False,
        "moduleName": "",
        "groups": [],
        "treeMode": default_tree_mode(),
        "sections": {
            "reportHeader": {"height": 60, "backColor": "#FFFFFF", "visible": True},
            "pageHeader": {"height": 36, "backColor": "#FFFFFF", "visible": True},
            "groupHeader": {"height": 36, "backColor": "#FFFFFF", "visible": False},
            "detail": {"height": 36, "backColor": "#FFFFFF", "visible": True},
            "groupFooter": {"height": 36, "backColor": "#FFFFFF", "visible": False},
            "pageFooter": {"height": 36, "backColor": "#FFFFFF", "visible": True},
            "reportFooter": {"height": 48, "backColor": "#FFFFFF", "visible": True}
        },
        "controls": []
    }


def make_form_control(
    ctrl_type: str,
    ctrl_id: str,
    name: str,
    section: str = "detail",
    left: int = 12,
    top: int = 12,
    width: int = 180,
    height: int = 24,
    extra: Optional[Dict[str, Any]] = None
) -> Dict[str, Any]:
    """Build a control dictionary conforming to OpenAccess Form Schema v3 (slice-9.0)."""
    t = str(ctrl_type or "textbox").lower()
    ctrl: Dict[str, Any] = {
        "id": ctrl_id,
        "type": t,
        "name": name,
        "section": section,
        "left": max(0, int(left)),
        "top": max(0, int(top)),
        "width": max(12, int(width)),
        "height": max(4, int(height)),
        "caption": "",
        "controlSource": "",
        "rowSourceType": "Table/Query",
        "rowSource": "",
        "boundColumn": "1" if t == "combobox" else "",
        "displayColumn": "",
        "columnCount": 2 if t == "combobox" else 1,
        "columnWidths": '0";2"' if t == "combobox" else "",
        "limitToList": True,
        "sourceObject": "",
        "linkMasterFields": "",
        "linkChildFields": "",
        "defaultValue": "",
        "format": "",
        "inputMask": "",
        "validationRule": "",
        "validationText": "",
        "required": False,
        "fontSize": 12,
        "fontWeight": "normal",
        "fontItalic": False,
        "textAlign": "auto",
        "foreColor": "#1E293B",
        "backColor": "",
        "borderColor": "",
        "borderWidth": 1,
        "borderStyle": "solid",
        "borderRadius": 0,
        "specialEffect": "Flat",
        "anchoring": "Top Left",
        "visible": True,
        "enabled": True,
        "locked": False,
        "designLocked": False,
        "tabIndex": 0,
        "tabStop": True,
        "controlTipText": "",
        "statusBarText": "",
        "helpContextId": 0,
        "groupId": "",
        "tag": "",
        "onClick": "",
        "onDblClick": "",
        "beforeUpdate": "",
        "afterUpdate": "",
        "onChange": "",
        "onEnter": "",
        "onExit": "",
        "onGotFocus": "",
        "onLostFocus": "",
        "onKeyDown": "",
        "onKeyPress": "",
        "onKeyUp": "",
        "onMouseDown": "",
        "onMouseUp": ""
    }
    if t == "treeview":
        ctrl.update({
            "keyField": "",
            "parentField": "",
            "displayField": "",
            "codeField": "",
            "rootParentValue": "0",
            "searchControl": "",
            "showPrintButton": True,
            "printScope": "Expanded Nodes Only",
            "printReportName": "",
            "listIndex": -1
        })
    elif t == "qrcode":
        ctrl.update({"sourceControl": "", "ecLevel": "L"})
    elif t == "datepicker":
        ctrl.update({"format": "Short Date", "showDatePicker": "For Dates"})
    elif t == "textbox":
        ctrl.update({"showDatePicker": "For Dates"})
    elif t == "googlemap":
        ctrl.update({
            "sourceControl": "",
            "mapZoom": 15,
            "mapType": "Roadmap",
            "mapShowToolbar": True,
            "mapDefaultLocation": "Amman, Jordan"
        })
    if extra:
        ctrl.update(extra)
    if t in ("line", "pagebreak"):
        ctrl.pop("borderRadius", None)
    elif "borderRadius" in ctrl:
        try:
            ctrl["borderRadius"] = max(0, min(64, int(ctrl["borderRadius"])))
        except Exception:
            ctrl["borderRadius"] = 0
    return ctrl


def pick_smart_display_column(cols: List[Dict[str, Any]], bound_col: str = "") -> str:
    """Prefer human-readable name/title/description columns over raw numeric IDs or codes."""
    if not cols:
        return bound_col
    b_low = (bound_col or "").strip().lower()
    name_rx = re.compile(r'(?:^|_)(?:name|title|desc|description|label|caption|text|fullname|st_name|accname|اسم)', re.IGNORECASE)
    for c in cols:
        cn = str(c.get("name", ""))
        ct = str(c.get("type", "")).lower()
        if cn.lower() != b_low and not any(k in ct for k in ("bool", "bit", "yesno")) and name_rx.search(cn):
            return cn
    for c in cols:
        cn = str(c.get("name", ""))
        ct = str(c.get("type", "")).lower()
        if cn.lower() != b_low and any(k in ct for k in ("char", "text", "memo", "str")):
            return cn
    for c in cols:
        cn = str(c.get("name", ""))
        ct = str(c.get("type", "")).lower()
        if cn.lower() != b_low and not any(k in ct for k in ("bool", "bit", "yesno")):
            return cn
    return bound_col or str(cols[0].get("name", ""))


# --- CRUD Operations (Single-File OA_SysAppStore + Legacy Sidecar Read Fallback) ---

def list_oa_objects(db_path: str, object_type: str = "all") -> Dict[str, Any]:
    """List all OpenAccess forms, reports, and modules stored in USysOA_AppStore (plus any legacy .oa_app fallback)."""
    filter_type = str(object_type or "all").strip().lower()
    forms_map: Dict[str, Dict[str, Any]] = {}
    reports_map: Dict[str, Dict[str, Any]] = {}
    modules_map: Dict[str, Dict[str, Any]] = {}
    storage_mode = EMBEDDED_APP_TABLE
    protected_runtime = False

    # 1. Primary: Native OpenAccess Studio --pipe bridge (0% Office/ODBC)
    if _use_core_bridge() and os.path.exists(db_path):
        try:
            client = core_bridge.get_client()
            try:
                cfg_meta = client.app_get_config(db_path)
                protected_runtime = bool(cfg_meta.get("protectedRuntime"))
            except Exception:
                pass
            rpc_filter = "" if filter_type == "all" else filter_type
            for obj in client.app_list_objects(db_path, rpc_filter):
                ot = str(obj.get("type") or "").strip()
                on = str(obj.get("name") or "").strip()
                if not ot or not on:
                    continue
                item = {
                    "name": on,
                    "type": ot,
                    "storage": EMBEDDED_APP_TABLE,
                    "encrypted": protected_runtime,
                }
                ot_low = ot.lower()
                if ot_low == "form" and filter_type in ("all", "form", "forms"):
                    forms_map[on.lower()] = item
                elif ot_low == "report" and filter_type in ("all", "report", "reports"):
                    reports_map[on.lower()] = item
                elif ot_low == "module" and filter_type in ("all", "module", "modules"):
                    modules_map[on.lower()] = item
        except Exception as e:
            logger.warning(f"Core bridge list_oa_objects failed for {db_path}: {e}")
    # 1b. Legacy ODBC fallback when OpenAccess Studio EXE is not present
    elif os.path.exists(db_path) or _connection_factory is not None:
        try:
            with _connect_db(db_path) as conn:
                store_tbl = _resolve_read_store_table(conn)
                if store_tbl:
                    storage_mode = store_tbl
                    protected_runtime = _is_protected_runtime_db(conn, store_tbl)
                    cur = conn.cursor()
                    cur.execute(f"SELECT [ObjType], [ObjName], [Payload], [UpdatedUtc] FROM [{store_tbl}]")
                    for row in cur.fetchall():
                        ot = str(row[0] or "").strip()
                        on = str(row[1] or "").strip()
                        pl = str(row[2] or "")
                        ut = str(row[3] or "")
                        if not ot or not on or ot.lower() in ("config", "meta", "users"):
                            continue
                        item = {
                            "name": on,
                            "type": ot,
                            "size_bytes": len(pl.encode("utf-8")),
                            "modified": ut,
                            "storage": store_tbl,
                            "encrypted": pl.startswith(PROTECTED_ENC_PREFIX)
                        }
                        ot_low = ot.lower()
                        if ot_low == "form" and filter_type in ("all", "form", "forms"):
                            forms_map[on.lower()] = item
                        elif ot_low == "report" and filter_type in ("all", "report", "reports"):
                            reports_map[on.lower()] = item
                        elif ot_low == "module" and filter_type in ("all", "module", "modules"):
                            modules_map[on.lower()] = item
        except Exception as e:
            logger.warning(f"Could not read USysOA_AppStore from {db_path}: {e}")

    # 2. Legacy sidecar read-only merge (so un-migrated .oa_app items remain visible)
    base_dir = db_path + ".oa_app"
    legacy_found = False
    if os.path.exists(base_dir):
        for sub, ext, target_map, label, allowed in (
            ("forms", ".json", forms_map, "Form", ("all", "form", "forms")),
            ("reports", ".json", reports_map, "Report", ("all", "report", "reports")),
            ("modules", ".bas", modules_map, "Module", ("all", "module", "modules")),
        ):
            sub_dir = os.path.join(base_dir, sub)
            if filter_type in allowed and os.path.exists(sub_dir):
                for f in sorted(os.listdir(sub_dir)):
                    if f.lower().endswith(ext):
                        obj_name = f[:-len(ext)]
                        if obj_name.lower() not in target_map:
                            legacy_found = True
                            full_p = os.path.join(sub_dir, f)
                            stat = os.stat(full_p)
                            target_map[obj_name.lower()] = {
                                "name": obj_name,
                                "type": label,
                                "size_bytes": stat.st_size,
                                "modified": time.strftime("%Y-%m-%dT%H:%M:%S", time.localtime(stat.st_mtime)),
                                "storage": "legacy_sidecar"
                            }

    forms = sorted(forms_map.values(), key=lambda x: x["name"].lower())
    reports = sorted(reports_map.values(), key=lambda x: x["name"].lower())
    modules = sorted(modules_map.values(), key=lambda x: x["name"].lower())

    return {
        "success": True,
        "database": os.path.basename(db_path),
        "storage": storage_mode,
        "protected_runtime": protected_runtime,
        "has_legacy_sidecar": legacy_found,
        "forms": forms,
        "reports": reports,
        "modules": modules,
        "total_count": len(forms) + len(reports) + len(modules)
    }


def get_oa_form(db_path: str, form_name: str) -> Dict[str, Any]:
    """Read an OpenAccess form definition (JSON schema v3) from USysOA_AppStore (with .oa_app fallback)."""
    clean_name = sanitize_oa_name(form_name)
    if _use_core_bridge() and os.path.exists(db_path):
        try:
            res = core_bridge.get_client().app_get_form(db_path, clean_name)
            definition = res.get("definition")
            if isinstance(definition, dict):
                return {
                    "success": True,
                    "name": str(res.get("name") or clean_name),
                    "storage": EMBEDDED_APP_TABLE,
                    "controls_count": len(definition.get("controls", [])),
                    "definition": definition,
                }
        except Exception as e:
            logger.debug(f"Core bridge get_oa_form fallback for '{clean_name}': {e}")
    else:
        try:
            with _connect_db(db_path) as conn:
                payload, updated_utc, tbl = _read_store_payload(conn, "Form", clean_name)
                if payload is not None:
                    if payload.startswith(PROTECTED_ENC_PREFIX):
                        return {"success": False, "error": f"Form '{clean_name}' is encrypted inside a Protected Runtime (.oade)."}
                    definition = json.loads(payload)
                    return {
                        "success": True,
                        "name": clean_name,
                        "storage": tbl,
                        "updated_utc": updated_utc,
                        "controls_count": len(definition.get("controls", [])),
                        "definition": definition
                    }
        except Exception as e:
            logger.debug(f"USysOA_AppStore read fallback for form '{clean_name}': {e}")

    legacy_path = os.path.join(get_oa_app_dir(db_path, "forms", create=False), f"{clean_name}.json")
    if os.path.exists(legacy_path):
        with open(legacy_path, "r", encoding="utf-8") as f:
            definition = json.load(f)
        return {
            "success": True,
            "name": clean_name,
            "storage": "legacy_sidecar",
            "file_path": os.path.abspath(legacy_path),
            "controls_count": len(definition.get("controls", [])),
            "definition": definition
        }

    return {"success": False, "error": f"Form '{clean_name}' not found in {EMBEDDED_APP_TABLE}."}


def _normalize_form_twips_to_px(form_def: Dict[str, Any]) -> bool:
    """Detect MS Access Twips dimensions (15 twips = 1 px) and normalize them to pixels in-place."""
    if not isinstance(form_def, dict):
        return False

    width_val = form_def.get("width", 0) or 0
    sections = form_def.get("sections") if isinstance(form_def.get("sections"), dict) else {}
    controls = form_def.get("controls") if isinstance(form_def.get("controls"), list) else []

    max_sec_h = max(
        [int(v.get("height", 0) or 0) for v in sections.values() if isinstance(v, dict)] + [0]
    )
    max_ctrl_dim = max(
        [
            max(
                int(c.get("left", 0) or 0),
                int(c.get("top", 0) or 0),
                int(c.get("width", 0) or 0),
                int(c.get("height", 0) or 0),
            )
            for c in controls
            if isinstance(c, dict)
        ] + [0]
    )

    # Heuristic: values >= 3000px width or >= 2500px section/control indicate MS Access Twips
    is_twips = (int(width_val) >= 3000) or (max_sec_h >= 2500) or (max_ctrl_dim >= 3000)
    if not is_twips:
        return False

    if int(width_val) >= 1800:
        form_def["width"] = max(360, _snap12(int(round(int(width_val) / 15.0))))

    for sec_v in sections.values():
        if isinstance(sec_v, dict):
            sh = int(sec_v.get("height", 0) or 0)
            # Only scale section heights that are in Twips (>= 180); keep default pixel heights (e.g. 24, 48)
            if sh >= 180:
                sec_v["height"] = max(24, _snap12(int(round(sh / 15.0))))

    for c in controls:
        if not isinstance(c, dict):
            continue
        for key, min_v in (("left", 0), ("top", 0), ("width", 24), ("height", 18)):
            if key in c and isinstance(c[key], (int, float)):
                val = int(c[key])
                if val > 0:
                    c[key] = max(min_v, int(round(val / 15.0)))

    return True




def save_oa_form(db_path: str, form_name: str, definition: Any) -> Dict[str, Any]:
    """Save an OpenAccess form definition (JSON schema v3) directly into USysOA_AppStore."""
    clean_name = sanitize_oa_name(form_name)
    if isinstance(definition, str):
        try:
            definition = json.loads(definition)
        except Exception as e:
            return {"success": False, "error": f"Invalid JSON string in definition: {e}"}

    if not isinstance(definition, dict):
        return {"success": False, "error": "Form definition must be a valid JSON dictionary."}

    definition["name"] = clean_name
    definition.setdefault("schemaVersion", 3)
    if not isinstance(definition.get("controls"), list):
        definition["controls"] = []

    _normalize_form_twips_to_px(definition)

    if _use_core_bridge():
        try:
            core_bridge.get_client().app_save_form(db_path, clean_name, definition)
            return {
                "success": True,
                "name": clean_name,
                "storage": EMBEDDED_APP_TABLE,
                "updated_utc": _utc_stamp(),
                "snapshot_created": True,
                "controls_count": len(definition.get("controls", [])),
                "message": f"Form '{clean_name}' saved directly in {EMBEDDED_APP_TABLE}."
            }
        except Exception as e:
            return {"success": False, "error": str(e)}

    payload = json.dumps(definition, ensure_ascii=False)
    with _connect_db(db_path) as conn:
        wres = _write_store_payload(conn, "Form", clean_name, payload, create_snapshot=True, snapshot_tag="mcp_save")
    if not wres.get("success"):
        return wres

    return {
        "success": True,
        "name": clean_name,
        "storage": wres["table"],
        "updated_utc": wres["updated_utc"],
        "snapshot_created": wres["snapshot_created"],
        "controls_count": len(definition.get("controls", [])),
        "message": f"Form '{clean_name}' saved directly in {EMBEDDED_APP_TABLE}."
    }


def get_oa_report(db_path: str, report_name: str) -> Dict[str, Any]:
    """Read an OpenAccess report definition (JSON schema v2) from USysOA_AppStore (with .oa_app fallback)."""
    clean_name = sanitize_oa_name(report_name)
    if _use_core_bridge() and os.path.exists(db_path):
        try:
            res = core_bridge.get_client().app_get_report(db_path, clean_name)
            definition = res.get("definition")
            if isinstance(definition, dict):
                return {
                    "success": True,
                    "name": str(res.get("name") or clean_name),
                    "storage": EMBEDDED_APP_TABLE,
                    "controls_count": len(definition.get("controls", [])),
                    "definition": definition,
                }
        except Exception as e:
            logger.debug(f"Core bridge get_oa_report fallback for '{clean_name}': {e}")
    else:
        try:
            with _connect_db(db_path) as conn:
                payload, updated_utc, tbl = _read_store_payload(conn, "Report", clean_name)
                if payload is not None:
                    if payload.startswith(PROTECTED_ENC_PREFIX):
                        return {"success": False, "error": f"Report '{clean_name}' is encrypted inside a Protected Runtime (.oade)."}
                    definition = json.loads(payload)
                    return {
                        "success": True,
                        "name": clean_name,
                        "storage": tbl,
                        "updated_utc": updated_utc,
                        "controls_count": len(definition.get("controls", [])),
                        "definition": definition
                    }
        except Exception as e:
            logger.debug(f"USysOA_AppStore read fallback for report '{clean_name}': {e}")

    legacy_path = os.path.join(get_oa_app_dir(db_path, "reports", create=False), f"{clean_name}.json")
    if os.path.exists(legacy_path):
        with open(legacy_path, "r", encoding="utf-8") as f:
            definition = json.load(f)
        return {
            "success": True,
            "name": clean_name,
            "storage": "legacy_sidecar",
            "file_path": os.path.abspath(legacy_path),
            "controls_count": len(definition.get("controls", [])),
            "definition": definition
        }

    return {"success": False, "error": f"Report '{clean_name}' not found in {EMBEDDED_APP_TABLE}."}


def save_oa_report(db_path: str, report_name: str, definition: Any) -> Dict[str, Any]:
    """Save an OpenAccess report definition (JSON schema v2) directly into USysOA_AppStore."""
    clean_name = sanitize_oa_name(report_name)
    if isinstance(definition, str):
        try:
            definition = json.loads(definition)
        except Exception as e:
            return {"success": False, "error": f"Invalid JSON string in definition: {e}"}

    if not isinstance(definition, dict):
        return {"success": False, "error": "Report definition must be a valid JSON dictionary."}

    definition["name"] = clean_name
    definition.setdefault("schemaVersion", 2)
    if not isinstance(definition.get("controls"), list):
        definition["controls"] = []
    if "treeMode" not in definition or not isinstance(definition["treeMode"], dict):
        definition["treeMode"] = default_tree_mode()

    if _use_core_bridge():
        try:
            core_bridge.get_client().app_save_report(db_path, clean_name, definition)
            return {
                "success": True,
                "name": clean_name,
                "storage": EMBEDDED_APP_TABLE,
                "updated_utc": _utc_stamp(),
                "snapshot_created": True,
                "controls_count": len(definition.get("controls", [])),
                "message": f"Report '{clean_name}' saved directly in {EMBEDDED_APP_TABLE}."
            }
        except Exception as e:
            return {"success": False, "error": str(e)}

    payload = json.dumps(definition, ensure_ascii=False)
    with _connect_db(db_path) as conn:
        wres = _write_store_payload(conn, "Report", clean_name, payload, create_snapshot=True, snapshot_tag="mcp_save")
    if not wres.get("success"):
        return wres

    return {
        "success": True,
        "name": clean_name,
        "storage": wres["table"],
        "updated_utc": wres["updated_utc"],
        "snapshot_created": wres["snapshot_created"],
        "controls_count": len(definition.get("controls", [])),
        "message": f"Report '{clean_name}' saved directly in {EMBEDDED_APP_TABLE}."
    }


def get_oa_module(db_path: str, module_name: str) -> Dict[str, Any]:
    """Read an OpenAccess VBA module from USysOA_AppStore (with .oa_app fallback)."""
    clean_name = sanitize_oa_name(module_name)
    code = None
    storage = None
    updated_utc = ""

    if _use_core_bridge() and os.path.exists(db_path):
        try:
            res = core_bridge.get_client().app_get_module(db_path, clean_name)
            code = str(res.get("code") or "")
            storage = EMBEDDED_APP_TABLE
        except Exception as e:
            logger.debug(f"Core bridge get_oa_module fallback for '{clean_name}': {e}")
    else:
        try:
            with _connect_db(db_path) as conn:
                payload, ut, tbl = _read_store_payload(conn, "Module", clean_name)
                if payload is not None:
                    if payload.startswith(PROTECTED_ENC_PREFIX):
                        return {"success": False, "error": f"Module '{clean_name}' is encrypted inside a Protected Runtime (.oade)."}
                    code = payload
                    storage = tbl
                    updated_utc = ut or ""
        except Exception as e:
            logger.debug(f"USysOA_AppStore read fallback for module '{clean_name}': {e}")

    if code is None:
        legacy_path = os.path.join(get_oa_app_dir(db_path, "modules", create=False), f"{clean_name}.bas")
        if os.path.exists(legacy_path):
            with open(legacy_path, "r", encoding="utf-8", errors="replace") as f:
                code = f.read()
            storage = "legacy_sidecar"

    if code is None:
        return {"success": False, "error": f"Module '{clean_name}' not found in {EMBEDDED_APP_TABLE}."}

    procs = re.findall(
        r'^\s*(?:Public|Private|Friend)?\s*(?:Static)?\s*(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+([a-zA-Z0-9_]+)',
        code, re.MULTILINE | re.IGNORECASE
    )
    return {
        "success": True,
        "name": clean_name,
        "storage": storage,
        "updated_utc": updated_utc,
        "procedures": procs,
        "procedures_count": len(procs),
        "code": code
    }


def save_oa_module(db_path: str, module_name: str, code: str) -> Dict[str, Any]:
    """Save an OpenAccess VBA module directly into USysOA_AppStore."""
    clean_name = sanitize_oa_name(module_name)
    lines = str(code or "").splitlines()
    clean_lines = []
    seen_compare = False
    for line in lines:
        if line.strip().lower() == "option compare database":
            if not seen_compare:
                clean_lines.append(line)
                seen_compare = True
            continue
        clean_lines.append(line)

    sanitized_code = "\r\n".join(clean_lines)
    procs = re.findall(
        r'^\s*(?:Public|Private|Friend)?\s*(?:Static)?\s*(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+([a-zA-Z0-9_]+)',
        sanitized_code, re.MULTILINE | re.IGNORECASE
    )

    if _use_core_bridge():
        try:
            core_bridge.get_client().app_save_module(db_path, clean_name, sanitized_code)
            return {
                "success": True,
                "name": clean_name,
                "storage": EMBEDDED_APP_TABLE,
                "updated_utc": _utc_stamp(),
                "snapshot_created": True,
                "procedures_count": len(procs),
                "procedures": procs,
                "message": f"VBA module '{clean_name}' saved directly in {EMBEDDED_APP_TABLE}."
            }
        except Exception as e:
            return {"success": False, "error": str(e)}

    with _connect_db(db_path) as conn:
        wres = _write_store_payload(conn, "Module", clean_name, sanitized_code, create_snapshot=True, snapshot_tag="mcp_save")
    if not wres.get("success"):
        return wres

    return {
        "success": True,
        "name": clean_name,
        "storage": wres["table"],
        "updated_utc": wres["updated_utc"],
        "snapshot_created": wres["snapshot_created"],
        "procedures_count": len(procs),
        "procedures": procs,
        "message": f"VBA module '{clean_name}' saved directly in {EMBEDDED_APP_TABLE}."
    }


def delete_oa_object(db_path: str, object_name: str, object_type: str) -> Dict[str, Any]:
    """Delete an OpenAccess object (Form, Report, or Module) from USysOA_AppStore (and legacy sidecar if present)."""
    clean_name = sanitize_oa_name(object_name)
    t = str(object_type or "").strip().lower()
    if t in ("form", "forms"):
        norm_type, folder, ext = "Form", "forms", ".json"
    elif t in ("report", "reports"):
        norm_type, folder, ext = "Report", "reports", ".json"
    elif t in ("module", "modules"):
        norm_type, folder, ext = "Module", "modules", ".bas"
    else:
        return {"success": False, "error": f"Invalid object_type '{object_type}'. Expected 'Form', 'Report', or 'Module'."}

    deleted_db = False
    if _use_core_bridge():
        try:
            res = core_bridge.get_client().app_delete_object(db_path, norm_type, clean_name)
            deleted_db = bool(res.get("deleted", True))
        except Exception as e:
            return {"success": False, "error": str(e)}
    else:
        try:
            with _connect_db(db_path) as conn:
                deleted_db, _ = _delete_store_payload(conn, norm_type, clean_name)
        except PermissionError as pe:
            return {"success": False, "error": str(pe)}
        except Exception as e:
            logger.debug(f"DB delete warning for {norm_type}:{clean_name}: {e}")

    deleted_sidecar = False
    legacy_file = os.path.join(get_oa_app_dir(db_path, folder, create=False), f"{clean_name}{ext}")
    if os.path.exists(legacy_file):
        os.remove(legacy_file)
        deleted_sidecar = True

    if not deleted_db and not deleted_sidecar:
        return {"success": False, "error": f"{norm_type} '{clean_name}' not found."}

    return {
        "success": True,
        "name": clean_name,
        "type": norm_type,
        "deleted_from_db": deleted_db,
        "deleted_from_sidecar": deleted_sidecar,
        "message": f"{norm_type} '{clean_name}' deleted successfully."
    }


# --- Application Config (Config:app_config) & Snapshots (USysOA_Snapshots) ---

def get_oa_config(db_path: str) -> Dict[str, Any]:
    """Read OpenAccess Studio app_config (startupForm, appTitle, runtimeMode, theme, tableLookups)."""
    cfg = dict(_DEFAULT_APP_CONFIG)
    cfg["tableLookups"] = {}
    has_store = False
    protected = False
    if _use_core_bridge():
        res = core_bridge.get_client().app_get_config(db_path)
        has_store = bool(res.get("hasEmbeddedAppStore"))
        protected = bool(res.get("protectedRuntime"))
        parsed = res.get("config")
        if isinstance(parsed, dict):
            cfg.update(parsed)
    else:
        with _connect_db(db_path) as conn:
            store_tbl = _resolve_read_store_table(conn)
            has_store = bool(store_tbl)
            protected = _is_protected_runtime_db(conn, store_tbl)
            payload, updated_utc, _ = _read_store_payload(conn, "Config", "app_config")
            if payload and not payload.startswith(PROTECTED_ENC_PREFIX):
                try:
                    parsed = json.loads(payload)
                    if isinstance(parsed, dict):
                        cfg.update(parsed)
                except Exception:
                    pass
    return {
        "success": True,
        "has_embedded_app_store": has_store,
        "protected_runtime": protected,
        "config": cfg
    }


def save_oa_config(db_path: str, config_updates: Any, merge: bool = True) -> Dict[str, Any]:
    """Save or merge OpenAccess Studio app_config directly into USysOA_AppStore (Config:app_config)."""
    if isinstance(config_updates, str):
        config_updates = json.loads(config_updates)
    if not isinstance(config_updates, dict):
        return {"success": False, "error": "config must be a JSON dictionary."}

    final_cfg = dict(_DEFAULT_APP_CONFIG)
    final_cfg["tableLookups"] = {}
    if merge:
        cur_res = get_oa_config(db_path)
        if cur_res.get("success") and isinstance(cur_res.get("config"), dict):
            final_cfg.update(cur_res["config"])

    for k, v in config_updates.items():
        if k == "tableLookups" and isinstance(v, dict) and merge:
            merged_lk = dict(final_cfg.get("tableLookups") or {})
            merged_lk.update(v)
            final_cfg["tableLookups"] = merged_lk
        else:
            final_cfg[k] = v

    if _use_core_bridge():
        try:
            core_bridge.get_client().app_save_config(db_path, final_cfg)
            return {
                "success": True,
                "storage": EMBEDDED_APP_TABLE,
                "updated_utc": _utc_stamp(),
                "config": final_cfg,
                "message": "Saved OpenAccess Studio app_config in USysOA_AppStore."
            }
        except Exception as e:
            return {"success": False, "error": str(e)}

    payload = json.dumps(final_cfg, ensure_ascii=False)
    with _connect_db(db_path) as conn:
        wres = _write_store_payload(conn, "Config", "app_config", payload, create_snapshot=False)
    if not wres.get("success"):
        return wres

    return {
        "success": True,
        "storage": wres["table"],
        "updated_utc": wres["updated_utc"],
        "config": final_cfg,
        "message": "Saved OpenAccess Studio app_config in USysOA_AppStore."
    }


def list_oa_snapshots(db_path: str, object_name: str = "", object_type: str = "") -> Dict[str, Any]:
    """List version snapshots recorded inside USysOA_Snapshots."""
    snaps: List[Dict[str, Any]] = []
    if _use_core_bridge():
        client = core_bridge.get_client()
        targets: List[Tuple[str, str]] = []
        if object_name and object_type:
            targets.append((object_type, object_name))
        else:
            for obj in client.app_list_objects(db_path, object_type or ""):
                ot = str(obj.get("type") or "").strip()
                on = str(obj.get("name") or "").strip()
                if object_name and on.lower() != object_name.strip().lower():
                    continue
                if ot and on:
                    targets.append((ot, on))
        for ot, on in targets:
            try:
                for s in client.app_list_snapshots(db_path, ot, on):
                    snaps.append({
                        "snap_id": str(s.get("id") or ""),
                        "object_type": ot,
                        "object_name": on,
                        "stamp": str(s.get("id") or ""),
                        "timestamp": str(s.get("timestamp") or ""),
                        "tag": str(s.get("tag") or ""),
                        "size_bytes": int(s.get("sizeBytes") or 0),
                    })
            except Exception:
                pass
        snaps.sort(key=lambda x: x.get("stamp", ""), reverse=True)
        return {"success": True, "snapshots": snaps, "total_count": len(snaps)}

    with _connect_db(db_path) as conn:
        if not _table_exists(conn, SNAPSHOTS_TABLE):
            return {"success": True, "snapshots": [], "total_count": 0}
        cur = conn.cursor()
        cur.execute(f"SELECT [SnapId], [ObjType], [ObjName], [Stamp], [Tag], [SizeBytes] FROM [{SNAPSHOTS_TABLE}] ORDER BY [SnapId] DESC")
        for row in cur.fetchall():
            ot = str(row[1] or "").strip()
            on = str(row[2] or "").strip()
            if object_type and ot.lower() != object_type.strip().lower():
                continue
            if object_name and on.lower() != object_name.strip().lower():
                continue
            snaps.append({
                "snap_id": row[0],
                "object_type": ot,
                "object_name": on,
                "stamp": str(row[3] or ""),
                "tag": str(row[4] or ""),
                "size_bytes": int(row[5] or 0)
            })
    return {"success": True, "snapshots": snaps, "total_count": len(snaps)}


def restore_oa_snapshot(
    db_path: str,
    snap_id: Any,
    object_name: str = "",
    object_type: str = "",
) -> Dict[str, Any]:
    """Restore a Form, Report, or Module from USysOA_Snapshots back into USysOA_AppStore."""
    if _use_core_bridge():
        target_stamp = str(snap_id)
        ot = object_type.strip()
        on = object_name.strip()
        if not ot or not on:
            all_snaps = list_oa_snapshots(db_path).get("snapshots") or []
            for s in all_snaps:
                if str(s.get("stamp")) == target_stamp or str(s.get("snap_id")) == target_stamp:
                    ot = s["object_type"]
                    on = s["object_name"]
                    target_stamp = s["stamp"]
                    break
        if not ot or not on:
            return {
                "success": False,
                "error": f"Snapshot '{snap_id}' not found. Pass object_type and object_name with the snapshot stamp ID.",
            }
        try:
            core_bridge.get_client().app_restore_snapshot(db_path, ot, on, target_stamp)
            return {
                "success": True,
                "restored_snap_id": target_stamp,
                "object_type": ot,
                "object_name": on,
                "stamp": target_stamp,
                "message": f"Restored {ot} '{on}' from snapshot '{target_stamp}'.",
            }
        except Exception as e:
            return {"success": False, "error": str(e)}

    with _connect_db(db_path) as conn:
        if not _table_exists(conn, SNAPSHOTS_TABLE):
            return {"success": False, "error": f"Table '{SNAPSHOTS_TABLE}' does not exist."}
        cur = conn.cursor()
        cur.execute(
            f"SELECT [ObjType], [ObjName], [Stamp], [Payload] FROM [{SNAPSHOTS_TABLE}] WHERE [SnapId] = ?",
            (int(snap_id),)
        )
        row = cur.fetchone()
        if not row:
            return {"success": False, "error": f"Snapshot #{snap_id} not found."}
        ot, on, stamp, payload = str(row[0] or "").strip(), str(row[1] or "").strip(), str(row[2] or ""), str(row[3] or "")
        wres = _write_store_payload(conn, ot, on, payload, create_snapshot=True, snapshot_tag="pre_restore")
        if not wres.get("success"):
            return wres
    return {
        "success": True,
        "restored_snap_id": int(snap_id),
        "object_type": ot,
        "object_name": on,
        "stamp": stamp,
        "message": f"Restored {ot} '{on}' from snapshot #{snap_id} ({stamp})."
    }


def migrate_sidecar_to_db(db_path: str) -> Dict[str, Any]:
    """Import all forms, reports, modules, and app_config from legacy <db>.oa_app/ into USysOA_AppStore."""
    base_dir = db_path + ".oa_app"
    if not os.path.exists(base_dir):
        return {"success": False, "error": f"Legacy sidecar folder not found: {base_dir}"}

    imported = {"Form": 0, "Report": 0, "Module": 0, "Config": 0}
    if _use_core_bridge():
        for sub, ext, otype in (("forms", ".json", "Form"), ("reports", ".json", "Report"), ("modules", ".bas", "Module")):
            sub_dir = os.path.join(base_dir, sub)
            if not os.path.exists(sub_dir):
                continue
            for fn in sorted(os.listdir(sub_dir)):
                if fn.lower().endswith(ext):
                    oname = sanitize_oa_name(fn[:-len(ext)])
                    with open(os.path.join(sub_dir, fn), "r", encoding="utf-8", errors="replace") as f:
                        payload = f.read()
                    if otype == "Form":
                        wres = save_oa_form(db_path, oname, payload)
                    elif otype == "Report":
                        wres = save_oa_report(db_path, oname, payload)
                    else:
                        wres = save_oa_module(db_path, oname, payload)
                    if wres.get("success"):
                        imported[otype] += 1

        cfg_file = os.path.join(base_dir, "app_config.json")
        if os.path.exists(cfg_file):
            with open(cfg_file, "r", encoding="utf-8") as f:
                cfg_payload = f.read()
            wres = save_oa_config(db_path, cfg_payload, merge=False)
            if wres.get("success"):
                imported["Config"] = 1
    else:
        with _connect_db(db_path) as conn:
            for sub, ext, otype in (("forms", ".json", "Form"), ("reports", ".json", "Report"), ("modules", ".bas", "Module")):
                sub_dir = os.path.join(base_dir, sub)
                if not os.path.exists(sub_dir):
                    continue
                for fn in sorted(os.listdir(sub_dir)):
                    if fn.lower().endswith(ext):
                        oname = sanitize_oa_name(fn[:-len(ext)])
                        with open(os.path.join(sub_dir, fn), "r", encoding="utf-8", errors="replace") as f:
                            payload = f.read()
                        wres = _write_store_payload(conn, otype, oname, payload, create_snapshot=False)
                        if wres.get("success"):
                            imported[otype] += 1

            cfg_file = os.path.join(base_dir, "app_config.json")
            if os.path.exists(cfg_file):
                with open(cfg_file, "r", encoding="utf-8") as f:
                    cfg_payload = f.read()
                wres = _write_store_payload(conn, "Config", "app_config", cfg_payload, create_snapshot=False)
                if wres.get("success"):
                    imported["Config"] = 1

    total = sum(imported.values())
    return {
        "success": True,
        "imported": imported,
        "total_imported": total,
        "message": f"Migrated {total} object(s) from legacy .oa_app folder into {EMBEDDED_APP_TABLE}."
    }


# --- Phase 2: Intelligent Form and Report Generators ---

def generate_oa_form(
    db_path: str,
    form_name: str,
    record_source: str,
    columns_info: List[Dict[str, Any]],
    foreign_keys: Optional[List[Dict[str, Any]]] = None,
    form_type: str = "single",
    include_treeview: bool = False,
    treeview_config: Optional[Dict[str, Any]] = None,
    include_search: bool = False,
    include_crud_buttons: bool = True,
    bg_effect: str = "None",
    include_map_field: str = "",
    border_radius: int = 6
) -> Dict[str, Any]:
    """
    Intelligently construct a full OpenAccess Form (schema v3 / slice-9.0).
    Uses smart FK ComboBox display columns (0";2" hiding ID), TreeView Print bar,
    animated background presets, and CRUD buttons.
    """
    clean_name = sanitize_oa_name(form_name)
    def_view = {
        "single": "Single Form",
        "continuous": "Continuous Forms",
        "datasheet": "Datasheet",
        "split": "Split Form"
    }.get(str(form_type or "single").lower(), "Single Form")

    form_def = create_blank_form_def(clean_name, record_source)
    form_def["defaultView"] = def_view
    if bg_effect and bg_effect != "None":
        form_def["bgEffect"] = bg_effect

    controls: List[Dict[str, Any]] = []
    ctrl_seq = 1

    controls.append(make_form_control(
        ctrl_type="label",
        ctrl_id=f"c_{ctrl_seq}",
        name="lblFormTitle",
        section="header",
        left=12, top=12, width=360, height=36,
        extra={"caption": clean_name, "fontSize": 16, "fontWeight": "bold", "foreColor": "#A4373A"}
    ))
    ctrl_seq += 1

    cur_x = 12
    cur_y = 12

    fk_map: Dict[str, Dict[str, Any]] = {}
    if foreign_keys:
        for fk in foreign_keys:
            f_col = fk.get("foreign_field") or fk.get("foreign_column")
            p_tbl = fk.get("primary_table")
            p_col = fk.get("primary_field") or fk.get("primary_column") or "ID"
            p_disp = fk.get("display_column") or p_col
            if f_col and p_tbl:
                has_disp = p_disp.lower() != p_col.lower()
                fk_map[f_col.lower()] = {
                    "table": p_tbl,
                    "rowSource": f"SELECT [{p_col}], [{p_disp}] FROM [{p_tbl}]" if has_disp else p_tbl,
                    "bound": "1" if has_disp else p_col,
                    "display": p_disp,
                    "columnCount": 2 if has_disp else 1,
                    "columnWidths": '0";2"' if has_disp else '2"'
                }

    tvw_width = 252
    if include_treeview:
        cfg = treeview_config or {}
        tvw_source = cfg.get("rowSource") or record_source
        tvw_key = cfg.get("keyField") or (columns_info[0]["name"] if columns_info else "ID")
        tvw_parent = cfg.get("parentField") or "ParentID"
        tvw_display = cfg.get("displayField") or (columns_info[1]["name"] if len(columns_info) > 1 else tvw_key)
        tvw_code = cfg.get("codeField") or ""
        tvw_root = cfg.get("rootParentValue") or "0"
        tvw_search = "txtSearch" if include_search else cfg.get("searchControl", "")

        tvw_top = 12
        if include_search:
            controls.append(make_form_control(
                ctrl_type="textbox", ctrl_id=f"c_{ctrl_seq}", name="txtSearch",
                section="detail", left=12, top=12, width=tvw_width, height=26,
                extra={"controlTipText": "Filter tree nodes live...", "borderRadius": border_radius}
            ))
            ctrl_seq += 1
            tvw_top = 44

        controls.append(make_form_control(
            ctrl_type="treeview", ctrl_id=f"c_{ctrl_seq}", name="tvwMain",
            section="detail", left=12, top=tvw_top, width=tvw_width, height=348,
            extra={
                "rowSource": tvw_source,
                "keyField": tvw_key,
                "parentField": tvw_parent,
                "displayField": tvw_display,
                "codeField": tvw_code,
                "rootParentValue": tvw_root,
                "searchControl": tvw_search,
                "showPrintButton": cfg.get("showPrintButton", True),
                "printScope": cfg.get("printScope", "Expanded Nodes Only"),
                "printReportName": cfg.get("printReportName", ""),
                "onClick": "[Event Procedure]",
                "onDblClick": "[Event Procedure]"
            }
        ))
        ctrl_seq += 1
        cur_x = tvw_width + 24

    label_width = 120
    input_width = 204
    row_height = 28
    gap_y = 8

    field_y = cur_y
    for col in columns_info:
        c_name = col.get("name", "")
        c_type = str(col.get("type", "")).lower()
        is_bool = any(k in c_type for k in ("bool", "yesno", "bit"))
        is_auto = bool(col.get("is_autonumber", False))

        if is_bool:
            controls.append(make_form_control(
                ctrl_type="checkbox", ctrl_id=f"c_{ctrl_seq}", name=f"chk_{c_name}",
                section="detail", left=cur_x, top=field_y, width=label_width + input_width, height=row_height,
                extra={"caption": c_name, "controlSource": c_name}
            ))
            ctrl_seq += 1
        else:
            controls.append(make_form_control(
                ctrl_type="label", ctrl_id=f"c_{ctrl_seq}", name=f"lbl_{c_name}",
                section="detail", left=cur_x, top=field_y, width=label_width, height=row_height - 4,
                extra={"caption": c_name, "fontWeight": "bold", "textAlign": "left"}
            ))
            ctrl_seq += 1

            fk_info = fk_map.get(c_name.lower())
            if fk_info:
                controls.append(make_form_control(
                    ctrl_type="combobox", ctrl_id=f"c_{ctrl_seq}", name=f"cbo_{c_name}",
                    section="detail", left=cur_x + label_width + 8, top=field_y, width=input_width, height=row_height - 2,
                    extra={
                        "controlSource": c_name,
                        "rowSourceType": "Table/Query",
                        "rowSource": fk_info["rowSource"],
                        "boundColumn": fk_info["bound"],
                        "displayColumn": fk_info["display"],
                        "columnCount": fk_info["columnCount"],
                        "columnWidths": fk_info["columnWidths"],
                        "borderRadius": border_radius
                    }
                ))
            elif "date" in c_type or "time" in c_type:
                controls.append(make_form_control(
                    ctrl_type="datepicker", ctrl_id=f"c_{ctrl_seq}", name=f"dtp_{c_name}",
                    section="detail", left=cur_x + label_width + 8, top=field_y, width=input_width, height=row_height - 2,
                    extra={
                        "controlSource": c_name,
                        "format": "Short Date",
                        "showDatePicker": "For Dates",
                        "borderRadius": border_radius
                    }
                ))
            else:
                extra_props: Dict[str, Any] = {
                    "controlSource": c_name,
                    "locked": is_auto,
                    "enabled": not is_auto,
                    "borderRadius": border_radius
                }
                if "currency" in c_type:
                    extra_props["format"] = "Currency"

                controls.append(make_form_control(
                    ctrl_type="textbox", ctrl_id=f"c_{ctrl_seq}", name=f"txt_{c_name}",
                    section="detail", left=cur_x + label_width + 8, top=field_y, width=input_width, height=row_height - 2,
                    extra=extra_props
                ))
            ctrl_seq += 1

        field_y += row_height + gap_y

    content_right = cur_x + label_width + input_width + 36
    map_field = str(include_map_field or "").strip()
    if map_field:
        map_left = cur_x + label_width + input_width + 28
        map_w, map_h = 360, 260
        controls.append(make_form_control(
            ctrl_type="googlemap", ctrl_id=f"c_{ctrl_seq}", name="mapLocation",
            section="detail", left=map_left, top=12, width=map_w, height=map_h,
            extra={
                "controlSource": map_field,
                "sourceControl": f"txt_{map_field}",
                "mapZoom": 15,
                "mapType": "Roadmap",
                "mapShowToolbar": True,
                "mapDefaultLocation": "Amman, Jordan",
                "borderRadius": max(border_radius, 10)
            }
        ))
        ctrl_seq += 1
        content_right = max(content_right, map_left + map_w + 24)
        field_y = max(field_y, 12 + map_h + 12)

    form_def["sections"]["detail"]["height"] = max(360, field_y + 24)
    form_def["width"] = max(756, content_right)

    if include_crud_buttons:
        btn_x = 12
        for b_name, b_cap, b_action in (
            ("cmdSave", "Save Record", "Save Record"),
            ("cmdNew", "New Record", "New Record"),
            ("cmdDelete", "Delete Record", "Delete Record"),
            ("cmdRefresh", "Refresh", "Refresh"),
        ):
            controls.append(make_form_control(
                ctrl_type="button", ctrl_id=f"c_{ctrl_seq}", name=b_name,
                section="footer", left=btn_x, top=10, width=108, height=28,
                extra={"caption": b_cap, "fontWeight": "bold", "onClick": b_action, "borderRadius": border_radius}
            ))
            ctrl_seq += 1
            btn_x += 118

    form_def["controls"] = controls
    return form_def


def _compute_smart_report_col_widths(columns_info: List[Dict[str, Any]], usable_width: int) -> List[int]:
    """Compute proportional column widths so names/descriptions get wide space while IDs/Qty stay compact."""
    if not columns_info:
        return []
    weights: List[float] = []
    for col in columns_info:
        cname = str(col.get("name", "")).lower()
        ctype = str(col.get("type", "")).lower()
        if any(k in cname for k in ("desc", "notes", "address", "title", "detail")):
            w = 2.4
        elif any(k in cname for k in ("name", "customer", "product", "supplier", "item", "category")):
            w = 1.9
        elif any(k in ctype for k in ("char", "text", "memo", "str")):
            w = 1.5
        elif any(k in ctype for k in ("date", "time")):
            w = 1.25
        elif any(k in ctype for k in ("currency", "decimal", "double", "float", "money")) or any(k in cname for k in ("total", "price", "amount", "balance")):
            w = 1.2
        elif any(k in cname for k in ("qty", "count", "num")) or cname.endswith("id") or cname == "id":
            w = 0.85
        elif any(k in ctype for k in ("bool", "bit", "yesno")):
            w = 0.75
        else:
            w = 1.0
        w = max(w, min(2.2, len(cname) / 10.0))
        weights.append(w)

    total_w = sum(weights) or 1.0
    raw_widths = [max(56, int(usable_width * (w / total_w))) for w in weights]
    sum_px = sum(raw_widths)
    if sum_px > usable_width and usable_width > 0:
        ratio = usable_width / float(sum_px)
        raw_widths = [max(48, int(w * ratio)) for w in raw_widths]
    return raw_widths


def generate_oa_report(
    db_path: str,
    report_name: str,
    record_source: str,
    columns_info: List[Dict[str, Any]],
    report_type: str = "tabular",
    group_field: Optional[str] = None,
    aggregates: Optional[List[Dict[str, str]]] = None,
    page_size: str = "A4",
    orientation: str = "portrait",
    groups: Optional[List[Dict[str, Any]]] = None,
    right_to_left: bool = False,
    tree_mode: Optional[Dict[str, Any]] = None
) -> Dict[str, Any]:
    """
    Intelligently generate a 7-band OpenAccess Report definition conforming to schema v2 (slice-9.0).
    Supports standard Tabular/Grouped reports AND In-Memory Hierarchical Tree Reports (treeMode.enabled=True).
    """
    clean_name = sanitize_oa_name(report_name)
    report_def = create_blank_report_def(clean_name, record_source)
    is_land = str(orientation or "portrait").lower() == "landscape"
    page_width = 984 if is_land else 684
    usable_width = page_width - 24

    report_def["width"] = page_width
    report_def["paperSize"] = page_size
    report_def["orientation"] = "landscape" if is_land else "portrait"
    report_def["rightToLeft"] = bool(right_to_left)

    # Hierarchical In-Memory Tree Report Layout (Zero Temp Tables!)
    if isinstance(tree_mode, dict) and tree_mode.get("enabled"):
        tm = {**default_tree_mode(), **tree_mode, "enabled": True}
        col_names = [c["name"] for c in columns_info]
        if not tm["keyField"] and col_names:
            tm["keyField"] = col_names[0]
        if not tm["parentField"] and len(col_names) > 1:
            tm["parentField"] = next((n for n in col_names if re.search(r'parent|father|pid|اب', n, re.I)), col_names[1])
        if not tm["displayField"] and col_names:
            tm["displayField"] = pick_smart_display_column(columns_info, tm["keyField"])
        report_def["treeMode"] = tm
        report_def["sections"]["reportHeader"]["height"] = 64
        report_def["sections"]["pageHeader"]["height"] = 30
        report_def["sections"]["detail"]["height"] = 26
        report_def["sections"]["pageFooter"]["height"] = 28
        report_def["sections"]["reportFooter"]["height"] = 38

        align = "right" if right_to_left else "left"
        controls = [
            {"id": "rc_1", "type": "label", "name": "lblTreeTitle", "section": "reportHeader", "left": 12, "top": 8, "width": max(240, usable_width - 190), "height": 30, "caption": clean_name, "fontSize": 16, "fontWeight": "bold", "textAlign": align, "foreColor": "#A4373A", "backColor": "", "canGrow": False},
            {"id": "rc_2", "type": "textbox", "name": "txtTreeDepth", "section": "reportHeader", "left": 12, "top": 40, "width": 280, "height": 20, "caption": "", "controlSource": "=TreeDepthLabel", "runningSum": "none", "numberFormat": "general", "fontSize": 10, "fontWeight": "bold", "textAlign": align, "foreColor": "#475569", "backColor": "", "canGrow": False},
            {"id": "rc_3", "type": "textbox", "name": "txtTreeCount", "section": "reportHeader", "left": max(12, page_width - 180), "top": 16, "width": 168, "height": 24, "caption": "", "controlSource": "=Count(*)", "runningSum": "none", "numberFormat": "int", "fontSize": 11, "fontWeight": "bold", "textAlign": "right", "foreColor": "#A4373A", "backColor": "", "canGrow": False},
        ]
        seq = 4
        has_code = bool(tm.get("codeField") and tm["codeField"].lower() != tm["displayField"].lower())
        code_w = 108 if has_code else 0
        lvl_w = 60
        disp_w = max(220, usable_width - code_w - lvl_w - (16 if has_code else 8))
        cur_x = 12
        if has_code:
            controls.append({"id": f"rc_{seq}", "type": "label", "name": "lblHdr_Code", "section": "pageHeader", "left": cur_x, "top": 4, "width": code_w, "height": 22, "caption": tm["codeField"], "fontSize": 11, "fontWeight": "bold", "textAlign": align, "foreColor": "#1E293B", "backColor": "", "canGrow": False})
            seq += 1
            controls.append({"id": f"rc_{seq}", "type": "textbox", "name": "txtTreeCode", "section": "detail", "left": cur_x, "top": 2, "width": code_w, "height": 22, "caption": "", "controlSource": tm["codeField"], "runningSum": "none", "numberFormat": "general", "fontSize": 11, "fontWeight": "normal", "textAlign": align, "foreColor": "#475569", "backColor": "", "canGrow": False})
            seq += 1
            cur_x += code_w + 8

        controls.append({"id": f"rc_{seq}", "type": "label", "name": "lblHdr_TreeDisp", "section": "pageHeader", "left": cur_x, "top": 4, "width": disp_w, "height": 22, "caption": tm["displayField"] or "Node", "fontSize": 11, "fontWeight": "bold", "textAlign": align, "foreColor": "#1E293B", "backColor": "", "canGrow": False})
        seq += 1
        controls.append({"id": f"rc_{seq}", "type": "textbox", "name": "txtTreeDisplay", "section": "detail", "left": cur_x, "top": 2, "width": disp_w, "height": 22, "caption": "", "controlSource": tm["displayField"], "runningSum": "none", "numberFormat": "general", "fontSize": 11, "fontWeight": "normal", "textAlign": align, "foreColor": "#1E293B", "backColor": "", "canGrow": True})
        seq += 1
        cur_x += disp_w + 8

        controls.append({"id": f"rc_{seq}", "type": "label", "name": "lblHdr_Level", "section": "pageHeader", "left": cur_x, "top": 4, "width": lvl_w, "height": 22, "caption": "Level", "fontSize": 11, "fontWeight": "bold", "textAlign": "center", "foreColor": "#1E293B", "backColor": "", "canGrow": False})
        seq += 1
        controls.append({"id": f"rc_{seq}", "type": "textbox", "name": "txtTreeLevel", "section": "detail", "left": cur_x, "top": 2, "width": lvl_w, "height": 22, "caption": "", "controlSource": "=TreeLevel", "runningSum": "none", "numberFormat": "general", "fontSize": 10, "fontWeight": "normal", "textAlign": "center", "foreColor": "#64748B", "backColor": "", "canGrow": False})
        seq += 1

        controls.append({"id": f"rc_{seq}", "type": "textbox", "name": "txtPageOfPages", "section": "pageFooter", "left": page_width - 180, "top": 4, "width": 168, "height": 20, "caption": "", "controlSource": "=PageOfPages", "runningSum": "none", "numberFormat": "general", "fontSize": 10, "fontWeight": "normal", "textAlign": "right", "foreColor": "#64748B", "backColor": "", "canGrow": False})
        seq += 1
        controls.append({"id": f"rc_{seq}", "type": "label", "name": "lblTreeTotal", "section": "reportFooter", "left": 12, "top": 8, "width": 180, "height": 22, "caption": "Total Displayed Nodes:", "fontSize": 11, "fontWeight": "bold", "textAlign": align, "foreColor": "#1E293B", "backColor": "", "canGrow": False})
        seq += 1
        controls.append({"id": f"rc_{seq}", "type": "textbox", "name": "txtTreeGrandTotal", "section": "reportFooter", "left": 198, "top": 8, "width": 120, "height": 22, "caption": "", "controlSource": "=Count(*)", "runningSum": "none", "numberFormat": "int", "fontSize": 11, "fontWeight": "bold", "textAlign": "right", "foreColor": "#A4373A", "backColor": "", "canGrow": False})

        report_def["controls"] = controls
        return report_def

    # Standard Tabular / Grouped Report
    eff_group_field = str(group_field or "").strip()
    eff_groups: List[Dict[str, Any]] = []
    if isinstance(groups, list) and groups:
        for g in groups:
            if isinstance(g, dict) and g.get("field"):
                eff_groups.append(dict(g))
                if not eff_group_field and g.get("kind", "group") == "group":
                    eff_group_field = str(g["field"]).strip()
    elif eff_group_field:
        first_agg = aggregates[0] if (aggregates and isinstance(aggregates, list) and isinstance(aggregates[0], dict)) else {}
        eff_groups.append({
            "kind": "group",
            "field": eff_group_field,
            "sort": "ASC",
            "withHeader": True,
            "withFooter": True,
            "totalField": str(first_agg.get("field", "")),
            "totalFunc": str(first_agg.get("function", "Sum"))
        })

    detail_cols = list(columns_info)
    if eff_group_field and len(detail_cols) > 6:
        filtered_cols = [c for c in detail_cols if str(c.get("name", "")).lower() != eff_group_field.lower()]
        if filtered_cols:
            detail_cols = filtered_cols

    controls = []
    ctrl_seq = 1

    controls.append({
        "id": f"rc_{ctrl_seq}", "type": "label", "name": "lblTitle", "section": "reportHeader",
        "left": 12, "top": 12, "width": max(360, usable_width - 180), "height": 36,
        "caption": clean_name, "fontSize": 16, "fontWeight": "bold",
        "textAlign": "right" if right_to_left else "left", "foreColor": "#A4373A", "backColor": "", "canGrow": False
    })
    ctrl_seq += 1

    controls.append({
        "id": f"rc_{ctrl_seq}", "type": "textbox", "name": "txtRecordCount", "section": "reportHeader",
        "left": page_width - 168, "top": 18, "width": 156, "height": 24,
        "caption": "", "controlSource": "=Count(*)", "runningSum": "none", "numberFormat": "int",
        "fontSize": 11, "fontWeight": "bold", "textAlign": "left" if right_to_left else "right",
        "foreColor": "#64748B", "backColor": "", "canGrow": False
    })
    ctrl_seq += 1

    col_widths = _compute_smart_report_col_widths(detail_cols, usable_width)
    col_layout: Dict[str, Tuple[int, int, str]] = {}
    cur_x = 12

    for idx, col in enumerate(detail_cols):
        c_name = str(col.get("name", ""))
        c_type = str(col.get("type", "")).lower()
        c_w = col_widths[idx] if idx < len(col_widths) else 108

        is_curr = any(k in c_type for k in ("currency", "money")) or any(k in c_name.lower() for k in ("price", "amount", "total", "balance", "cost"))
        is_int = any(k in c_type for k in ("int", "long", "short", "byte", "counter"))
        is_float = any(k in c_type for k in ("double", "single", "float", "decimal", "numeric"))
        is_num = is_curr or is_int or is_float
        is_text = not is_num and not any(k in c_type for k in ("date", "time", "bool", "bit", "yesno"))

        if is_curr:
            num_fmt = "currency"
        elif is_float:
            num_fmt = "fixed2"
        elif is_int and not c_name.lower().endswith("id"):
            num_fmt = "int"
        else:
            num_fmt = "general"

        align = "right" if is_num else ("right" if right_to_left else "left")

        controls.append({
            "id": f"rc_{ctrl_seq}", "type": "label", "name": f"lblHdr_{c_name}", "section": "pageHeader",
            "left": cur_x, "top": 6, "width": max(36, c_w - 6), "height": 24,
            "caption": c_name, "fontSize": 11, "fontWeight": "bold", "textAlign": align,
            "foreColor": "#1E293B", "backColor": "", "canGrow": False
        })
        ctrl_seq += 1

        controls.append({
            "id": f"rc_{ctrl_seq}", "type": "textbox", "name": f"txt_{c_name}", "section": "detail",
            "left": cur_x, "top": 6, "width": max(36, c_w - 6), "height": 24,
            "caption": "", "controlSource": c_name, "runningSum": "none", "numberFormat": num_fmt,
            "fontSize": 11, "fontWeight": "normal", "textAlign": align,
            "foreColor": "#1E293B", "backColor": "", "canGrow": is_text
        })
        ctrl_seq += 1

        col_layout[c_name.lower()] = (cur_x, max(36, c_w - 6), num_fmt)
        cur_x += c_w

    if eff_groups:
        report_def["groups"] = eff_groups
    if eff_group_field:
        report_def["sections"]["groupHeader"]["visible"] = True
        report_def["sections"]["groupHeader"]["height"] = 36
        report_def["sections"]["groupFooter"]["visible"] = True
        report_def["sections"]["groupFooter"]["height"] = 36

        controls.append({
            "id": f"rc_{ctrl_seq}", "type": "label", "name": f"lblGrp_{eff_group_field}", "section": "groupHeader",
            "left": 12, "top": 6, "width": 132, "height": 24, "caption": f"{eff_group_field}:",
            "fontSize": 12, "fontWeight": "bold", "textAlign": "right" if right_to_left else "left",
            "foreColor": "#A4373A", "backColor": "", "canGrow": False
        })
        ctrl_seq += 1

        controls.append({
            "id": f"rc_{ctrl_seq}", "type": "textbox", "name": f"txtGrp_{eff_group_field}", "section": "groupHeader",
            "left": 148, "top": 6, "width": max(240, usable_width - 160), "height": 24,
            "caption": "", "controlSource": eff_group_field, "runningSum": "none", "numberFormat": "general",
            "fontSize": 12, "fontWeight": "bold", "textAlign": "right" if right_to_left else "left",
            "foreColor": "#0F172A", "backColor": "", "canGrow": True
        })
        ctrl_seq += 1

        controls.append({
            "id": f"rc_{ctrl_seq}", "type": "label", "name": "lblGrpSubtotal", "section": "groupFooter",
            "left": 12, "top": 6, "width": 168, "height": 24, "caption": f"{eff_group_field} Subtotal:",
            "fontSize": 11, "fontWeight": "bold", "textAlign": "right" if right_to_left else "left",
            "foreColor": "#334155", "backColor": "", "canGrow": False
        })
        ctrl_seq += 1

        if aggregates:
            fallback_x = 192
            for agg in aggregates:
                fld = str(agg.get("field", "")).strip()
                func = str(agg.get("function", "Sum")).strip() or "Sum"
                if not fld:
                    continue
                if fld.lower() in col_layout:
                    ax, aw, afmt = col_layout[fld.lower()]
                else:
                    ax, aw, afmt = fallback_x, 144, ("currency" if "sum" in func.lower() else "general")
                    fallback_x += 156
                if func.lower() == "count":
                    afmt = "int"
                controls.append({
                    "id": f"rc_{ctrl_seq}", "type": "textbox", "name": f"txtGrp{func}_{fld}", "section": "groupFooter",
                    "left": ax, "top": 6, "width": max(72, aw), "height": 24,
                    "caption": "", "controlSource": f"={func}([{fld}])", "runningSum": "none", "numberFormat": afmt,
                    "fontSize": 11, "fontWeight": "bold", "textAlign": "right", "foreColor": "#0F172A", "backColor": "", "canGrow": False
                })
                ctrl_seq += 1
        else:
            controls.append({
                "id": f"rc_{ctrl_seq}", "type": "textbox", "name": "txtGrpCount", "section": "groupFooter",
                "left": 192, "top": 6, "width": 120, "height": 24,
                "caption": "", "controlSource": "=Count(*)", "runningSum": "none", "numberFormat": "int",
                "fontSize": 11, "fontWeight": "bold", "textAlign": "right", "foreColor": "#0F172A", "backColor": "", "canGrow": False
            })
            ctrl_seq += 1

    if aggregates:
        controls.append({
            "id": f"rc_{ctrl_seq}", "type": "label", "name": "lblGrandTotal", "section": "reportFooter",
            "left": 12, "top": 12, "width": 168, "height": 24, "caption": "Grand Total:",
            "fontSize": 12, "fontWeight": "bold", "textAlign": "right" if right_to_left else "left",
            "foreColor": "#A4373A", "backColor": "", "canGrow": False
        })
        ctrl_seq += 1

        fallback_x = 192
        for agg in aggregates:
            fld = str(agg.get("field", "")).strip()
            func = str(agg.get("function", "Sum")).strip() or "Sum"
            if not fld:
                continue
            if fld.lower() in col_layout:
                ax, aw, afmt = col_layout[fld.lower()]
            else:
                ax, aw, afmt = fallback_x, 144, ("currency" if "sum" in func.lower() else "general")
                fallback_x += 156
            if func.lower() == "count":
                afmt = "int"
            controls.append({
                "id": f"rc_{ctrl_seq}", "type": "textbox", "name": f"txtTotal_{fld}", "section": "reportFooter",
                "left": ax, "top": 12, "width": max(72, aw), "height": 24,
                "caption": "", "controlSource": f"={func}([{fld}])", "runningSum": "none", "numberFormat": afmt,
                "fontSize": 12, "fontWeight": "bold", "textAlign": "right", "foreColor": "#A4373A", "backColor": "", "canGrow": False
            })
            ctrl_seq += 1

    controls.append({
        "id": f"rc_{ctrl_seq}", "type": "line", "name": "lnFooterSep", "section": "pageFooter",
        "left": 12, "top": 4, "width": usable_width, "height": 2, "borderColor": "#CBD5E1", "borderWidth": 1
    })
    ctrl_seq += 1

    controls.append({
        "id": f"rc_{ctrl_seq}", "type": "textbox", "name": "txtPageOfPages", "section": "pageFooter",
        "left": page_width - 180, "top": 10, "width": 168, "height": 20,
        "caption": "", "controlSource": "=PageOfPages", "runningSum": "none", "numberFormat": "general",
        "fontSize": 10, "fontWeight": "normal", "textAlign": "right", "foreColor": "#64748B", "backColor": "", "canGrow": False
    })

    report_def["controls"] = controls
    return report_def


# --- Phase 3: Migration Bridge (Access Form / Report -> OpenAccess) ---

def decode_access_text(raw_bytes: bytes) -> str:
    """Auto-detect encoding for files created by MS Access Application.SaveAsText."""
    if raw_bytes.startswith(b'\xff\xfe'):
        return raw_bytes.decode('utf-16')
    elif raw_bytes.startswith(b'\xfe\xff'):
        return raw_bytes.decode('utf-16-be')
    elif raw_bytes.startswith(b'\xef\xbb\xbf'):
        return raw_bytes.decode('utf-8-sig')
    try:
        return raw_bytes.decode('utf-16')
    except Exception:
        return raw_bytes.decode('utf-8', errors='replace')


_ACCESS_CONTROL_TYPES = {
    "CommandButton", "TextBox", "ListBox", "ComboBox", "CheckBox",
    "OptionButton", "OptionGroup", "ToggleButton", "Subform",
    "CustomControl", "Label", "Line", "Rectangle", "Image",
    "BoundObjectFrame", "UnboundObjectFrame", "TabCtl", "PageBreak"
}

_SECTION_NAME_MAP = {
    "formheader": "header",
    "pageheadersection": "pageHeader",
    "detail": "detail",
    "pagefootersection": "pageFooter",
    "formfooter": "footer",
    "reportheader": "reportHeader",
    "reportfooter": "reportFooter",
    "groupheader0": "groupHeader",
    "groupfooter1": "groupFooter",
}


def _parse_access_saveastext_blocks(form_body: str) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
    """Stack-aware parser for MS Access SaveAsText control blocks AND GroupLevel blocks."""
    lines = form_body.splitlines()
    stack: List[Dict[str, Any]] = []
    controls_raw: List[Dict[str, Any]] = []
    group_levels_raw: List[Dict[str, Any]] = []
    current_section = "detail"
    in_sections = False

    begin_re = re.compile(r'^\s*Begin(?:\s+([A-Za-z0-9_]+))?\s*$', re.IGNORECASE)
    end_re = re.compile(r'^\s*End\s*$', re.IGNORECASE)
    prop_re = re.compile(r'^\s*([A-Za-z0-9_]+)\s*=\s*(.*)$')
    binary_begin_re = re.compile(r'^\s*([A-Za-z0-9_]+)\s*=\s*Begin\s*$', re.IGNORECASE)

    in_binary = False
    binary_depth = 0

    for ln in lines:
        if in_binary:
            if begin_re.match(ln) or binary_begin_re.match(ln):
                binary_depth += 1
            elif end_re.match(ln):
                binary_depth -= 1
                if binary_depth <= 0:
                    in_binary = False
            continue

        if binary_begin_re.match(ln):
            in_binary = True
            binary_depth = 1
            continue

        bm = begin_re.match(ln)
        if bm:
            btype = bm.group(1) or ""
            if btype.lower() == "section":
                in_sections = True
            frame = {
                "type": btype,
                "props": {},
                "section": current_section,
                "is_control": in_sections and (btype in _ACCESS_CONTROL_TYPES)
            }
            stack.append(frame)
            continue

        if end_re.match(ln):
            if stack:
                finished = stack.pop()
                bt_low = finished["type"].lower()
                if bt_low == "section":
                    current_section = "detail"
                elif bt_low == "grouplevel":
                    group_levels_raw.append(finished["props"])
                elif finished["is_control"]:
                    controls_raw.append(finished)
            continue

        pm = prop_re.match(ln)
        if pm and stack:
            key = pm.group(1)
            val = pm.group(2).strip()
            if val.startswith('"') and val.endswith('"') and len(val) >= 2:
                val = val[1:-1].replace('""', '"')
            top = stack[-1]
            top["props"][key] = val
            if top["type"].lower() == "section" and key.lower() == "name":
                sec_mapped = _SECTION_NAME_MAP.get(val.lower(), "detail")
                current_section = sec_mapped
                top["section"] = sec_mapped

    return controls_raw, group_levels_raw


def _extract_code_behind(raw_text: str) -> Tuple[str, str]:
    """Split SaveAsText body from CodeBehindForm or CodeBehindReport."""
    for marker in ("CodeBehindForm", "CodeBehindReport"):
        if marker in raw_text:
            body, code_part = raw_text.split(marker, 1)
            vba_lines = [ln for ln in code_part.strip().splitlines() if not ln.strip().startswith("Attribute VB_")]
            return body, "\n".join(vba_lines).strip()
    return raw_text, ""


def parse_msaccess_form_text(form_text: str, source_columns: Optional[List[str]] = None) -> Dict[str, Any]:
    """Parse MS Access SaveAsText output into OpenAccess controls, sections, and VBA (zero hardcoded tables)."""
    rec_source_match = re.search(r'^\s*RecordSource\s*=\s*"([^"]+)"', form_text, re.MULTILINE)
    rec_source = rec_source_match.group(1) if rec_source_match else ""

    caption_match = re.search(r'^\s*Caption\s*=\s*"([^"]+)"', form_text, re.MULTILINE)
    caption = caption_match.group(1) if caption_match else ""

    form_body, vba_code = _extract_code_behind(form_text)
    raw_blocks, group_levels = _parse_access_saveastext_blocks(form_body)

    # Dynamic tree column inference from source_columns (no hardcoded table/column names!)
    col_names = list(source_columns or [])
    def _guess_col(rx: str, exclude: List[str], fallback: str = "") -> str:
        ex = {x.lower() for x in exclude if x}
        for cn in col_names:
            if cn.lower() not in ex and re.search(rx, cn, re.IGNORECASE):
                return cn
        return fallback

    inferred_key = _guess_col(r'^(?:ref_id|id|node_id|pk)$|(?:^|_)(?:id|key)$', [], col_names[0] if col_names else "")
    inferred_parent = _guess_col(r'parent|father|pid|up_?id|اب', [inferred_key], "")
    inferred_disp = _guess_col(r'name|title|desc|label|caption|اسم', [inferred_key, inferred_parent], "")
    inferred_code = _guess_col(r'code|accid|no|num', [inferred_key, inferred_parent, inferred_disp], "")

    controls = []
    ctrl_seq = 1

    for blk in raw_blocks:
        raw_type = blk["type"]
        props = blk["props"]
        sec = blk.get("section", "detail")
        ctrl_name = str(props.get("Name", "")).strip()
        if not ctrl_name or ("Left" not in props and "Top" not in props):
            continue

        def _twips(k: str, default_px: int, min_px: int = 0) -> int:
            try:
                return max(min_px, int(int(props.get(k, default_px * 15)) / 15))
            except Exception:
                return default_px

        left_px = _twips("Left", 12, 0)
        top_px = _twips("Top", 12, 0)
        w_px = _twips("Width", 144, 16)
        h_px = _twips("Height", 24, 12)

        ctrl_src = str(props.get("ControlSource", ""))
        row_src = str(props.get("RowSource", ""))
        row_src_type = "Value List" if str(props.get("RowSourceType", "")).lower() == "value list" else "Table/Query"
        ctrl_cap = str(props.get("Caption", ""))
        t_lower = raw_type.lower()

        is_tree = False
        if t_lower in ("listbox", "customcontrol"):
            if (
                "tree" in ctrl_name.lower()
                or "temptreedisplay" in row_src.lower()
                or "mscomctl" in str(props.get("Class", "")).lower()
                or "treectrl" in str(props.get("Class", "")).lower()
            ):
                is_tree = True

        if is_tree:
            oa_type = "treeview"
            extra = {
                "rowSource": rec_source if rec_source and "temptree" not in rec_source.lower() else "",
                "keyField": inferred_key,
                "parentField": inferred_parent,
                "displayField": inferred_disp,
                "codeField": inferred_code,
                "rootParentValue": "0",
                "showPrintButton": True,
                "printScope": "Expanded Nodes Only",
                "onClick": "",
                "onDblClick": ""
            }
        elif t_lower == "textbox":
            oa_type = "textbox"
            extra = {"controlSource": ctrl_src}
        elif t_lower == "label":
            oa_type = "label"
            extra = {"caption": ctrl_cap or ctrl_name}
        elif t_lower == "commandbutton":
            oa_type = "button"
            extra = {"caption": ctrl_cap or ctrl_name, "onClick": "[Event Procedure]" if props.get("OnClick") else ""}
        elif t_lower == "combobox":
            oa_type = "combobox"
            extra = {
                "controlSource": ctrl_src,
                "rowSourceType": row_src_type,
                "rowSource": row_src,
                "boundColumn": str(props.get("BoundColumn", "1")),
                "columnCount": int(props.get("ColumnCount", 2)) if str(props.get("ColumnCount", "")).isdigit() else 2,
                "columnWidths": str(props.get("ColumnWidths", ""))
            }
        elif t_lower == "listbox":
            oa_type = "listbox"
            extra = {
                "controlSource": ctrl_src,
                "rowSourceType": row_src_type,
                "rowSource": row_src,
                "boundColumn": str(props.get("BoundColumn", "")),
                "columnCount": int(props.get("ColumnCount", 1)) if str(props.get("ColumnCount", "")).isdigit() else 1,
                "columnWidths": str(props.get("ColumnWidths", ""))
            }
        elif t_lower == "checkbox":
            oa_type = "checkbox"
            extra = {"controlSource": ctrl_src, "caption": ctrl_cap or ctrl_name}
        elif t_lower == "togglebutton":
            oa_type = "toggle"
            extra = {"controlSource": ctrl_src, "caption": ctrl_cap or ctrl_name}
        elif t_lower == "optionbutton":
            oa_type = "optionbutton"
            extra = {"controlSource": ctrl_src, "caption": ctrl_cap or ctrl_name}
        elif t_lower == "optiongroup":
            oa_type = "optiongroup"
            extra = {"controlSource": ctrl_src, "caption": ctrl_cap or ctrl_name}
        elif t_lower == "subform":
            oa_type = "subform"
            extra = {
                "caption": ctrl_name,
                "sourceObject": re.sub(r'^Form\.', '', str(props.get("SourceObject", ""))),
                "linkMasterFields": str(props.get("LinkMasterFields", "")),
                "linkChildFields": str(props.get("LinkChildFields", ""))
            }
        elif t_lower == "image":
            if "qr" in ctrl_name.lower() or "qr" in ctrl_cap.lower():
                oa_type = "qrcode"
                extra = {"controlSource": ctrl_src, "ecLevel": "L"}
            else:
                oa_type = "image"
                extra = {"caption": ctrl_cap or ctrl_name, "picture": ""}
        elif t_lower == "line":
            oa_type = "line"
            extra = {}
        elif t_lower == "rectangle":
            oa_type = "rectangle"
            extra = {}
        else:
            oa_type = "custom"
            extra = {"caption": ctrl_name}

        controls.append(make_form_control(
            ctrl_type=oa_type, ctrl_id=f"c_{ctrl_seq}", name=ctrl_name,
            section=sec, left=left_px, top=top_px, width=w_px, height=h_px, extra=extra
        ))
        ctrl_seq += 1

    # Convert MS Access GroupLevel blocks into OpenAccess Report groups[]
    parsed_groups = []
    for gl in group_levels:
        expr = str(gl.get("ControlSource", "") or "").strip()
        if not expr:
            continue
        has_hdr = str(gl.get("GroupHeader", "0")) in ("-1", "1", "True", "true")
        has_ftr = str(gl.get("GroupFooter", "0")) in ("-1", "1", "True", "true")
        sort_dir = "DESC" if str(gl.get("SortOrder", "0")) in ("-1", "1", "True", "true") else "ASC"
        parsed_groups.append({
            "kind": "group" if (has_hdr or has_ftr) else "sort",
            "field": expr.strip("[]"),
            "sort": sort_dir,
            "withHeader": has_hdr,
            "withFooter": has_ftr,
            "totalField": "",
            "totalFunc": "Sum"
        })

    return {
        "recordSource": rec_source,
        "caption": caption,
        "controls": controls,
        "groups": parsed_groups,
        "vba_code": vba_code
    }


def parse_msaccess_report_text(report_text: str) -> Dict[str, Any]:
    """Parse MS Access SaveAsText report output including GroupLevels and CodeBehindReport."""
    parsed = parse_msaccess_form_text(report_text)
    # Normalize control dicts to report schema v2 keys
    rep_controls = []
    for idx, c in enumerate(parsed.get("controls", []), 1):
        ctype = c.get("type", "textbox")
        if ctype not in ("label", "textbox", "line", "image", "qrcode"):
            ctype = "textbox" if c.get("controlSource") else "label"
        rep_controls.append({
            "id": f"rc_{idx}",
            "type": ctype,
            "name": c.get("name", f"rctl_{idx}"),
            "section": c.get("section", "detail"),
            "left": c.get("left", 12),
            "top": c.get("top", 6),
            "width": c.get("width", 144),
            "height": c.get("height", 24),
            "caption": c.get("caption", ""),
            "controlSource": c.get("controlSource", ""),
            "runningSum": "none",
            "numberFormat": "general",
            "ecLevel": c.get("ecLevel", "L"),
            "picture": c.get("picture", ""),
            "sizeMode": "contain",
            "canGrow": False,
            "fontSize": c.get("fontSize", 11),
            "fontWeight": c.get("fontWeight", "normal"),
            "textAlign": c.get("textAlign", "auto"),
            "foreColor": c.get("foreColor", "#1E293B"),
            "backColor": c.get("backColor", ""),
            "onFormat": "",
            "onClick": ""
        })
    parsed["controls"] = rep_controls
    return parsed


# --- TreeView Sanitization & Native QR / Tree Migration Helpers ---

_TREE_NOISE_PROC_PATTERNS = [
    r'^(?:ToggleNodeExpansion|LoadAccountsTree|BuildTree|PopulateTree|RefreshTree|InitTree|ExpandAll|CollapseAll|RenderTree|DrawTree|FillTree|GetTreeData|AddTreeNode|SortTree)',
    r'(?:Tree|Node|Hierarchy|TempTree)(?:Build|Load|Populate|Refresh|Expand|Collapse|Draw|Render|Clear|Sync)'
]

_TREE_NOISE_BODY_MARKERS = [
    'temptreedisplay', 'toggleexpansion', 'togglenodeexpansion', 'loadaccountstree', 'lsttree', 'treedata'
]

_CRUD_COMPANION_KEYWORDS = [
    'add', 'new', 'insert', 'edit', 'update', 'save', 'delete', 'del',
    'afterupdate', 'beforeupdate', 'validate', 'check', 'calc', 'balance',
    'filter', 'search', 'find', 'print', 'report'
]


def _extract_vba_procedures_with_spans(vba_code: str) -> List[Dict[str, Any]]:
    if not vba_code or not vba_code.strip():
        return []
    lines = vba_code.splitlines()
    procs: List[Dict[str, Any]] = []
    cur_name: Optional[str] = None
    cur_kind: Optional[str] = None
    cur_lines: List[str] = []
    header_lines: List[str] = []

    proc_start_re = re.compile(
        r'^\s*(?:Public\s+|Private\s+|Friend\s+)?(?:Static\s+)?(Sub|Function|Property\s+(?:Get|Let|Set))\s+([A-Za-z_][A-Za-z0-9_]*)\b',
        re.IGNORECASE
    )

    for ln in lines:
        if cur_name is None:
            m = proc_start_re.match(ln)
            if m:
                cur_kind = m.group(1)
                cur_name = m.group(2)
                cur_lines = [ln]
            else:
                header_lines.append(ln)
        else:
            cur_lines.append(ln)
            base_kind = (cur_kind or "Sub").split()[0]
            end_re = re.compile(rf'^\s*End\s+{re.escape(base_kind)}\b', re.IGNORECASE)
            if end_re.match(ln):
                procs.append({"name": cur_name, "kind": cur_kind, "lines": cur_lines, "header_lines": header_lines})
                header_lines = []
                cur_name = None
                cur_kind = None
                cur_lines = []

    if cur_name is not None:
        procs.append({"name": cur_name, "kind": cur_kind, "lines": cur_lines, "header_lines": header_lines})
    return procs


def filter_vba_for_native_tree(vba_code: str, tree_control_names: Optional[List[str]] = None) -> Dict[str, Any]:
    """Strip legacy TempTreeDisplay VBA while keeping companion CRUD procedures."""
    if not vba_code or not vba_code.strip():
        return {"code": "", "kept_procedures": [], "removed_procedures": []}

    tree_names_low = {n.strip().lower() for n in (tree_control_names or []) if n and n.strip()}
    procs = _extract_vba_procedures_with_spans(vba_code)
    if not procs:
        return {"code": vba_code.strip(), "kept_procedures": [], "removed_procedures": []}

    kept_chunks: List[str] = []
    kept_names: List[str] = []
    removed_names: List[str] = []

    for idx, p in enumerate(procs):
        pname = p["name"]
        plow = pname.lower()
        body_low = "\n".join(p["lines"]).lower()

        is_tree_proc = any(re.match(pat, pname, re.IGNORECASE) for pat in _TREE_NOISE_PROC_PATTERNS)
        if not is_tree_proc and any(marker in body_low for marker in _TREE_NOISE_BODY_MARKERS):
            is_tree_proc = True
        if not is_tree_proc and tree_names_low:
            for tname in tree_names_low:
                if plow in (f"{tname}_click", f"{tname}_dblclick", f"{tname}_nodeclick"):
                    is_tree_proc = True
                    break

        is_companion_crud = any(kw in plow for kw in _CRUD_COMPANION_KEYWORDS)
        if is_tree_proc and not is_companion_crud:
            removed_names.append(pname)
            continue

        cleaned_proc_lines = [ln for ln in p["lines"] if "temptreedisplay" not in ln.lower() and "rstemp" not in ln.lower()]
        chunk_parts: List[str] = []
        if idx == 0 and p["header_lines"]:
            chunk_parts.extend(p["header_lines"])
        chunk_parts.extend(cleaned_proc_lines)
        kept_chunks.append("\n".join(chunk_parts).strip())
        kept_names.append(pname)

    return {
        "code": "\n\n".join(c for c in kept_chunks if c).strip(),
        "kept_procedures": kept_names,
        "removed_procedures": removed_names
    }


def parse_msaccess_form_text_v2(form_text: str, source_columns: Optional[List[str]] = None) -> Dict[str, Any]:
    """Enhanced SaveAsText form parser with native TreeView, QR Code & clean VBA extraction."""
    base = parse_msaccess_form_text(form_text, source_columns=source_columns)
    controls = base.get("controls", [])
    raw_vba = base.get("vba_code", "")

    search_textbox_name = ""
    for ctrl in controls:
        if ctrl.get("type") == "textbox" and "search" in str(ctrl.get("name", "")).lower():
            search_textbox_name = ctrl["name"]
            break

    has_tree = False
    tree_names: List[str] = []
    for ctrl in controls:
        if ctrl.get("type") == "treeview":
            has_tree = True
            if ctrl.get("name"):
                tree_names.append(ctrl["name"])
            if search_textbox_name and not ctrl.get("searchControl"):
                ctrl["searchControl"] = search_textbox_name

    filtered = filter_vba_for_native_tree(raw_vba, tree_names) if has_tree else {
        "code": raw_vba, "kept_procedures": [], "removed_procedures": []
    }

    base["controls"] = controls
    base["has_tree"] = has_tree
    base["tree_control_names"] = tree_names
    base["vba_code"] = filtered["code"]
    base["kept_procedures"] = filtered["kept_procedures"]
    base["removed_tree_procedures"] = filtered["removed_procedures"]
    return base


# --- Phase 4: Professional Native OpenAccess Studio Builders, Patchers & Validators ---

_EVENT_NAME_MAP = {
    "on click": ("onClick", "Click"), "onclick": ("onClick", "Click"), "click": ("onClick", "Click"),
    "on dbl click": ("onDblClick", "DblClick"), "ondblclick": ("onDblClick", "DblClick"), "dblclick": ("onDblClick", "DblClick"),
    "before update": ("beforeUpdate", "BeforeUpdate"), "beforeupdate": ("beforeUpdate", "BeforeUpdate"),
    "after update": ("afterUpdate", "AfterUpdate"), "afterupdate": ("afterUpdate", "AfterUpdate"),
    "on change": ("onChange", "Change"), "onchange": ("onChange", "Change"), "change": ("onChange", "Change"),
    "on load": ("onLoad", "Load"), "onload": ("onLoad", "Load"), "load": ("onLoad", "Load"),
    "on open": ("onOpen", "Open"), "onopen": ("onOpen", "Open"), "open": ("onOpen", "Open"),
    "on current": ("onCurrent", "Current"), "oncurrent": ("onCurrent", "Current"), "current": ("onCurrent", "Current"),
    "on format": ("onFormat", "Format"), "onformat": ("onFormat", "Format"), "format": ("onFormat", "Format"),
    "on close": ("onClose", "Close"), "onclose": ("onClose", "Close"),
    "on timer": ("onTimer", "Timer"), "ontimer": ("onTimer", "Timer"),
    "on got focus": ("onGotFocus", "GotFocus"), "ongotfocus": ("onGotFocus", "GotFocus"),
    "on lost focus": ("onLostFocus", "LostFocus"), "onlostfocus": ("onLostFocus", "LostFocus"),
}


def _snap12(val: int) -> int:
    return max(0, int(round(val / 12.0) * 12))


def create_form_from_spec(
    db_path: str,
    form_name: str,
    spec: Dict[str, Any],
    columns_info: Optional[List[Dict[str, Any]]] = None,
    foreign_keys: Optional[List[Dict[str, Any]]] = None
) -> Dict[str, Any]:
    """Build and save a complete OpenAccess Form (schema v3 / slice-9.0) into OA_SysAppStore."""
    clean_name = sanitize_oa_name(form_name)
    record_source = str(spec.get("recordSource", "") or "")

    if spec.get("auto_fields") and record_source and columns_info:
        form_def = generate_oa_form(
            db_path=db_path, form_name=clean_name, record_source=record_source,
            columns_info=columns_info, foreign_keys=foreign_keys,
            form_type=str(spec.get("form_type", "single")),
            include_treeview=bool(spec.get("include_treeview", False)),
            treeview_config=spec.get("treeview_config"),
            include_search=bool(spec.get("include_search", False)),
            include_crud_buttons=bool(spec.get("include_crud_buttons", True)),
            bg_effect=str(spec.get("bgEffect", "None")),
            include_map_field=str(spec.get("include_map_field", "") or ""),
            border_radius=int(spec.get("border_radius", 6))
        )
    else:
        form_def = create_blank_form_def(clean_name, record_source)

    for k in (
        "caption", "defaultView", "rightToLeft", "width", "maximizeOnOpen",
        "bgEffect", "bgOpacity", "bgSpeed", "bgTarget",
        "filter", "filterOn", "orderBy", "orderByOn",
        "allowFilters", "allowEdits", "allowAdditions", "allowDeletions", "dataEntry",
        "recordSelectors", "navigationButtons", "dividingLines", "timerInterval",
        "onOpen", "onLoad", "onCurrent", "beforeUpdate", "afterUpdate", "onClose", "onTimer"
    ):
        if k in spec:
            form_def[k] = spec[k]

    collected_raw_controls: List[Dict[str, Any]] = []
    _sec_alias_map = {
        "formheader": "header", "header": "header",
        "pageheader": "pageHeader",
        "detail": "detail", "body": "detail",
        "pagefooter": "pageFooter",
        "formfooter": "footer", "footer": "footer",
    }
    if isinstance(spec.get("sections"), dict):
        for sec_k, sec_v in spec["sections"].items():
            norm_sec = _sec_alias_map.get(str(sec_k).lower(), sec_k)
            if norm_sec in form_def["sections"] and isinstance(sec_v, dict):
                sec_clean = {k: v for k, v in sec_v.items() if k != "controls"}
                form_def["sections"][norm_sec].update(sec_clean)
                if isinstance(sec_v.get("controls"), list):
                    for nc in sec_v["controls"]:
                        if isinstance(nc, dict):
                            nc_copy = dict(nc)
                            nc_copy.setdefault("section", norm_sec)
                            collected_raw_controls.append(nc_copy)

    # Also collect controls nested directly under top-level section keys (e.g. spec["formHeader"]["controls"])
    for top_k, norm_sec in _sec_alias_map.items():
        for raw_key in (top_k, norm_sec):
            sec_obj = spec.get(raw_key)
            if isinstance(sec_obj, dict):
                sec_clean = {k: v for k, v in sec_obj.items() if k != "controls"}
                if sec_clean and norm_sec in form_def["sections"]:
                    form_def["sections"][norm_sec].update(sec_clean)
                if isinstance(sec_obj.get("controls"), list):
                    for nc in sec_obj["controls"]:
                        if isinstance(nc, dict):
                            nc_copy = dict(nc)
                            nc_copy.setdefault("section", norm_sec)
                            collected_raw_controls.append(nc_copy)

    if isinstance(spec.get("controls"), list):
        collected_raw_controls.extend([c for c in spec["controls"] if isinstance(c, dict)])

    controls = list(form_def.get("controls", []))
    next_seq = len(controls) + 1
    auto_y = max([c.get("top", 0) + c.get("height", 24) + 12 for c in controls if c.get("section") == "detail"] + [12])

    _type_alias_map = {
        "commandbutton": "button", "command": "button", "cmd": "button", "btn": "button",
        "text": "textbox", "input": "textbox", "txt": "textbox",
        "lbl": "label", "combo": "combobox", "cbo": "combobox",
        "check": "checkbox", "chk": "checkbox", "list": "listbox", "lst": "listbox",
        "tree": "treeview", "rect": "rectangle", "box": "rectangle",
        "date": "datepicker", "dtp": "datepicker", "calendar": "datepicker",
        "map": "googlemap", "gmap": "googlemap", "google_map": "googlemap", "googlemaps": "googlemap",
    }

    for raw_c in collected_raw_controls:
        if not isinstance(raw_c, dict):
            continue
        raw_t = str(raw_c.get("type", "textbox")).lower().strip()
        c_type = _type_alias_map.get(raw_t, raw_t)
        raw_sec = str(raw_c.get("section", "detail"))
        c_sec = _sec_alias_map.get(raw_sec.lower(), raw_sec)
        c_name = str(raw_c.get("name") or f"ctl_{next_seq}")
        default_w = (
            360 if c_type == "googlemap" else
            144 if c_type == "qrcode" else
            240 if c_type == "treeview" else
            480 if c_type == "subform" else
            180
        )
        default_h = (
            240 if c_type == "googlemap" else
            144 if c_type == "qrcode" else
            260 if c_type == "treeview" else
            180 if c_type == "subform" else
            26 if c_type == "datepicker" else
            24
        )

        c_left = int(raw_c["left"]) if "left" in raw_c else (int(raw_c["x"]) if "x" in raw_c else 12)
        c_top = int(raw_c["top"]) if "top" in raw_c else (int(raw_c["y"]) if "y" in raw_c else (auto_y if c_sec == "detail" else 12))
        c_w = int(raw_c.get("width", raw_c.get("w", default_w)))
        c_h = int(raw_c.get("height", raw_c.get("h", default_h)))

        extra = {k: v for k, v in raw_c.items() if k not in ("type", "id", "name", "section", "left", "top", "width", "height", "x", "y", "w", "h")}
        if "text" in extra and "caption" not in extra and c_type in ("label", "button"):
            extra["caption"] = extra.pop("text")
        if "control_source" in extra and "controlSource" not in extra:
            extra["controlSource"] = extra.pop("control_source")
        ctrl = make_form_control(
            ctrl_type=c_type, ctrl_id=str(raw_c.get("id") or f"c_{next_seq}"), name=c_name,
            section=c_sec, left=c_left, top=c_top, width=c_w, height=c_h, extra=extra
        )
        controls.append(ctrl)
        next_seq += 1
        if c_sec == "detail" and "top" not in raw_c:
            auto_y = _snap12(c_top + c_h + 12)

        if c_sec in form_def["sections"]:
            need_h = _snap12(c_top + c_h + 16)
            if need_h > form_def["sections"][c_sec].get("height", 36):
                form_def["sections"][c_sec]["height"] = need_h
                form_def["sections"][c_sec]["visible"] = True
        need_w = _snap12(c_left + c_w + 24)
        if need_w > form_def.get("width", 756):
            form_def["width"] = need_w

    form_def["controls"] = controls

    vba_code = str(spec.get("vba_code", "") or "").strip()
    if vba_code:
        mod_name = f"Form_{clean_name}"
        mres = save_oa_module(db_path, mod_name, vba_code)
        if mres.get("success"):
            form_def["hasModule"] = True
            form_def["moduleName"] = mod_name

    save_res = save_oa_form(db_path, clean_name, form_def)
    if not save_res.get("success"):
        return save_res
    res_out = {
        "success": True,
        "form_name": clean_name,
        "record_source": record_source,
        "controls_count": len(controls),
        "has_module": form_def.get("hasModule", False),
        "storage": save_res.get("storage"),
        "message": f"OpenAccess form '{clean_name}' created in {EMBEDDED_APP_TABLE}."
    }
    if len(controls) == 0:
        res_out["warning"] = (
            "Form was saved with 0 controls (empty). Pass controls in spec['controls'] as a list of dicts "
            "(e.g. {'type': 'button', 'name': 'btnCustomers', 'section': 'detail', 'caption': 'Customers', "
            "'left': 24, 'top': 120, 'width': 180, 'height': 36})."
        )
    return res_out


def create_master_detail_form(
    db_path: str,
    form_name: str,
    master_source: str,
    detail_source: str,
    master_cols: List[Dict[str, Any]],
    detail_cols: List[Dict[str, Any]],
    master_fks: Optional[List[Dict[str, Any]]] = None,
    link_master_field: str = "",
    link_child_field: str = "",
    include_qrcode_field: str = "",
    include_crud_buttons: bool = True,
    include_map_field: str = "",
    border_radius: int = 6
) -> Dict[str, Any]:
    """Create a Master-Detail OpenAccess Form in OA_SysAppStore."""
    clean_name = sanitize_oa_name(form_name)
    form_def = create_blank_form_def(clean_name, master_source)
    form_def["caption"] = clean_name

    if not link_master_field or not link_child_field:
        m_names = [c["name"] for c in master_cols]
        d_names = [c["name"] for c in detail_cols]
        d_lower = {n.lower(): n for n in d_names}
        for mn in m_names:
            if mn.lower() in d_lower and ("id" in mn.lower() or "code" in mn.lower() or "no" in mn.lower()):
                link_master_field = link_master_field or mn
                link_child_field = link_child_field or d_lower[mn.lower()]
                break
        if not link_master_field and m_names:
            link_master_field = m_names[0]
        if not link_child_field and d_names:
            link_child_field = d_names[0]

    fk_map = {}
    for fk in (master_fks or []):
        f_col = fk.get("foreign_column") or fk.get("foreign_field")
        p_tbl = fk.get("primary_table")
        p_col = fk.get("primary_column") or fk.get("primary_field") or "ID"
        p_disp = fk.get("display_column") or p_col
        if f_col and p_tbl:
            has_disp = p_disp.lower() != p_col.lower()
            fk_map[f_col.lower()] = {
                "rowSource": f"SELECT [{p_col}], [{p_disp}] FROM [{p_tbl}]" if has_disp else p_tbl,
                "bound": "1" if has_disp else p_col,
                "display": p_disp,
                "columnCount": 2 if has_disp else 1,
                "columnWidths": '0";2"' if has_disp else '2"'
            }

    controls = []
    seq = 1
    controls.append(make_form_control(
        "label", f"c_{seq}", "lblTitle", "header", 12, 12, 480, 36,
        {"caption": f"{clean_name} ({master_source})", "fontSize": 16, "fontWeight": "bold", "foreColor": "#A4373A"}
    ))
    seq += 1

    max_y = 12
    for idx, col in enumerate(master_cols):
        cname = col["name"]
        ctype = str(col.get("type", "")).lower()
        is_bool = any(k in ctype for k in ("bool", "yesno", "bit"))
        is_auto = bool(col.get("is_autonumber"))

        col_x = 12 + (idx % 2) * 372
        row_y = 12 + (idx // 2) * 36
        max_y = max(max_y, row_y + 36)

        if is_bool:
            controls.append(make_form_control("checkbox", f"c_{seq}", f"chk_{cname}", "detail", col_x, row_y, 240, 24, {"caption": cname, "controlSource": cname}))
            seq += 1
        else:
            controls.append(make_form_control("label", f"c_{seq}", f"lbl_{cname}", "detail", col_x, row_y, 120, 24, {"caption": cname, "fontWeight": "bold"}))
            seq += 1
            fk = fk_map.get(cname.lower())
            if fk:
                controls.append(make_form_control(
                    "combobox", f"c_{seq}", f"cbo_{cname}", "detail", col_x + 128, row_y, 224, 26,
                    {"controlSource": cname, "rowSourceType": "Table/Query", "rowSource": fk["rowSource"], "boundColumn": fk["bound"], "displayColumn": fk["display"], "columnCount": fk["columnCount"], "columnWidths": fk["columnWidths"], "borderRadius": border_radius}
                ))
            elif "date" in ctype or "time" in ctype:
                controls.append(make_form_control(
                    "datepicker", f"c_{seq}", f"dtp_{cname}", "detail", col_x + 128, row_y, 224, 26,
                    {"controlSource": cname, "format": "Short Date", "showDatePicker": "For Dates", "borderRadius": border_radius}
                ))
            else:
                ex: Dict[str, Any] = {"controlSource": cname, "locked": is_auto, "enabled": not is_auto, "borderRadius": border_radius}
                if "currency" in ctype:
                    ex["format"] = "Currency"
                controls.append(make_form_control("textbox", f"c_{seq}", f"txt_{cname}", "detail", col_x + 128, row_y, 224, 26, ex))
            seq += 1

    form_width = 768
    if include_qrcode_field:
        controls.append(make_form_control("qrcode", f"c_{seq}", "qrMaster", "detail", 768, 12, 144, 144, {"controlSource": include_qrcode_field, "ecLevel": "L", "borderRadius": border_radius}))
        seq += 1
        form_width = 936
        max_y = max(max_y, 168)
    if include_map_field:
        map_x = form_width if not include_qrcode_field else 768
        map_y = 12 if not include_qrcode_field else 168
        map_w = 340 if not include_qrcode_field else 240
        map_h = 220 if not include_qrcode_field else 180
        controls.append(make_form_control(
            "googlemap", f"c_{seq}", "mapMaster", "detail", map_x, map_y, map_w, map_h,
            {"controlSource": include_map_field, "sourceControl": f"txt_{include_map_field}", "mapZoom": 15, "mapType": "Roadmap", "mapShowToolbar": True, "mapDefaultLocation": "Amman, Jordan", "borderRadius": max(border_radius, 10)}
        ))
        seq += 1
        form_width = max(form_width, map_x + map_w + 24)
        max_y = max(max_y, map_y + map_h + 12)

    sub_top = _snap12(max_y + 12)
    controls.append(make_form_control(
        "subform", f"c_{seq}", f"sub_{detail_source}", "detail", 12, sub_top, form_width - 24, 216,
        {"caption": detail_source, "sourceObject": detail_source, "linkMasterFields": link_master_field, "linkChildFields": link_child_field}
    ))
    seq += 1

    form_def["width"] = form_width
    form_def["sections"]["detail"]["height"] = _snap12(sub_top + 232)

    if include_crud_buttons:
        bx = 12
        for b_name, b_cap, b_act in (
            ("cmdSave", "Save Record", "Save Record"),
            ("cmdNew", "New Record", "New Record"),
            ("cmdDelete", "Delete Record", "Delete Record"),
            ("cmdRefresh", "Refresh", "Refresh"),
        ):
            controls.append(make_form_control("button", f"c_{seq}", b_name, "footer", bx, 10, 108, 28, {"caption": b_cap, "fontWeight": "bold", "onClick": b_act, "borderRadius": border_radius}))
            seq += 1
            bx += 120

    form_def["controls"] = controls
    save_res = save_oa_form(db_path, clean_name, form_def)
    if not save_res.get("success"):
        return save_res
    return {
        "success": True,
        "form_name": clean_name,
        "master_source": master_source,
        "detail_source": detail_source,
        "link_master_field": link_master_field,
        "link_child_field": link_child_field,
        "controls_count": len(controls),
        "storage": save_res.get("storage"),
        "message": f"Master-Detail form '{clean_name}' created in {EMBEDDED_APP_TABLE}."
    }


def create_tree_crud_form(
    db_path: str,
    form_name: str,
    table_name: str,
    columns_info: List[Dict[str, Any]],
    foreign_keys: Optional[List[Dict[str, Any]]] = None,
    key_field: str = "",
    parent_field: str = "",
    display_field: str = "",
    code_field: str = "",
    root_parent_value: str = "0",
    include_search: bool = True,
    include_crud_buttons: bool = True
) -> Dict[str, Any]:
    """Create a fast native TreeView CRUD Form (with built-in Print Tree bar, zero TempTreeDisplay) in OA_SysAppStore."""
    clean_name = sanitize_oa_name(form_name)
    col_names = [c["name"] for c in columns_info]

    def _pick(candidates: List[str], fallback: str = "") -> str:
        for cand in candidates:
            for cn in col_names:
                if cn.lower() == cand.lower():
                    return cn
        for cand in candidates:
            for cn in col_names:
                if cand.lower() in cn.lower():
                    return cn
        return fallback

    if not key_field:
        key_field = _pick(["Ref_ID", "ID", "AccountID", "NodeID"], col_names[0] if col_names else "ID")
    if not parent_field:
        parent_field = _pick(["AccParent", "ParentID", "Parent_ID", "FatherID", "Parent"], "")
    if not display_field:
        display_field = _pick(["AccName", "Name", "Title", "Description"], col_names[1] if len(col_names) > 1 else key_field)
    if not code_field:
        code_field = _pick(["AccId", "AccCode", "Code"], "")

    fk_map = {}
    for fk in (foreign_keys or []):
        f_col = fk.get("foreign_column") or fk.get("foreign_field")
        p_tbl = fk.get("primary_table")
        p_col = fk.get("primary_column") or fk.get("primary_field") or "ID"
        p_disp = fk.get("display_column") or p_col
        if f_col and p_tbl:
            has_disp = p_disp.lower() != p_col.lower()
            fk_map[f_col.lower()] = {
                "rowSource": f"SELECT [{p_col}], [{p_disp}] FROM [{p_tbl}]" if has_disp else p_tbl,
                "bound": "1" if has_disp else p_col,
                "display": p_disp,
                "columnCount": 2 if has_disp else 1,
                "columnWidths": '0";2"' if has_disp else '2"'
            }

    form_def = create_blank_form_def(clean_name, "")
    form_def["caption"] = f"{clean_name} - {table_name}"
    form_def["width"] = 816

    controls = []
    seq = 1
    controls.append(make_form_control(
        "label", f"c_{seq}", "lblTitle", "header", 12, 12, 520, 36,
        {"caption": f"{table_name} Tree Manager", "fontSize": 16, "fontWeight": "bold", "foreColor": "#A4373A"}
    ))
    seq += 1

    field_bindings: List[Tuple[str, str, str, bool]] = []
    cur_y = 12
    for col in columns_info:
        cname = col["name"]
        ctype = str(col.get("type", "")).lower()
        is_bool = any(k in ctype for k in ("bool", "yesno", "bit"))
        is_auto = bool(col.get("is_autonumber")) or (cname.lower() == key_field.lower() and "int" in ctype)

        if is_bool:
            ctl_name = f"chk_{cname}"
            controls.append(make_form_control("checkbox", f"c_{seq}", ctl_name, "detail", 140, cur_y, 240, 24, {"caption": cname}))
            seq += 1
        else:
            controls.append(make_form_control("label", f"c_{seq}", f"lbl_{cname}", "detail", 12, cur_y, 120, 24, {"caption": cname, "fontWeight": "bold"}))
            seq += 1
            fk = fk_map.get(cname.lower())
            if cname.lower() == parent_field.lower() and parent_field:
                ctl_name = f"cbo_{cname}"
                controls.append(make_form_control(
                    "combobox", f"c_{seq}", ctl_name, "detail", 140, cur_y, 240, 24,
                    {"rowSourceType": "Table/Query", "rowSource": f"SELECT [{key_field}], [{display_field}] FROM [{table_name}]", "boundColumn": "1", "displayColumn": display_field, "columnCount": 2, "columnWidths": '0";2"'}
                ))
            elif fk:
                ctl_name = f"cbo_{cname}"
                controls.append(make_form_control(
                    "combobox", f"c_{seq}", ctl_name, "detail", 140, cur_y, 240, 24,
                    {"rowSourceType": "Table/Query", "rowSource": fk["rowSource"], "boundColumn": fk["bound"], "displayColumn": fk["display"], "columnCount": fk["columnCount"], "columnWidths": fk["columnWidths"]}
                ))
            else:
                ctl_name = f"txt_{cname}"
                controls.append(make_form_control("textbox", f"c_{seq}", ctl_name, "detail", 140, cur_y, 240, 24, {"locked": is_auto, "enabled": not is_auto}))
            seq += 1

        field_bindings.append((ctl_name, cname, ctype, is_auto))
        cur_y += 36

    if include_crud_buttons:
        btn_y = _snap12(cur_y + 12)
        for b_name, b_cap, bx, by in (("cmdNew", "New", 12, btn_y), ("cmdSave", "Save", 108, btn_y), ("cmdDelete", "Delete", 204, btn_y), ("cmdRefresh", "Refresh", 300, btn_y)):
            controls.append(make_form_control("button", f"c_{seq}", b_name, "detail", bx, by, 88, 28, {"caption": b_cap, "fontWeight": "bold", "onClick": "[Event Procedure]"}))
            seq += 1
        cur_y = btn_y + 44

    tree_top = 12
    if include_search:
        controls.append(make_form_control("label", f"c_{seq}", "lblSearch", "detail", 420, 12, 60, 24, {"caption": "Search:", "fontWeight": "bold"}))
        seq += 1
        controls.append(make_form_control("textbox", f"c_{seq}", "txtSearch", "detail", 484, 12, 312, 24, {"controlTipText": "Filter tree nodes instantly"}))
        seq += 1
        tree_top = 48

    tree_h = max(324, _snap12(cur_y - tree_top))
    controls.append(make_form_control(
        "treeview", f"c_{seq}", "tvwMain", "detail", 420, tree_top, 376, tree_h,
        {
            "rowSource": table_name,
            "keyField": key_field,
            "parentField": parent_field,
            "displayField": display_field,
            "codeField": code_field,
            "rootParentValue": str(root_parent_value),
            "searchControl": "txtSearch" if include_search else "",
            "showPrintButton": True,
            "printScope": "Expanded Nodes Only",
            "onClick": "[Event Procedure]"
        }
    ))

    form_def["sections"]["detail"]["height"] = _snap12(max(cur_y + 24, tree_top + tree_h + 24))
    form_def["controls"] = controls

    key_ctl = next((ctl for ctl, col, _, _ in field_bindings if col.lower() == key_field.lower()), "")
    def _is_bool_type(ct: str) -> bool:
        return any(k in ct for k in ("bool", "yesno", "bit"))
    def _is_num_type(ct: str) -> bool:
        return any(k in ct for k in ("int", "long", "short", "byte", "double", "single", "float", "currency", "decimal", "numeric", "counter"))

    key_is_num = next((_is_num_type(ct) for _, col, ct, _ in field_bindings if col.lower() == key_field.lower()), True)
    crit_expr = f'"[{key_field}]=" & Val(selId)' if key_is_num else f'"[{key_field}]=\'" & Replace(selId, "\'", "\'\'") & "\'"'

    pop_lines, clear_lines, ins_cols, ins_vals, upd_sets = [], [], [], [], []
    for ctl, col, ct, is_auto in field_bindings:
        pop_lines.append(f'    Me.{ctl}.Value = Nz(DLookup("[{col}]", "{table_name}", crit), "")')
        if col.lower() == parent_field.lower() and parent_field:
            clear_lines.append(f'    Me.{ctl}.Value = Nz(Me.tvwMain.Value, "{root_parent_value}")')
        elif _is_bool_type(ct):
            clear_lines.append(f'    Me.{ctl}.Value = False')
        else:
            clear_lines.append(f'    Me.{ctl}.Value = ""')

        if not is_auto and col.lower() != key_field.lower():
            ins_cols.append(f"[{col}]")
            if _is_bool_type(ct):
                ins_vals.append(f'IIf(CBool(Nz(Me.{ctl}.Value, False)), -1, 0)')
                upd_sets.append(f'"[{col}]=" & IIf(CBool(Nz(Me.{ctl}.Value, False)), -1, 0)')
            elif _is_num_type(ct):
                ins_vals.append(f'Val(Nz(Me.{ctl}.Value, 0))')
                upd_sets.append(f'"[{col}]=" & Val(Nz(Me.{ctl}.Value, 0))')
            else:
                ins_vals.append(f'"\'" & Replace(CStr(Nz(Me.{ctl}.Value, "")), "\'", "\'\'") & "\'"')
                upd_sets.append(f'"[{col}]=\'" & Replace(CStr(Nz(Me.{ctl}.Value, "")), "\'", "\'\'") & "\'"')

    where_cur_id = f'" WHERE [{key_field}]=" & Val(curId)' if key_is_num else f'" WHERE [{key_field}]=\'" & Replace(curId, "\'", "\'\'") & "\'"'
    parent_crit_cur = f'"[{parent_field}]=" & Val(curId)' if key_is_num else f'"[{parent_field}]=\'" & Replace(curId, "\'", "\'\'") & "\'"'

    vba_lines = [
        "Option Explicit",
        f"' Native TreeView CRUD code-behind for {clean_name} (Table: {table_name})",
        "",
        "Public Sub tvwMain_Click()",
        "    Dim selId As String",
        "    Dim crit As String",
        '    selId = Trim(Nz(Me.tvwMain.Value, ""))',
        '    If Len(selId) = 0 Then Exit Sub',
        f"    crit = {crit_expr}",
        *pop_lines,
        "End Sub",
        "",
        "Public Sub cmdNew_Click()",
        *clear_lines,
        "End Sub",
        "",
        "Public Sub cmdSave_Click()",
        "    Dim curId As String",
        "    Dim sql As String",
        f'    curId = Trim(Nz(Me.{key_ctl}.Value, ""))' if key_ctl else '    curId = ""',
        "    If Len(curId) = 0 Then",
        f'        sql = "INSERT INTO [{table_name}] ({", ".join(ins_cols)}) VALUES (" & ' + ' & ", " & '.join(ins_vals) + ' & ")"' if ins_cols else '        Exit Sub',
        "    Else",
        f'        sql = "UPDATE [{table_name}] SET " & ' + ' & ", " & '.join(upd_sets) + f' & {where_cur_id}' if upd_sets else '        Exit Sub',
        "    End If",
        "    CurrentDb.Execute sql",
        "    Me.tvwMain.Requery",
        '    MsgBox "Saved successfully.", vbInformation, "OpenAccess"',
        "End Sub",
        "",
        "Public Sub cmdDelete_Click()",
        "    Dim curId As String",
        "    Dim childCnt As Long",
        f'    curId = Trim(Nz(Me.{key_ctl}.Value, ""))' if key_ctl else '    curId = Trim(Nz(Me.tvwMain.Value, ""))',
        "    If Len(curId) = 0 Then Exit Sub",
    ]
    if parent_field:
        vba_lines.extend([
            f'    childCnt = DCount("*", "{table_name}", {parent_crit_cur})',
            "    If childCnt > 0 Then",
            '        MsgBox "Cannot delete a node that has child items.", vbExclamation, "OpenAccess"',
            "        Exit Sub",
            "    End If"
        ])
    vba_lines.extend([
        f'    CurrentDb.Execute "DELETE FROM [{table_name}]" & {where_cur_id}',
        "    Me.tvwMain.Requery",
        '    MsgBox "Deleted successfully.", vbInformation, "OpenAccess"',
        "End Sub",
        "",
        "Public Sub cmdRefresh_Click()",
        "    Me.tvwMain.Requery",
        "End Sub",
    ])

    mod_name = f"Form_{clean_name}"
    mres = save_oa_module(db_path, mod_name, "\n".join(vba_lines))
    if not mres.get("success"):
        return mres
    form_def["hasModule"] = True
    form_def["moduleName"] = mod_name

    save_res = save_oa_form(db_path, clean_name, form_def)
    if not save_res.get("success"):
        return save_res
    return {
        "success": True,
        "form_name": clean_name,
        "table_name": table_name,
        "tree_mapping": {
            "keyField": key_field,
            "parentField": parent_field,
            "displayField": display_field,
            "codeField": code_field,
            "searchControl": "txtSearch" if include_search else ""
        },
        "module_name": mod_name,
        "controls_count": len(controls),
        "storage": save_res.get("storage"),
        "message": f"Native TreeView CRUD form '{clean_name}' created in {EMBEDDED_APP_TABLE}."
    }


def patch_form_control(
    db_path: str,
    form_name: str,
    action: str,
    control_name: str = "",
    properties: Optional[Dict[str, Any]] = None
) -> Dict[str, Any]:
    """Surgically add, update, or delete a control in an existing OpenAccess Form, or update form properties."""
    res = get_oa_form(db_path, form_name)
    if not res.get("success"):
        return res

    form_def = res["definition"]
    props = properties or {}
    if isinstance(props, str):
        props = json.loads(props)

    act = str(action or "").strip().lower()
    controls = form_def.get("controls", [])

    if act == "update_form":
        for k, v in props.items():
            if k == "sections" and isinstance(v, dict):
                for sk, sv in v.items():
                    if sk in form_def.get("sections", {}) and isinstance(sv, dict):
                        form_def["sections"][sk].update(sv)
            else:
                form_def[k] = v
        save_res = save_oa_form(db_path, form_name, form_def)
        return {"success": save_res.get("success", False), "action": act, "form_name": form_name, "error": save_res.get("error"), "message": f"Updated form properties on '{form_name}'."}

    if act == "add":
        c_type = str(props.get("type", "textbox")).lower()
        c_sec = str(props.get("section", "detail"))
        c_name = control_name or str(props.get("name", f"ctl_{len(controls)+1}"))
        c_left = int(props.get("left", 12))
        c_top = int(props.get("top", 12))
        c_w = int(props.get("width", 360 if c_type == "googlemap" else (144 if c_type == "qrcode" else 180)))
        c_h = int(props.get("height", 240 if c_type == "googlemap" else (144 if c_type == "qrcode" else (26 if c_type == "datepicker" else 24))))
        extra = {k: v for k, v in props.items() if k not in ("type", "id", "name", "section", "left", "top", "width", "height")}
        new_id = f"c_{len(controls) + 1}_{uuid.uuid4().hex[:4]}"
        ctrl = make_form_control(c_type, new_id, c_name, c_sec, c_left, c_top, c_w, c_h, extra)
        controls.append(ctrl)
        if c_sec in form_def.get("sections", {}):
            need_h = _snap12(c_top + c_h + 16)
            if need_h > form_def["sections"][c_sec].get("height", 36):
                form_def["sections"][c_sec]["height"] = need_h
                form_def["sections"][c_sec]["visible"] = True
        form_def["controls"] = controls
        save_res = save_oa_form(db_path, form_name, form_def)
        return {"success": save_res.get("success", False), "action": "add", "control": c_name, "type": c_type, "error": save_res.get("error"), "message": f"Added control '{c_name}' to '{form_name}'."}

    target_idx = -1
    for i, c in enumerate(controls):
        if str(c.get("name", "")).lower() == control_name.lower() or str(c.get("id", "")).lower() == control_name.lower():
            target_idx = i
            break

    if target_idx < 0:
        return {"success": False, "error": f"Control '{control_name}' not found in form '{form_name}'."}

    if act == "delete":
        removed = controls.pop(target_idx)
        form_def["controls"] = controls
        save_res = save_oa_form(db_path, form_name, form_def)
        return {"success": save_res.get("success", False), "action": "delete", "control": removed.get("name"), "error": save_res.get("error"), "message": f"Deleted control '{removed.get('name')}' from '{form_name}'."}

    if act == "update":
        controls[target_idx].update(props)
        form_def["controls"] = controls
        save_res = save_oa_form(db_path, form_name, form_def)
        return {"success": save_res.get("success", False), "action": "update", "control": controls[target_idx].get("name"), "updated_keys": list(props.keys()), "error": save_res.get("error"), "message": f"Updated control '{control_name}' in '{form_name}'."}

    return {"success": False, "error": f"Unsupported action '{action}'. Use 'add', 'update', 'delete', or 'update_form'."}


def attach_event_vba(
    db_path: str,
    object_name: str,
    object_type: str,
    control_name: str,
    event_name: str,
    vba_body: str,
    replace_existing: bool = True
) -> Dict[str, Any]:
    """Bind an event to '[Event Procedure]' and inject/update the VBA Sub inside OA_SysAppStore."""
    is_report = str(object_type or "").strip().lower().startswith("rep")
    clean_obj = sanitize_oa_name(object_name)
    res = get_oa_report(db_path, clean_obj) if is_report else get_oa_form(db_path, clean_obj)
    if not res.get("success"):
        return res

    obj_def = res["definition"]
    ev_key, ev_suffix = _EVENT_NAME_MAP.get(event_name.strip().lower(), (event_name.strip(), re.sub(r'[^A-Za-z0-9_]', '', event_name.strip())))

    target_is_root = control_name.strip().lower() in ("", "form", "report", clean_obj.lower())
    if target_is_root:
        obj_def[ev_key] = "[Event Procedure]"
        proc_prefix = "Report" if is_report else "Form"
    else:
        matched = None
        for c in obj_def.get("controls", []):
            if str(c.get("name", "")).lower() == control_name.strip().lower():
                matched = c
                break
        if matched is None:
            return {"success": False, "error": f"Control '{control_name}' not found in {object_type} '{clean_obj}'."}
        matched[ev_key] = "[Event Procedure]"
        proc_prefix = matched["name"]

    proc_name = f"{proc_prefix}_{ev_suffix}"
    mod_name = obj_def.get("moduleName") or f"{'Report' if is_report else 'Form'}_{clean_obj}"
    obj_def["hasModule"] = True
    obj_def["moduleName"] = mod_name

    mod_res = get_oa_module(db_path, mod_name)
    existing_code = mod_res.get("code", "") if mod_res.get("success") else f"Option Explicit\n' Code-behind for {object_type} {clean_obj}\n"

    raw_body = str(vba_body or "").strip()
    if re.match(r'^\s*(?:Public|Private)?\s*(?:Sub|Function)\s+', raw_body, re.IGNORECASE):
        new_proc_block = raw_body
    else:
        indented = "\n".join(("    " + ln if ln.strip() else "") for ln in raw_body.splitlines())
        new_proc_block = f"Public Sub {proc_name}()\n{indented}\nEnd Sub"

    proc_re = re.compile(
        rf'^[ \t]*(?:Public[ \t]+|Private[ \t]+)?(?:Sub|Function)[ \t]+{re.escape(proc_name)}\b.*?^[ \t]*End[ \t]+(?:Sub|Function)[ \t]*$',
        re.IGNORECASE | re.MULTILINE | re.DOTALL
    )
    if proc_re.search(existing_code):
        if replace_existing:
            updated_code = proc_re.sub(new_proc_block, existing_code, count=1)
        else:
            return {"success": False, "error": f"Procedure '{proc_name}' already exists in '{mod_name}' and replace_existing=False."}
    else:
        updated_code = existing_code.rstrip() + "\n\n" + new_proc_block + "\n"

    mres = save_oa_module(db_path, mod_name, updated_code)
    if not mres.get("success"):
        return mres
    ores = save_oa_report(db_path, clean_obj, obj_def) if is_report else save_oa_form(db_path, clean_obj, obj_def)
    if not ores.get("success"):
        return ores

    return {
        "success": True,
        "object_name": clean_obj,
        "object_type": "Report" if is_report else "Form",
        "control_name": proc_prefix,
        "event_property": ev_key,
        "module_name": mod_name,
        "procedure_name": proc_name,
        "message": f"Bound {proc_prefix}.{ev_key} -> {mod_name}.{proc_name}() in {EMBEDDED_APP_TABLE}."
    }


def create_report_from_spec(
    db_path: str,
    report_name: str,
    spec: Dict[str, Any],
    columns_info: Optional[List[Dict[str, Any]]] = None
) -> Dict[str, Any]:
    """Build and save a 7-band OpenAccess Report (schema v2 + Tree Mode) directly into OA_SysAppStore."""
    clean_name = sanitize_oa_name(report_name)
    record_source = str(spec.get("recordSource", "") or "")
    tree_cfg = spec.get("treeMode") or spec.get("tree_mode")

    if (spec.get("auto_fields") or (isinstance(tree_cfg, dict) and tree_cfg.get("enabled"))) and record_source and columns_info:
        report_def = generate_oa_report(
            db_path=db_path, report_name=clean_name, record_source=record_source,
            columns_info=columns_info, report_type=str(spec.get("report_type", "tabular")),
            group_field=spec.get("group_field"), aggregates=spec.get("aggregates"),
            page_size=str(spec.get("paperSize", "A4")), orientation=str(spec.get("orientation", "portrait")),
            groups=spec.get("groups") if isinstance(spec.get("groups"), list) else None,
            right_to_left=bool(spec.get("rightToLeft", False)),
            tree_mode=tree_cfg if isinstance(tree_cfg, dict) else None
        )
    else:
        report_def = create_blank_report_def(clean_name, record_source)
        if isinstance(tree_cfg, dict):
            report_def["treeMode"] = {**default_tree_mode(), **tree_cfg}

    for k in (
        "caption", "width", "paperSize", "orientation", "rightToLeft",
        "detailForceNewPage", "groupForceNewPage", "reportHeaderMode", "pageHeaderMode", "pageFooterMode",
        "onOpen", "onLoad"
    ):
        if k in spec:
            report_def[k] = spec[k]

    if isinstance(spec.get("groups"), list) and spec["groups"] and not spec.get("auto_fields"):
        report_def["groups"] = spec["groups"]
        if any(g.get("kind") == "group" for g in spec["groups"]):
            report_def["sections"]["groupHeader"]["visible"] = True
            report_def["sections"]["groupFooter"]["visible"] = True

    if isinstance(spec.get("sections"), dict):
        for sk, sv in spec["sections"].items():
            if sk in report_def["sections"] and isinstance(sv, dict):
                report_def["sections"][sk].update(sv)

    controls = list(report_def.get("controls", []))
    seq = len(controls) + 1

    logo_pic = str(spec.get("logo_picture", "") or "").strip()
    if logo_pic:
        logo_w = int(spec.get("logo_width", 108))
        logo_h = int(spec.get("logo_height", 48))
        controls.append({
            "id": f"rc_{seq}", "type": "image", "name": "imgLogo", "section": "reportHeader",
            "left": max(12, int(report_def.get("width", 684)) - logo_w - 12), "top": 6, "width": logo_w, "height": logo_h,
            "picture": logo_pic, "sizeMode": str(spec.get("logo_size_mode", "contain")), "controlSource": ""
        })
        seq += 1
        report_def["sections"]["reportHeader"]["height"] = max(report_def["sections"]["reportHeader"].get("height", 60), logo_h + 12)
        report_def["sections"]["reportHeader"]["visible"] = True

    qr_field = str(spec.get("include_qrcode_field", "") or "").strip()
    if qr_field:
        qr_sec = str(spec.get("qrcode_section", "detail"))
        qr_size = int(spec.get("qrcode_size", 84))
        controls.append({
            "id": f"rc_{seq}", "type": "qrcode", "name": "qrReportCode", "section": qr_sec,
            "left": max(12, int(report_def.get("width", 684)) - qr_size - 12), "top": 6, "width": qr_size, "height": qr_size,
            "controlSource": qr_field, "ecLevel": str(spec.get("qrcode_ec_level", "L"))
        })
        seq += 1
        if qr_sec in report_def["sections"]:
            report_def["sections"][qr_sec]["height"] = max(report_def["sections"][qr_sec].get("height", 36), qr_size + 12)
            report_def["sections"][qr_sec]["visible"] = True

    map_field = str(spec.get("include_map_field", "") or "").strip()
    if map_field:
        map_sec = str(spec.get("map_section", "detail"))
        map_w = int(spec.get("map_width", 120))
        map_h = int(spec.get("map_height", 132))
        controls.append({
            "id": f"rc_{seq}", "type": "googlemap", "name": "mapReportLocation", "section": map_sec,
            "left": max(12, int(report_def.get("width", 684)) - map_w - 12), "top": 6, "width": map_w, "height": map_h,
            "controlSource": map_field,
            "mapLinkMode": str(spec.get("map_link_mode", "directions")),
            "mapShowCaption": bool(spec.get("map_show_caption", True)),
            "mapDefaultLocation": str(spec.get("map_default_location", "")),
            "ecLevel": str(spec.get("map_ec_level", "M"))
        })
        seq += 1
        if map_sec in report_def["sections"]:
            report_def["sections"][map_sec]["height"] = max(report_def["sections"][map_sec].get("height", 36), map_h + 12)
            report_def["sections"][map_sec]["visible"] = True

    for raw_c in spec.get("controls", []):
        if not isinstance(raw_c, dict):
            continue
        c_type = str(raw_c.get("type", "textbox")).lower()
        c_sec = str(raw_c.get("section", "detail"))
        ctrl = {
            "id": str(raw_c.get("id") or f"rc_{seq}"),
            "type": c_type,
            "name": str(raw_c.get("name") or f"rctl_{seq}"),
            "section": c_sec,
            "left": int(raw_c.get("left", 12)),
            "top": int(raw_c.get("top", 6)),
            "width": int(raw_c.get("width", 120 if c_type in ("image", "googlemap") else (96 if c_type == "qrcode" else 144))),
            "height": int(raw_c.get("height", 132 if c_type == "googlemap" else (96 if c_type == "qrcode" else (60 if c_type == "image" else 24)))),
            "caption": str(raw_c.get("caption", "")),
            "controlSource": str(raw_c.get("controlSource", "")),
            "runningSum": str(raw_c.get("runningSum", "none")),
            "numberFormat": str(raw_c.get("numberFormat", "general")),
            "ecLevel": str(raw_c.get("ecLevel", "M" if c_type == "googlemap" else "L")),
            "picture": str(raw_c.get("picture", "")),
            "sizeMode": str(raw_c.get("sizeMode", "contain")),
            "canGrow": bool(raw_c.get("canGrow", False)),
            "fontSize": int(raw_c.get("fontSize", 11)),
            "fontWeight": str(raw_c.get("fontWeight", "normal")),
            "textAlign": str(raw_c.get("textAlign", "auto")),
            "foreColor": str(raw_c.get("foreColor", "#1E293B")),
            "backColor": str(raw_c.get("backColor", "")),
            "onFormat": str(raw_c.get("onFormat", "")),
            "onClick": str(raw_c.get("onClick", ""))
        }
        if c_type == "googlemap":
            ctrl["mapLinkMode"] = str(raw_c.get("mapLinkMode", "directions"))
            ctrl["mapShowCaption"] = bool(raw_c.get("mapShowCaption", True))
            ctrl["mapDefaultLocation"] = str(raw_c.get("mapDefaultLocation", ""))
        if "borderRadius" in raw_c and c_type != "line":
            try:
                ctrl["borderRadius"] = max(0, min(64, int(raw_c["borderRadius"])))
            except Exception:
                ctrl["borderRadius"] = 0
        for extra_k, extra_v in raw_c.items():
            if extra_k not in ctrl:
                ctrl[extra_k] = extra_v
        controls.append(ctrl)
        seq += 1
        if c_sec in report_def["sections"]:
            need_h = _snap12(ctrl["top"] + ctrl["height"] + 10)
            if need_h > report_def["sections"][c_sec].get("height", 36):
                report_def["sections"][c_sec]["height"] = need_h
                report_def["sections"][c_sec]["visible"] = True

    report_def["controls"] = controls

    vba_code = str(spec.get("vba_code", "") or "").strip()
    if vba_code:
        mod_name = f"Report_{clean_name}"
        mres = save_oa_module(db_path, mod_name, vba_code)
        if mres.get("success"):
            report_def["hasModule"] = True
            report_def["moduleName"] = mod_name

    save_res = save_oa_report(db_path, clean_name, report_def)
    if not save_res.get("success"):
        return save_res
    return {
        "success": True,
        "report_name": clean_name,
        "record_source": record_source,
        "tree_mode_enabled": bool(report_def.get("treeMode", {}).get("enabled")),
        "controls_count": len(controls),
        "storage": save_res.get("storage"),
        "message": f"OpenAccess report '{clean_name}' created in {EMBEDDED_APP_TABLE}."
    }


def patch_report_control(
    db_path: str,
    report_name: str,
    action: str,
    control_name: str = "",
    properties: Optional[Dict[str, Any]] = None
) -> Dict[str, Any]:
    """Surgically add, update, or delete a control in an existing OpenAccess Report, or update report properties."""
    res = get_oa_report(db_path, report_name)
    if not res.get("success"):
        return res

    report_def = res["definition"]
    props = properties or {}
    if isinstance(props, str):
        props = json.loads(props)

    act = str(action or "").strip().lower()
    controls = report_def.get("controls", [])

    if act == "update_report":
        for k, v in props.items():
            if k == "sections" and isinstance(v, dict):
                for sk, sv in v.items():
                    if sk in report_def.get("sections", {}) and isinstance(sv, dict):
                        report_def["sections"][sk].update(sv)
            elif k == "treeMode" and isinstance(v, dict):
                report_def["treeMode"] = {**default_tree_mode(), **(report_def.get("treeMode") or {}), **v}
            else:
                report_def[k] = v
        save_res = save_oa_report(db_path, report_name, report_def)
        return {"success": save_res.get("success", False), "action": act, "report_name": report_name, "error": save_res.get("error"), "message": f"Updated report properties on '{report_name}'."}

    if act == "add":
        c_type = str(props.get("type", "textbox")).lower()
        c_sec = str(props.get("section", "detail"))
        c_name = control_name or str(props.get("name", f"rctl_{len(controls)+1}"))
        ctrl = {
            "id": f"rc_{len(controls) + 1}_{uuid.uuid4().hex[:4]}",
            "type": c_type, "name": c_name, "section": c_sec,
            "left": int(props.get("left", 12)), "top": int(props.get("top", 6)),
            "width": int(props.get("width", 120 if c_type in ("image", "googlemap") else (96 if c_type == "qrcode" else 144))),
            "height": int(props.get("height", 132 if c_type == "googlemap" else (96 if c_type == "qrcode" else 24))),
            "caption": str(props.get("caption", "")),
            "controlSource": str(props.get("controlSource", "")),
            "runningSum": str(props.get("runningSum", "none")),
            "numberFormat": str(props.get("numberFormat", "general")),
            "ecLevel": str(props.get("ecLevel", "M" if c_type == "googlemap" else "L")),
            "picture": str(props.get("picture", "")),
            "sizeMode": str(props.get("sizeMode", "contain")),
            "canGrow": bool(props.get("canGrow", False)),
            "fontSize": int(props.get("fontSize", 11)),
            "fontWeight": str(props.get("fontWeight", "normal")),
            "textAlign": str(props.get("textAlign", "auto")),
            "foreColor": str(props.get("foreColor", "#1E293B")),
            "backColor": str(props.get("backColor", ""))
        }
        if c_type == "googlemap":
            ctrl["mapLinkMode"] = str(props.get("mapLinkMode", "directions"))
            ctrl["mapShowCaption"] = bool(props.get("mapShowCaption", True))
            ctrl["mapDefaultLocation"] = str(props.get("mapDefaultLocation", ""))
        if "borderRadius" in props and c_type != "line":
            try:
                ctrl["borderRadius"] = max(0, min(64, int(props["borderRadius"])))
            except Exception:
                ctrl["borderRadius"] = 0
        for extra_k, extra_v in props.items():
            if extra_k not in ctrl:
                ctrl[extra_k] = extra_v
        controls.append(ctrl)
        if c_sec in report_def.get("sections", {}):
            need_h = _snap12(ctrl["top"] + ctrl["height"] + 10)
            if need_h > report_def["sections"][c_sec].get("height", 36):
                report_def["sections"][c_sec]["height"] = need_h
                report_def["sections"][c_sec]["visible"] = True
        report_def["controls"] = controls
        save_res = save_oa_report(db_path, report_name, report_def)
        return {"success": save_res.get("success", False), "action": "add", "control": c_name, "type": c_type, "error": save_res.get("error"), "message": f"Added control '{c_name}' to report '{report_name}'."}

    target_idx = -1
    for i, c in enumerate(controls):
        if str(c.get("name", "")).lower() == control_name.lower() or str(c.get("id", "")).lower() == control_name.lower():
            target_idx = i
            break

    if target_idx < 0:
        return {"success": False, "error": f"Control '{control_name}' not found in report '{report_name}'."}

    if act == "delete":
        removed = controls.pop(target_idx)
        report_def["controls"] = controls
        save_res = save_oa_report(db_path, report_name, report_def)
        return {"success": save_res.get("success", False), "action": "delete", "control": removed.get("name"), "error": save_res.get("error"), "message": f"Deleted control '{removed.get('name')}' from report '{report_name}'."}

    if act == "update":
        controls[target_idx].update(props)
        report_def["controls"] = controls
        save_res = save_oa_report(db_path, report_name, report_def)
        return {"success": save_res.get("success", False), "action": "update", "control": controls[target_idx].get("name"), "updated_keys": list(props.keys()), "error": save_res.get("error"), "message": f"Updated control '{control_name}' in report '{report_name}'."}

    return {"success": False, "error": f"Unsupported action '{action}'. Use 'add', 'update', 'delete', or 'update_report'."}


def inspect_oa_object(db_path: str, object_name: str, object_type: str = "Form") -> Dict[str, Any]:
    """Return a compact, token-efficient structural summary of an OpenAccess Form or Report."""
    is_report = str(object_type or "").strip().lower().startswith("rep")
    res = get_oa_report(db_path, object_name) if is_report else get_oa_form(db_path, object_name)
    if not res.get("success"):
        return res

    d = res["definition"]
    summary_controls = []
    for c in d.get("controls", []):
        events = {k: c[k] for k in ("onClick", "onDblClick", "beforeUpdate", "afterUpdate", "onChange", "onFormat") if c.get(k)}
        item: Dict[str, Any] = {
            "name": c.get("name"),
            "type": c.get("type"),
            "section": c.get("section"),
            "rect": [c.get("left", 0), c.get("top", 0), c.get("width", 0), c.get("height", 0)]
        }
        for k in (
            "caption", "controlSource", "rowSource", "boundColumn", "displayColumn", "columnCount", "columnWidths",
            "sourceObject", "sourceControl", "searchControl", "ecLevel", "linkMasterFields", "linkChildFields",
            "keyField", "parentField", "displayField", "codeField", "showPrintButton", "printReportName",
            "borderRadius", "showDatePicker", "format",
            "mapZoom", "mapType", "mapShowToolbar", "mapDefaultLocation", "mapLinkMode", "mapShowCaption"
        ):
            if c.get(k) not in (None, ""):
                item[k] = c[k]
        if events:
            item["events"] = events
        summary_controls.append(item)

    mod_procs = []
    if d.get("moduleName"):
        mres = get_oa_module(db_path, d["moduleName"])
        if mres.get("success"):
            mod_procs = mres.get("procedures", [])

    return {
        "success": True,
        "object_type": "Report" if is_report else "Form",
        "storage": res.get("storage"),
        "name": d.get("name"),
        "caption": d.get("caption"),
        "recordSource": d.get("recordSource"),
        "defaultView": d.get("defaultView") if not is_report else None,
        "bgEffect": d.get("bgEffect") if not is_report else None,
        "paperSize": d.get("paperSize") if is_report else None,
        "orientation": d.get("orientation") if is_report else None,
        "detailForceNewPage": d.get("detailForceNewPage") if is_report else None,
        "groupForceNewPage": d.get("groupForceNewPage") if is_report else None,
        "reportHeaderMode": d.get("reportHeaderMode") if is_report else None,
        "treeMode": d.get("treeMode") if is_report else None,
        "hasModule": d.get("hasModule", False),
        "moduleName": d.get("moduleName", ""),
        "module_procedures": mod_procs,
        "visible_sections": [k for k, v in d.get("sections", {}).items() if isinstance(v, dict) and v.get("visible", True)],
        "controls_count": len(summary_controls),
        "controls": summary_controls
    }


def validate_oa_object(
    db_path: str,
    object_name: str,
    object_type: str,
    available_sources: Dict[str, List[str]]
) -> Dict[str, Any]:
    """Validate an OpenAccess Form or Report against live DB schema and OA_SysAppStore."""
    is_report = str(object_type or "").strip().lower().startswith("rep")
    res = get_oa_report(db_path, object_name) if is_report else get_oa_form(db_path, object_name)
    if not res.get("success"):
        return res

    d = res["definition"]
    errors: List[str] = []
    warnings: List[str] = []

    sources_lower = {k.lower(): {col.lower() for col in cols} for k, cols in available_sources.items()}
    rec_src = str(d.get("recordSource", "") or "").strip()
    rec_cols = set()

    if rec_src and not rec_src.lower().startswith("select "):
        if rec_src.lower() not in sources_lower:
            errors.append(f"recordSource '{rec_src}' not found in database tables or queries.")
        else:
            rec_cols = sources_lower[rec_src.lower()]

    ctrls_list = d.get("controls", []) if isinstance(d.get("controls"), list) else []
    ctrl_names_low = {str(c.get("name", "")).lower() for c in ctrls_list}

    if len(ctrls_list) == 0:
        errors.append(
            f"{'Report' if is_report else 'Form'} '{d.get('name', object_name)}' has 0 controls (completely empty). "
            "Provide controls in spec['controls'] or regenerate from a valid recordSource."
        )

    if is_report:
        detail_ctrls = [c for c in ctrls_list if str(c.get("section", "detail")).lower() == "detail"]
        if len(detail_ctrls) == 0:
            errors.append(
                f"Report '{d.get('name', object_name)}' has 0 controls in the 'detail' section (rows will render blank). "
                "Verify recordSource columns are readable and regenerate the report."
            )
        for grp in (d.get("groups") or []):
            if isinstance(grp, dict):
                gf = str(grp.get("field", "") or "").strip()
                if gf and rec_cols and gf.lower() not in rec_cols:
                    errors.append(f"Report group field '{gf}' was not found in recordSource '{rec_src}'.")

    # Check report treeMode fields if enabled
    if is_report and isinstance(d.get("treeMode"), dict) and d["treeMode"].get("enabled"):
        tm = d["treeMode"]
        for fk in ("keyField", "parentField", "displayField"):
            val = str(tm.get(fk, "") or "").strip()
            if not val:
                errors.append(f"treeMode.{fk} is required when treeMode.enabled is True.")
            elif rec_cols and val.lower() not in rec_cols:
                errors.append(f"treeMode.{fk} '{val}' was not found in '{rec_src}'.")

    mod_name = d.get("moduleName") or f"{'Report' if is_report else 'Form'}_{sanitize_oa_name(object_name)}"
    mod_res = get_oa_module(db_path, mod_name)
    mod_procs_low = {p.lower() for p in mod_res.get("procedures", [])} if mod_res.get("success") else set()

    # Available reports for TreeView.printReportName validation
    all_objs = list_oa_objects(db_path, "report")
    report_names_low = {r["name"].lower() for r in all_objs.get("reports", [])}

    checked_root = set()
    for _, (ev_prop, ev_suf) in _EVENT_NAME_MAP.items():
        if ev_prop in checked_root:
            continue
        checked_root.add(ev_prop)
        if d.get(ev_prop) == "[Event Procedure]":
            expected = f"{'report' if is_report else 'form'}_{ev_suf.lower()}"
            if expected not in mod_procs_low:
                errors.append(f"Root event '{ev_prop}' is bound to [Event Procedure] but '{expected}' was not found in module '{mod_name}'.")

    for c in d.get("controls", []):
        cname = str(c.get("name", ""))
        cs = str(c.get("controlSource", "") or "").strip()
        if cs and not cs.startswith("=") and rec_cols:
            if cs.lower() not in rec_cols:
                errors.append(f"Control '{cname}' binds to controlSource '{cs}' which is not in '{rec_src}'.")

        rs = str(c.get("rowSource", "") or "").strip()
        if rs and str(c.get("rowSourceType", "Table/Query")) != "Value List" and not rs.lower().startswith("select "):
            if rs.lower() not in sources_lower:
                errors.append(f"Control '{cname}' references rowSource '{rs}' which was not found in database.")
            elif c.get("type") == "treeview":
                rs_cols = sources_lower[rs.lower()]
                for tk in ("keyField", "parentField", "displayField"):
                    tv = str(c.get(tk, "") or "").strip()
                    if tv and tv.lower() not in rs_cols:
                        errors.append(f"TreeView '{cname}' {tk} '{tv}' not found in rowSource '{rs}'.")

        so = str(c.get("sourceObject", "") or "").strip()
        if so and so.lower() not in sources_lower:
            warnings.append(f"Subform '{cname}' references sourceObject '{so}' (not found as table/query).")

        sc = str(c.get("sourceControl", "") or "").strip()
        if sc and sc.lower() not in ctrl_names_low:
            errors.append(f"QR/Control '{cname}' references sourceControl '{sc}' which does not exist on this form.")

        srch = str(c.get("searchControl", "") or "").strip()
        if srch and srch.lower() not in ctrl_names_low:
            errors.append(f"TreeView '{cname}' references searchControl '{srch}' which does not exist on this form.")

        pr = str(c.get("printReportName", "") or "").strip()
        if pr and pr.lower() not in report_names_low:
            warnings.append(f"TreeView '{cname}' printReportName '{pr}' was not found in {EMBEDDED_APP_TABLE} reports.")

        checked_props = set()
        for _, (ev_prop, ev_suf) in _EVENT_NAME_MAP.items():
            if ev_prop in checked_props:
                continue
            checked_props.add(ev_prop)
            if c.get(ev_prop) == "[Event Procedure]":
                expected = f"{cname.lower()}_{ev_suf.lower()}"
                if expected not in mod_procs_low:
                    errors.append(f"Control '{cname}' event '{ev_prop}' expects procedure '{cname}_{ev_suf}' in module '{mod_name}'.")

    return {
        "success": True,
        "valid": len(errors) == 0,
        "storage": res.get("storage"),
        "object_name": d.get("name"),
        "object_type": "Report" if is_report else "Form",
        "errors_count": len(errors),
        "warnings_count": len(warnings),
        "errors": errors,
        "warnings": warnings
    }

