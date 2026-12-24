"""
OpenAccess Studio Native Named-Pipe JSON-RPC Bridge (v1.0)
Zero-dependency Windows Named Pipe client that communicates directly with
OpenAccessStudio_win64.exe --pipe (or OpenAccessStudio_win32.exe --pipe).

Works identically from 64-bit Python or 32-bit Python with 0% Microsoft Office,
ACE, Jet, pyodbc, or pywin32 dependencies.
"""

import atexit
import ctypes
import json
import logging
import os
import re
import secrets
import shutil
import struct
import subprocess
import sys
import threading
import time
from typing import Any, Dict, List, Optional, Tuple

logger = logging.getLogger("openaccess_core_bridge")

MAX_FRAME_BYTES = 16777216  # 16 MB (matches OpenAccessCore_v1.twin)
PIPE_ACCESS_DUPLEX = 0x00000003
PIPE_TYPE_BYTE = 0x00000000
PIPE_READMODE_BYTE = 0x00000000
PIPE_WAIT = 0x00000000
PIPE_REJECT_REMOTE_CLIENTS = 0x00000008
ERROR_PIPE_CONNECTED = 535
CREATE_NO_WINDOW = 0x08000000
INVALID_HANDLE_VALUE = ctypes.c_void_p(-1).value


class CoreBridgeError(RuntimeError):
    """Transport or lifecycle error communicating with OpenAccessStudio --pipe."""


class CoreRpcError(CoreBridgeError):
    """Structured error returned by OpenAccessCore JSON-RPC."""

    def __init__(self, code: str, message: str, native_code: int = 0, category: str = ""):
        self.code = code
        self.rpc_message = message
        self.native_code = native_code
        self.category = category
        super().__init__(f"[{code}] {message}" if code else message)


def _is_64bit_os() -> bool:
    if os.name != "nt":
        return sys.maxsize > 2**32
    return bool(
        os.environ.get("PROCESSOR_ARCHITEW6432")
        or "64" in os.environ.get("PROCESSOR_ARCHITECTURE", "")
    )


def find_openaccess_exe(explicit_path: Optional[str] = None) -> Optional[str]:
    """Locate OpenAccessStudio_win64.exe or OpenAccessStudio_win32.exe on Windows."""
    if explicit_path and os.path.isfile(explicit_path):
        return os.path.abspath(explicit_path)

    for env_key in ("OPENACCESS_EXE", "OPENACCESS_STUDIO_EXE"):
        env_val = os.environ.get(env_key, "").strip().strip('"')
        if env_val and os.path.isfile(env_val):
            return os.path.abspath(env_val)

    exe_names = (
        ("OpenAccessStudio_win64.exe", "OpenAccessStudio_win32.exe")
        if _is_64bit_os()
        else ("OpenAccessStudio_win32.exe", "OpenAccessStudio_win64.exe")
    )

    search_dirs: List[str] = []
    here = os.path.dirname(os.path.abspath(__file__))
    search_dirs.append(here)
    search_dirs.append(os.path.join(here, "bin"))

    for env_dir in ("ProgramFiles", "ProgramW6432", "ProgramFiles(x86)"):
        base = os.environ.get(env_dir)
        if base:
            search_dirs.append(os.path.join(base, "OpenAccess Studio"))
            search_dirs.append(os.path.join(base, "OpenAccessStudio"))

    local_app = os.environ.get("LOCALAPPDATA")
    if local_app:
        search_dirs.append(os.path.join(local_app, "Programs", "OpenAccess Studio"))
        search_dirs.append(os.path.join(local_app, "OpenAccess Studio"))

    # Common developer / portable locations
    search_dirs.extend([
        r"F:\NEW_MSACCESS\bin",
        r"C:\OpenAccess Studio",
        r"C:\OpenAccessStudio",
    ])

    seen = set()
    for d in search_dirs:
        norm_d = os.path.normcase(os.path.abspath(d))
        if norm_d in seen:
            continue
        seen.add(norm_d)
        for name in exe_names:
            cand = os.path.join(d, name)
            if os.path.isfile(cand):
                return os.path.abspath(cand)

    for name in exe_names:
        found = shutil.which(name)
        if found and os.path.isfile(found):
            return os.path.abspath(found)

    return None


def _get_kernel32():
    """Return a 64-bit-safe kernel32 WinDLL binding with explicit prototypes."""
    from ctypes import wintypes

    k32 = ctypes.WinDLL("kernel32", use_last_error=True)

    k32.CreateNamedPipeW.argtypes = [
        wintypes.LPCWSTR,
        wintypes.DWORD,
        wintypes.DWORD,
        wintypes.DWORD,
        wintypes.DWORD,
        wintypes.DWORD,
        wintypes.DWORD,
        ctypes.c_void_p,
    ]
    k32.CreateNamedPipeW.restype = wintypes.HANDLE

    k32.ConnectNamedPipe.argtypes = [wintypes.HANDLE, ctypes.c_void_p]
    k32.ConnectNamedPipe.restype = wintypes.BOOL

    k32.DisconnectNamedPipe.argtypes = [wintypes.HANDLE]
    k32.DisconnectNamedPipe.restype = wintypes.BOOL

    k32.ReadFile.argtypes = [
        wintypes.HANDLE,
        ctypes.c_void_p,
        wintypes.DWORD,
        ctypes.POINTER(wintypes.DWORD),
        ctypes.c_void_p,
    ]
    k32.ReadFile.restype = wintypes.BOOL

    k32.WriteFile.argtypes = [
        wintypes.HANDLE,
        ctypes.c_void_p,
        wintypes.DWORD,
        ctypes.POINTER(wintypes.DWORD),
        ctypes.c_void_p,
    ]
    k32.WriteFile.restype = wintypes.BOOL

    k32.FlushFileBuffers.argtypes = [wintypes.HANDLE]
    k32.FlushFileBuffers.restype = wintypes.BOOL

    k32.CloseHandle.argtypes = [wintypes.HANDLE]
    k32.CloseHandle.restype = wintypes.BOOL

    try:
        k32.CancelIoEx.argtypes = [wintypes.HANDLE, ctypes.c_void_p]
        k32.CancelIoEx.restype = wintypes.BOOL
    except AttributeError:
        pass

    return k32


class _WindowsNamedPipeTransport:
    """Low-level length-prefixed UTF-8 JSON Named Pipe transport for Windows."""

    def __init__(self, exe_path: str, connect_timeout: float = 15.0):
        if os.name != "nt":
            raise CoreBridgeError("Windows Named Pipe transport requires Windows.")
        self.exe_path = exe_path
        self.connect_timeout = connect_timeout
        self.k32 = _get_kernel32()
        self.h_pipe = None
        self.proc: Optional[subprocess.Popen] = None
        self.pipe_name = ""

    def start(self) -> None:
        token = secrets.token_hex(16)
        self.pipe_name = rf"\\.\pipe\OpenAccess.{token}"
        pipe_mode = PIPE_TYPE_BYTE | PIPE_READMODE_BYTE | PIPE_WAIT | PIPE_REJECT_REMOTE_CLIENTS

        h = self.k32.CreateNamedPipeW(
            self.pipe_name,
            PIPE_ACCESS_DUPLEX,
            pipe_mode,
            1,
            65536,
            65536,
            5000,
            None,
        )
        if not h or h == INVALID_HANDLE_VALUE:
            err = ctypes.get_last_error()
            raise CoreBridgeError(f"CreateNamedPipeW failed (Win32 error {err}).")
        self.h_pipe = h

        cmd = [
            self.exe_path,
            "--pipe",
            self.pipe_name,
            "--session",
            token,
            "--parent",
            str(os.getpid()),
        ]
        try:
            self.proc = subprocess.Popen(
                cmd,
                stdin=subprocess.DEVNULL,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                creationflags=CREATE_NO_WINDOW,
            )
        except Exception as exc:
            self.close()
            raise CoreBridgeError(f"Failed to launch '{self.exe_path}': {exc}") from exc

        connected = threading.Event()
        connect_err: List[int] = []

        def _wait_connect():
            ok = self.k32.ConnectNamedPipe(self.h_pipe, None)
            if not ok:
                err = ctypes.get_last_error()
                if err != ERROR_PIPE_CONNECTED:
                    connect_err.append(err)
            connected.set()

        t = threading.Thread(target=_wait_connect, daemon=True)
        t.start()

        deadline = time.monotonic() + self.connect_timeout
        while not connected.is_set():
            if self.proc.poll() is not None:
                try:
                    self.k32.CancelIoEx(self.h_pipe, None)
                except Exception:
                    pass
                self.close()
                raise CoreBridgeError(
                    f"OpenAccess Studio exited early (code {self.proc.returncode}) before connecting to pipe."
                )
            if time.monotonic() >= deadline:
                try:
                    self.k32.CancelIoEx(self.h_pipe, None)
                except Exception:
                    pass
                self.close()
                raise CoreBridgeError(
                    f"Timed out after {self.connect_timeout:.0f}s waiting for OpenAccess Studio to connect."
                )
            connected.wait(0.05)

        if connect_err:
            self.close()
            raise CoreBridgeError(f"ConnectNamedPipe failed (Win32 error {connect_err[0]}).")

    def is_alive(self) -> bool:
        return self.h_pipe is not None and self.proc is not None and self.proc.poll() is None

    def _read_exact(self, n: int) -> bytes:
        from ctypes import wintypes

        buf = bytearray()
        while len(buf) < n:
            remaining = n - len(buf)
            chunk = ctypes.create_string_buffer(remaining)
            read_bytes = wintypes.DWORD(0)
            ok = self.k32.ReadFile(
                self.h_pipe,
                chunk,
                remaining,
                ctypes.byref(read_bytes),
                None,
            )
            if not ok or read_bytes.value == 0:
                err = ctypes.get_last_error()
                raise CoreBridgeError(f"Named pipe read failed (Win32 error {err}).")
            buf.extend(chunk.raw[: read_bytes.value])
        return bytes(buf)

    def _write_exact(self, data: bytes) -> None:
        from ctypes import wintypes

        total = len(data)
        view = memoryview(data)
        written_total = 0
        while written_total < total:
            slice_bytes = bytes(view[written_total:])
            written = wintypes.DWORD(0)
            ok = self.k32.WriteFile(
                self.h_pipe,
                slice_bytes,
                len(slice_bytes),
                ctypes.byref(written),
                None,
            )
            if not ok or written.value == 0:
                err = ctypes.get_last_error()
                raise CoreBridgeError(f"Named pipe write failed (Win32 error {err}).")
            written_total += written.value

    def read_frame(self) -> Dict[str, Any]:
        hdr = self._read_exact(4)
        length = struct.unpack("<I", hdr)[0]
        if length == 0 or length > MAX_FRAME_BYTES:
            raise CoreBridgeError(f"Invalid frame length from OpenAccess Core: {length}")
        payload = self._read_exact(length)
        return json.loads(payload.decode("utf-8"))

    def write_frame(self, obj: Dict[str, Any]) -> None:
        raw = json.dumps(obj, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        if len(raw) > MAX_FRAME_BYTES:
            raise CoreBridgeError(f"Frame exceeds MAX_FRAME_BYTES ({len(raw)} > {MAX_FRAME_BYTES})")
        self._write_exact(struct.pack("<I", len(raw)) + raw)

    def close(self) -> None:
        if self.h_pipe is not None:
            try:
                self.k32.DisconnectNamedPipe(self.h_pipe)
            except Exception:
                pass
            try:
                self.k32.CloseHandle(self.h_pipe)
            except Exception:
                pass
            self.h_pipe = None
        if self.proc is not None:
            try:
                if self.proc.poll() is None:
                    self.proc.wait(timeout=2.0)
            except Exception:
                try:
                    self.proc.terminate()
                except Exception:
                    pass
            self.proc = None


class OpenAccessCoreClient:
    """Thread-safe JSON-RPC client for OpenAccessStudio_win64/win32.exe --pipe."""

    def __init__(self, exe_path: Optional[str] = None, transport_factory=None):
        self._explicit_exe = exe_path
        self._transport_factory = transport_factory
        self._transport = None
        self._lock = threading.RLock()
        self._seq = 0
        self._open_db_path: Optional[str] = None
        self._open_read_only: bool = True
        self._exe_in_use: Optional[str] = None

    @property
    def exe_path(self) -> Optional[str]:
        return self._exe_in_use or find_openaccess_exe(self._explicit_exe)

    def _ensure_connected(self) -> None:
        if self._transport is not None and self._transport.is_alive():
            return
        self._reset_transport()
        if self._transport_factory is not None:
            transport = self._transport_factory()
        else:
            exe = find_openaccess_exe(self._explicit_exe)
            if not exe:
                raise CoreBridgeError(
                    "OpenAccess Studio executable not found. Set OPENACCESS_EXE or install OpenAccess Studio."
                )
            self._exe_in_use = exe
            transport = _WindowsNamedPipeTransport(exe)
        transport.start()
        self._transport = transport

        # Handshake: Core sends core.hello -> Host replies host.hello
        hello = self._transport.read_frame()
        if hello.get("method") != "core.hello":
            logger.debug(f"Unexpected initial frame from Core: {hello.get('method')}")
        self._transport.write_frame(
            {
                "jsonrpc": "2.0",
                "method": "host.hello",
                "params": {"maxFrameBytes": MAX_FRAME_BYTES, "heartbeatMs": 5000},
            }
        )

    def _reset_transport(self) -> None:
        if self._transport is not None:
            try:
                self._transport.close()
            except Exception:
                pass
            self._transport = None
        self._open_db_path = None
        self._open_read_only = True

    def call(self, method: str, params: Optional[Dict[str, Any]] = None) -> Any:
        with self._lock:
            self._ensure_connected()
            self._seq += 1
            req_id = f"req_{self._seq}"
            op_id = f"op_{self._seq:06d}"
            req = {
                "jsonrpc": "2.0",
                "id": req_id,
                "method": method,
                "params": params or {},
                "meta": {"operationId": op_id, "apiVersion": 1},
            }
            try:
                self._transport.write_frame(req)
                while True:
                    frame = self._transport.read_frame()
                    if frame.get("id") == req_id:
                        result = frame.get("result") or {}
                        if not result.get("ok", False):
                            err = result.get("error") or {}
                            raise CoreRpcError(
                                code=str(err.get("code") or "RPC_ERROR"),
                                message=str(err.get("message") or "OpenAccess Core RPC failed."),
                                native_code=int(err.get("nativeCode") or 0),
                                category=str(err.get("category") or ""),
                            )
                        return result.get("data")
                    # Ignore unsolicited notifications (data.changed, app.changed, schema.changed, ui.*)
            except CoreRpcError:
                raise
            except Exception as exc:
                self._reset_transport()
                raise CoreBridgeError(f"OpenAccess Core RPC '{method}' failed: {exc}") from exc

    def ensure_open(self, db_path: str, read_only: bool = False) -> Dict[str, Any]:
        abs_path = os.path.abspath(db_path)
        norm = os.path.normcase(abs_path)
        with self._lock:
            self._ensure_connected()
            if (
                self._open_db_path == norm
                and (not self._open_read_only or read_only)
            ):
                return {"reused": True, "filePath": abs_path}
            if self._open_db_path is not None:
                try:
                    self.call("db.close", {})
                except Exception:
                    pass
                self._open_db_path = None
            data = self.call("db.open", {"filePath": abs_path, "readOnly": bool(read_only)})
            self._open_db_path = norm
            self._open_read_only = bool(read_only)
            return data or {}

    def close_db(self) -> bool:
        with self._lock:
            if self._transport is None or not self._transport.is_alive():
                self._open_db_path = None
                return False
            if self._open_db_path is None:
                return False
            try:
                self.call("db.close", {})
            except Exception:
                pass
            self._open_db_path = None
            self._open_read_only = True
            return True

    def shutdown(self) -> None:
        with self._lock:
            if self._transport is not None and self._transport.is_alive():
                try:
                    self._transport.write_frame(
                        {
                            "jsonrpc": "2.0",
                            "id": "host-shutdown",
                            "method": "core.shutdown",
                            "params": {},
                            "meta": {"operationId": "op_hostshut0001", "apiVersion": 1},
                        }
                    )
                except Exception:
                    pass
            self._reset_transport()

    # --- High-level Database Operations ---

    def list_tables(self, db_path: str, include_system: bool = False) -> List[Dict[str, Any]]:
        self.ensure_open(db_path, read_only=True)
        data = self.call("schema.listTables", {"includeSystem": bool(include_system)})
        return list((data or {}).get("tables") or [])

    def get_table(self, db_path: str, table_name: str) -> Dict[str, Any]:
        self.ensure_open(db_path, read_only=True)
        return self.call("schema.getTable", {"tableName": table_name}) or {}

    def list_queries(self, db_path: str) -> List[str]:
        self.ensure_open(db_path, read_only=True)
        data = self.call("query.list", {})
        return [str(q.get("name") or "") for q in ((data or {}).get("queries") or []) if q.get("name")]

    def get_query_def(self, db_path: str, query_name: str) -> Dict[str, Any]:
        self.ensure_open(db_path, read_only=True)
        return self.call("query.getDef", {"queryName": query_name}) or {}

    def save_query_def(self, db_path: str, query_name: str, sql: str) -> Dict[str, Any]:
        self.ensure_open(db_path, read_only=False)
        return self.call("query.saveDef", {"queryName": query_name, "sql": sql}) or {}

    def execute_command(self, db_path: str, sql: str) -> Dict[str, Any]:
        self.ensure_open(db_path, read_only=False)
        return self.call("query.executeCommand", {"sql": sql}) or {}

    def query_page(
        self,
        db_path: str,
        source: str,
        offset: int = 0,
        limit: int = 500,
        include_total: bool = False,
    ) -> Dict[str, Any]:
        self.ensure_open(db_path, read_only=True)
        return (
            self.call(
                "data.queryPage",
                {
                    "source": source,
                    "offset": int(offset),
                    "limit": int(limit),
                    "includeTotal": bool(include_total),
                },
            )
            or {}
        )

    def insert_row(self, db_path: str, table_name: str, fields: Dict[str, Any]) -> Dict[str, Any]:
        self.ensure_open(db_path, read_only=False)
        return self.call("data.insertRow", {"tableName": table_name, "fields": fields}) or {}

    def list_relations(self, db_path: str) -> List[Dict[str, Any]]:
        self.ensure_open(db_path, read_only=True)
        data = self.call("rel.list", {})
        return list((data or {}).get("relations") or [])

    def create_relation(
        self,
        db_path: str,
        name: str,
        table: str,
        foreign_table: str,
        fields: List[Dict[str, str]],
        attributes: int = 0,
    ) -> Dict[str, Any]:
        self.ensure_open(db_path, read_only=False)
        params: Dict[str, Any] = {
            "name": name,
            "table": table,
            "foreignTable": foreign_table,
            "attributes": int(attributes),
            "fields": fields,
        }
        if len(fields) == 1:
            params["field"] = fields[0]["name"]
            params["foreignField"] = fields[0]["foreignName"]
        return self.call("rel.create", params) or {}

    # --- High-level App Store Operations (USysOA_AppStore / USysOA_Snapshots) ---

    def app_list_objects(self, db_path: str, object_type: str = "") -> List[Dict[str, Any]]:
        self.ensure_open(db_path, read_only=True)
        data = self.call("app.listObjects", {"objectType": object_type})
        return list((data or {}).get("objects") or [])

    def app_get_form(self, db_path: str, form_name: str) -> Dict[str, Any]:
        self.ensure_open(db_path, read_only=True)
        return self.call("app.getForm", {"formName": form_name}) or {}

    def app_save_form(self, db_path: str, form_name: str, definition: Dict[str, Any]) -> Dict[str, Any]:
        self.ensure_open(db_path, read_only=False)
        return self.call("app.saveForm", {"formName": form_name, "definition": definition}) or {}

    def app_get_report(self, db_path: str, report_name: str) -> Dict[str, Any]:
        self.ensure_open(db_path, read_only=True)
        return self.call("app.getReport", {"reportName": report_name}) or {}

    def app_save_report(self, db_path: str, report_name: str, definition: Dict[str, Any]) -> Dict[str, Any]:
        self.ensure_open(db_path, read_only=False)
        return self.call("app.saveReport", {"reportName": report_name, "definition": definition}) or {}

    def app_get_module(self, db_path: str, module_name: str) -> Dict[str, Any]:
        self.ensure_open(db_path, read_only=True)
        return self.call("app.getModule", {"moduleName": module_name}) or {}

    def app_save_module(self, db_path: str, module_name: str, code: str) -> Dict[str, Any]:
        self.ensure_open(db_path, read_only=False)
        return self.call("app.saveModule", {"moduleName": module_name, "code": code}) or {}

    def app_delete_object(self, db_path: str, object_type: str, object_name: str) -> Dict[str, Any]:
        self.ensure_open(db_path, read_only=False)
        return self.call("app.deleteObject", {"objectType": object_type, "objectName": object_name}) or {}

    def app_get_config(self, db_path: str) -> Dict[str, Any]:
        self.ensure_open(db_path, read_only=True)
        return self.call("app.getConfig", {}) or {}

    def app_save_config(self, db_path: str, config: Dict[str, Any]) -> Dict[str, Any]:
        self.ensure_open(db_path, read_only=False)
        return self.call("app.saveConfig", {"config": config}) or {}

    def app_list_snapshots(self, db_path: str, object_type: str, object_name: str) -> List[Dict[str, Any]]:
        self.ensure_open(db_path, read_only=True)
        data = self.call("app.listSnapshots", {"objectType": object_type, "objectName": object_name})
        return list((data or {}).get("snapshots") or [])

    def app_restore_snapshot(
        self, db_path: str, object_type: str, object_name: str, snapshot_id: str
    ) -> Dict[str, Any]:
        self.ensure_open(db_path, read_only=False)
        return (
            self.call(
                "app.restoreSnapshot",
                {
                    "objectType": object_type,
                    "objectName": object_name,
                    "snapshotId": str(snapshot_id),
                },
            )
            or {}
        )


# --- DDL Foreign Key Splitter for OpenAccessCore ---

def _strip_ident(ident: str) -> str:
    s = ident.strip()
    if (s.startswith("[") and s.endswith("]")) or (s.startswith('"') and s.endswith('"')) or (s.startswith("`") and s.endswith("`")):
        return s[1:-1].strip()
    return s


def _split_top_level_commas(text: str) -> List[str]:
    parts: List[str] = []
    cur: List[str] = []
    depth = 0
    in_sq = False
    in_dq = False
    in_br = False
    for ch in text:
        if ch == "'" and not in_dq and not in_br:
            in_sq = not in_sq
        elif ch == '"' and not in_sq and not in_br:
            in_dq = not in_dq
        elif ch == "[" and not in_sq and not in_dq:
            in_br = True
        elif ch == "]" and in_br:
            in_br = False
        elif not in_sq and not in_dq and not in_br:
            if ch == "(":
                depth += 1
            elif ch == ")" and depth > 0:
                depth -= 1
            elif ch == "," and depth == 0:
                part = "".join(cur).strip()
                if part:
                    parts.append(part)
                cur = []
                continue
        cur.append(ch)
    tail = "".join(cur).strip()
    if tail:
        parts.append(tail)
    return parts


def _parse_fk_attributes(clause: str) -> int:
    attrs = 0
    if re.search(r"\bON\s+UPDATE\s+CASCADE\b", clause, re.IGNORECASE):
        attrs |= 256
    if re.search(r"\bON\s+DELETE\s+CASCADE\b", clause, re.IGNORECASE):
        attrs |= 4096
    return attrs


def parse_create_table_fks(table_name: str, schema: str) -> Tuple[str, List[Dict[str, Any]]]:
    """
    Split FOREIGN KEY (...) REFERENCES ... and inline REFERENCES constraints out of
    a CREATE TABLE column list so OpenAccessCore can execute the clean CREATE TABLE DDL
    and then register each relationship cleanly via rel.create.
    """
    items = _split_top_level_commas(schema)
    clean_items: List[str] = []
    fks: List[Dict[str, Any]] = []

    tbl_fk_re = re.compile(
        r"^(?:CONSTRAINT\s+(?P<cname>\[[^\]]+\]|[A-Za-z_][A-Za-z0-9_]*)\s+)?"
        r"FOREIGN\s+KEY\s*\((?P<fcols>[^)]+)\)\s*"
        r"REFERENCES\s+(?P<ptbl>\[[^\]]+\]|[A-Za-z_][A-Za-z0-9_]*)\s*"
        r"(?:\((?P<pcols>[^)]+)\))?(?P<tail>.*)$",
        re.IGNORECASE | re.DOTALL,
    )

    inline_ref_re = re.compile(
        r"\s+(?:CONSTRAINT\s+(?P<cname>\[[^\]]+\]|[A-Za-z_][A-Za-z0-9_]*)\s+)?"
        r"REFERENCES\s+(?P<ptbl>\[[^\]]+\]|[A-Za-z_][A-Za-z0-9_]*)\s*"
        r"(?:\((?P<pcols>[^)]+)\))?"
        r"(?:\s+ON\s+(?:DELETE|UPDATE)\s+(?:CASCADE|SET\s+NULL|NO\s+ACTION|RESTRICT))*",
        re.IGNORECASE,
    )

    for item in items:
        m = tbl_fk_re.match(item)
        if m:
            cname = _strip_ident(m.group("cname") or "")
            fcols = [_strip_ident(c) for c in m.group("fcols").split(",") if c.strip()]
            ptbl = _strip_ident(m.group("ptbl"))
            pcols_raw = m.group("pcols")
            pcols = [_strip_ident(c) for c in pcols_raw.split(",") if c.strip()] if pcols_raw else list(fcols)
            pairs = [{"name": pc, "foreignName": fc} for pc, fc in zip(pcols, fcols)]
            if pairs:
                fks.append(
                    {
                        "name": cname,
                        "table": ptbl,
                        "foreignTable": table_name,
                        "fields": pairs,
                        "attributes": _parse_fk_attributes(m.group("tail") or ""),
                    }
                )
            continue

        im = inline_ref_re.search(item)
        if im:
            col_match = re.match(r"^\s*(\[[^\]]+\]|[A-Za-z_][A-Za-z0-9_]*)", item)
            fcol = _strip_ident(col_match.group(1)) if col_match else ""
            ptbl = _strip_ident(im.group("ptbl"))
            pcols_raw = im.group("pcols")
            pcol = _strip_ident(pcols_raw.split(",")[0]) if pcols_raw else fcol
            cname = _strip_ident(im.group("cname") or "")
            if fcol and ptbl and pcol:
                fks.append(
                    {
                        "name": cname,
                        "table": ptbl,
                        "foreignTable": table_name,
                        "fields": [{"name": pcol, "foreignName": fcol}],
                        "attributes": _parse_fk_attributes(im.group(0)),
                    }
                )
            cleaned = (item[: im.start()] + item[im.end() :]).strip()
            if cleaned:
                clean_items.append(cleaned)
            continue

        clean_items.append(item)

    return ", ".join(clean_items), fks


# --- Global Singleton Bridge ---

_global_client: Optional[OpenAccessCoreClient] = None
_global_lock = threading.Lock()


def set_global_client(client: Optional[OpenAccessCoreClient]) -> None:
    """Override the global bridge client (useful for unit tests or custom transports)."""
    global _global_client
    with _global_lock:
        if _global_client is not None and _global_client is not client:
            try:
                _global_client.shutdown()
            except Exception:
                pass
        _global_client = client


def get_client() -> OpenAccessCoreClient:
    global _global_client
    with _global_lock:
        if _global_client is None:
            _global_client = OpenAccessCoreClient()
        return _global_client


def is_available() -> bool:
    """Return True if OpenAccess Studio --pipe bridge is available (or mocked for tests)."""
    with _global_lock:
        if _global_client is not None and _global_client._transport_factory is not None:
            return True
    if os.name != "nt":
        return False
    return find_openaccess_exe() is not None


def close_active_db() -> bool:
    """Release any open database file handle held by the background OpenAccess Core worker."""
    with _global_lock:
        if _global_client is None:
            return False
        return _global_client.close_db()


def shutdown_global_bridge() -> None:
    global _global_client
    with _global_lock:
        if _global_client is not None:
            try:
                _global_client.shutdown()
            except Exception:
                pass
            _global_client = None


atexit.register(shutdown_global_bridge)
