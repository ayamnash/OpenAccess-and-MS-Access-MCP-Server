"""
Database Knowledge Graph and Subgraph Context Engine for Microsoft Access & OpenAccess Studio.
Provides Graphify-like entity relationship graph extraction (Tables, Relations, Queries,
Forms, Reports, Modules — including native OA_SysAppStore objects), case-insensitive &
Unicode/Arabic-aware subgraph context querying for AI agents, and XSS-safe interactive
HTML visualization. Zero external graph library dependencies (pure Python).
"""

import os
import re
import json
import logging
from collections import deque, defaultdict
from typing import Dict, List, Any, Optional, Set

logger = logging.getLogger(__name__)

# DAO Field Data Type Mapping constants
DAO_DATA_TYPES = {
    1: "Boolean (Yes/No)",
    2: "Byte",
    3: "Integer",
    4: "Long Integer",
    5: "Currency",
    6: "Single",
    7: "Double",
    8: "Date/Time",
    9: "Binary",
    10: "Text",
    11: "Long Binary (OLE Object)",
    12: "Memo (Long Text)",
    15: "GUID",
    16: "BigInt",
    17: "VarNumeric",
    18: "Char",
    19: "Numeric",
    20: "Decimal",
    22: "Time",
    23: "TimeStamp",
}

# DAO Field Attribute Flags
DB_AUTO_INCR_FIELD = 16

INTERNAL_TABLE_PREFIXES = ("msys", "usys", "~", "oa_sys")
PROTECTED_ENC_PREFIX = "OAENC1:"


def _is_internal_table(name: str) -> bool:
    low = (name or "").strip().lower()
    return any(low.startswith(p) for p in INTERNAL_TABLE_PREFIXES)


def _clean_sql_for_tables(sql: str) -> List[str]:
    """Extract table and saved query names referenced in FROM / JOIN clauses (Unicode & Arabic safe)."""
    if not sql:
        return []
    seen_lower: Dict[str, str] = {}

    # Match [Bracketed Name] or unbracketed Unicode identifier after FROM / JOIN
    pattern = r'\b(?:FROM|JOIN)\s+(?:\[([^\]]+)\]|([^\s,;()\[\]]+))'
    matches = re.findall(pattern, sql, re.IGNORECASE)
    for m in matches:
        t = (m[0] if m[0] else m[1]).strip()
        if not t:
            continue
        # Strip schema prefix if present (e.g. dbo.Table)
        if "." in t and not m[0]:
            t = t.split(".")[-1].strip()
        low = t.lower()
        if low in ("select", "where", "inner", "left", "right", "outer", "on"):
            continue
        if not _is_internal_table(t) and low not in seen_lower:
            seen_lower[low] = t

    return sorted(seen_lower.values(), key=lambda s: s.lower())


class AccessGraphEngine:
    """Extracts, indexes, analyzes, and visualizes MS Access & OpenAccess Studio structures."""

    def __init__(self, db_path: str):
        self.db_path = db_path
        self.nodes: Dict[str, Dict[str, Any]] = {}
        self.edges: List[Dict[str, Any]] = []
        self.adjacency: Dict[str, Set[str]] = defaultdict(set)
        self.table_schemas: Dict[str, Dict[str, Any]] = {}
        # Case-insensitive index: (node_type, lower_name) -> canonical node_id
        self._node_index: Dict[tuple, str] = {}
        self._edge_keys: Set[tuple] = set()

    def _register_node(self, node: Dict[str, Any]) -> str:
        nid = node["id"]
        ntype = str(node.get("type", "")).lower()
        oname = str(node.get("object_name") or node.get("label") or "").strip()
        self.nodes[nid] = node
        if ntype and oname:
            self._node_index[(ntype, oname.lower())] = nid
        return nid

    def _find_node(self, node_type: str, object_name: str) -> Optional[str]:
        if not object_name:
            return None
        return self._node_index.get((node_type.lower(), object_name.strip().lower()))

    def _find_source_node(self, source_name: str) -> Optional[str]:
        """Resolve a table or saved query name case-insensitively."""
        if not source_name:
            return None
        low = source_name.strip().lower()
        return self._node_index.get(("table", low)) or self._node_index.get(("query", low))

    def _add_edge(self, edge: Dict[str, Any]) -> None:
        src = edge["source"]
        dst = edge["target"]
        etype = edge.get("type", "")
        lbl = edge.get("label", "")
        if src == dst:
            return
        dedup_key = (src, dst, etype, lbl)
        if dedup_key in self._edge_keys:
            return
        self._edge_keys.add(dedup_key)
        self.edges.append(edge)
        self.adjacency[src].add(dst)
        self.adjacency[dst].add(src)

    @classmethod
    def from_graphify_json(cls, json_path: str) -> "AccessGraphEngine":
        """Instantly load a Knowledge Graph from an existing graph.json file."""
        with open(json_path, "r", encoding="utf-8") as f:
            data = json.load(f)

        db_name = data.get("database", os.path.basename(json_path))
        engine = cls(db_path=db_name)

        for node in data.get("nodes", []):
            engine._register_node(node)
            if node.get("type") == "table":
                tname = node.get("object_name") or node.get("label")
                engine.table_schemas[tname] = {
                    "name": tname,
                    "fields": node.get("fields", []),
                    "pk": node.get("pk", [])
                }

        for edge in data.get("edges", []):
            engine._add_edge(edge)

        return engine

    def extract_from_dao(self, dao_source) -> None:
        """Extract full schema, relations, queries, forms, reports, modules, and OA_SysAppStore via DAO."""
        if hasattr(dao_source, "CurrentDb"):
            dao = dao_source.CurrentDb()
        else:
            dao = dao_source

        # 1. Extract User Tables and Columns
        for tbl in dao.TableDefs:
            tname = tbl.Name
            if _is_internal_table(tname):
                continue

            fields_list = []
            pk_fields = set()

            try:
                for idx in tbl.Indexes:
                    if idx.Primary:
                        for f in idx.Fields:
                            pk_fields.add(f.Name)
            except Exception as e:
                logger.debug(f"Could not read indexes for table {tname}: {e}")

            for fld in tbl.Fields:
                is_autonumber = False
                try:
                    is_autonumber = bool(fld.Attributes & DB_AUTO_INCR_FIELD)
                except Exception:
                    pass

                type_code = fld.Type
                type_name = DAO_DATA_TYPES.get(type_code, f"Type({type_code})")
                if is_autonumber:
                    type_name = "AutoNumber (Counter)"

                is_pk = fld.Name in pk_fields
                is_required = False
                try:
                    is_required = bool(fld.Required)
                except Exception:
                    pass

                fields_list.append({
                    "name": fld.Name,
                    "type": type_name,
                    "type_code": type_code,
                    "size": getattr(fld, "Size", 0),
                    "is_pk": is_pk,
                    "is_autonumber": is_autonumber,
                    "required": is_required
                })

            rec_cnt = 0
            try:
                rec_cnt = getattr(tbl, "RecordCount", 0)
            except Exception:
                pass

            self.table_schemas[tname] = {
                "name": tname,
                "fields": fields_list,
                "record_count": rec_cnt,
                "pk": list(pk_fields)
            }

            self._register_node({
                "id": f"table:{tname}",
                "label": tname,
                "type": "table",
                "object_name": tname,
                "fields": fields_list,
                "field_count": len(fields_list),
                "pk": list(pk_fields),
                "record_count": rec_cnt
            })

        # 2. Extract Relationships (case-insensitive node matching)
        for rel in dao.Relations:
            rname = rel.Name
            primary_tbl = rel.Table
            foreign_tbl = rel.ForeignTable

            if _is_internal_table(primary_tbl) or _is_internal_table(foreign_tbl):
                continue

            field_pairs = []
            try:
                for rfld in rel.Fields:
                    field_pairs.append({
                        "primary_field": rfld.Name,
                        "foreign_field": rfld.ForeignName
                    })
            except Exception as e:
                logger.debug(f"Error reading relation fields for {rname}: {e}")

            attr = getattr(rel, "Attributes", 0)
            cascade_update = bool(attr & 256)
            cascade_delete = bool(attr & 4096)
            unique = bool(attr & 1)

            src_node = self._find_node("table", primary_tbl)
            dst_node = self._find_node("table", foreign_tbl)

            if src_node and dst_node:
                edge_label = ", ".join(f"{p['primary_field']} = {p['foreign_field']}" for p in field_pairs)
                self._add_edge({
                    "source": src_node,
                    "target": dst_node,
                    "type": "FOREIGN_KEY",
                    "label": edge_label or "Relationship",
                    "relation_name": rname,
                    "field_pairs": field_pairs,
                    "cascade_update": cascade_update,
                    "cascade_delete": cascade_delete,
                    "unique": unique,
                    "cardinality": "1:1" if unique else "1:N"
                })

        # 3. Infer missing Foreign Keys
        self._infer_missing_foreign_keys()

        # 4. Extract Saved Queries (two-pass so Query -> Query links are resolved!)
        query_refs_pending: List[tuple] = []
        for qdf in dao.QueryDefs:
            qname = qdf.Name
            if qname.startswith("~"):
                continue

            sql_text = getattr(qdf, "SQL", "").strip()
            referenced = _clean_sql_for_tables(sql_text)
            node_id = f"query:{qname}"
            self._register_node({
                "id": node_id,
                "label": qname,
                "type": "query",
                "object_name": qname,
                "sql": sql_text,
                "referenced_tables": referenced
            })
            query_refs_pending.append((node_id, referenced))

        for q_node_id, referenced in query_refs_pending:
            for ref_name in referenced:
                tbl_node = self._find_node("table", ref_name)
                if tbl_node:
                    self._add_edge({
                        "source": q_node_id,
                        "target": tbl_node,
                        "type": "QUERIES_TABLE",
                        "label": "Reads From"
                    })
                    continue
                qry_node = self._find_node("query", ref_name)
                if qry_node and qry_node != q_node_id:
                    self._add_edge({
                        "source": q_node_id,
                        "target": qry_node,
                        "type": "QUERIES_QUERY",
                        "label": "Reads Query"
                    })

        # 5. Extract Native MS Access Forms / Reports / Modules
        try:
            if hasattr(dao, "Containers"):
                for doc in dao.Containers("Forms").Documents:
                    self._register_node({
                        "id": f"form:{doc.Name}",
                        "label": doc.Name,
                        "type": "form",
                        "object_name": doc.Name,
                        "storage": "msaccess"
                    })
            elif hasattr(dao_source, "CurrentProject"):
                for form in dao_source.CurrentProject.AllForms:
                    self._register_node({
                        "id": f"form:{form.Name}",
                        "label": form.Name,
                        "type": "form",
                        "object_name": form.Name,
                        "storage": "msaccess"
                    })
        except Exception as e:
            logger.debug(f"Could not read forms collection: {e}")

        try:
            if hasattr(dao, "Containers"):
                for doc in dao.Containers("Reports").Documents:
                    self._register_node({
                        "id": f"report:{doc.Name}",
                        "label": doc.Name,
                        "type": "report",
                        "object_name": doc.Name,
                        "storage": "msaccess"
                    })
            elif hasattr(dao_source, "CurrentProject"):
                for rep in dao_source.CurrentProject.AllReports:
                    self._register_node({
                        "id": f"report:{rep.Name}",
                        "label": rep.Name,
                        "type": "report",
                        "object_name": rep.Name,
                        "storage": "msaccess"
                    })
        except Exception as e:
            logger.debug(f"Could not read reports collection: {e}")

        try:
            if hasattr(dao, "Containers"):
                for doc in dao.Containers("Modules").Documents:
                    self._register_node({
                        "id": f"module:{doc.Name}",
                        "label": doc.Name,
                        "type": "module",
                        "object_name": doc.Name,
                        "module_type": "Standard",
                        "line_count": 0,
                        "storage": "msaccess"
                    })
            elif hasattr(dao_source, "VBE"):
                vbe_proj = dao_source.VBE.VBProjects(1)
                for i in range(1, vbe_proj.VBComponents.Count + 1):
                    comp = vbe_proj.VBComponents(i)
                    mname = comp.Name
                    mtype = {1: "Standard", 2: "Class", 3: "Form", 100: "Document"}.get(comp.Type, "Module")
                    line_count = comp.CodeModule.CountOfLines if comp.CodeModule else 0
                    self._register_node({
                        "id": f"module:{mname}",
                        "label": mname,
                        "type": "module",
                        "object_name": mname,
                        "module_type": mtype,
                        "line_count": line_count,
                        "storage": "msaccess"
                    })
        except Exception as e:
            logger.debug(f"Could not read VBA components: {e}")

        # 6. Extract OpenAccess Studio objects from OA_SysAppStore (with real RecordSource/RowSource/Module edges!)
        self._extract_oa_app_store_from_dao(dao)

    def _extract_oa_app_store_from_dao(self, dao) -> None:
        """Read OpenAccess Studio Forms, Reports & Modules from USysOA_AppStore (or legacy store) via DAO."""
        rows = []
        store_name = "USysOA_AppStore"
        for tbl_name in ("USysOA_AppStore", "OA_SysAppStore", "~OAApplicationStore"):
            try:
                rs = dao.OpenRecordset(tbl_name)
                try:
                    while not rs.EOF:
                        otype = str(rs.Fields("ObjType").Value or "").strip()
                        oname = str(rs.Fields("ObjName").Value or "").strip()
                        payload = str(rs.Fields("Payload").Value or "")
                        if otype and oname:
                            rows.append((otype, oname, payload))
                        rs.MoveNext()
                finally:
                    rs.Close()
                store_name = tbl_name
                break
            except Exception:
                continue
        if rows:
            self._ingest_oa_app_store_rows(rows, storage_name=store_name)

    def extract_oa_app_store_from_pyodbc(self, pyodbc_conn) -> None:
        """Read OpenAccess Studio Forms, Reports & Modules from USysOA_AppStore (or legacy store) via pyodbc."""
        rows = []
        store_name = "USysOA_AppStore"
        cursor = pyodbc_conn.cursor()
        for tbl_name in ("USysOA_AppStore", "OA_SysAppStore", "~OAApplicationStore"):
            try:
                cursor.execute(f"SELECT [ObjType], [ObjName], [Payload] FROM [{tbl_name}]")
                for r in cursor.fetchall():
                    otype = str(r[0] or "").strip()
                    oname = str(r[1] or "").strip()
                    payload = str(r[2] or "")
                    if otype and oname:
                        rows.append((otype, oname, payload))
                store_name = tbl_name
                break
            except Exception:
                continue
        if rows:
            self._ingest_oa_app_store_rows(rows, storage_name=store_name)

    def _ingest_oa_app_store_rows(self, rows: List[tuple], storage_name: str = "USysOA_AppStore") -> None:
        """Parse USysOA_AppStore payloads and connect Forms/Reports to Tables, Queries, and Modules."""
        pending_links: List[tuple] = []

        for otype, oname, payload in rows:
            t_low = otype.lower()
            if t_low == "config" or payload.startswith(PROTECTED_ENC_PREFIX):
                continue

            if t_low == "module":
                line_cnt = len(payload.splitlines()) if payload else 0
                self._register_node({
                    "id": f"module:{oname}",
                    "label": oname,
                    "type": "module",
                    "object_name": oname,
                    "module_type": "OpenAccess VBA",
                    "line_count": line_cnt,
                    "storage": storage_name
                })
                continue

            if t_low in ("form", "report"):
                try:
                    definition = json.loads(payload) if payload.strip().startswith("{") else {}
                except Exception:
                    definition = {}

                rec_src = str(definition.get("recordSource", "") or "").strip()
                mod_name = str(definition.get("moduleName", "") or "").strip()
                controls = definition.get("controls", []) if isinstance(definition.get("controls"), list) else []

                node_id = f"{t_low}:{oname}"
                self._register_node({
                    "id": node_id,
                    "label": oname,
                    "type": t_low,
                    "object_name": oname,
                    "record_source": rec_src,
                    "controls_count": len(controls),
                    "storage": storage_name
                })

                if rec_src:
                    pending_links.append((node_id, "source", rec_src, "RecordSource"))
                if mod_name:
                    pending_links.append((node_id, "module", mod_name, "CodeBehind"))

                for ctrl in controls:
                    if not isinstance(ctrl, dict):
                        continue
                    rs = str(ctrl.get("rowSource", "") or "").strip()
                    if rs and str(ctrl.get("rowSourceType", "Table/Query")) != "Value List":
                        pending_links.append((node_id, "source", rs, f"RowSource ({ctrl.get('name', '')})"))
                    so = str(ctrl.get("sourceObject", "") or "").strip()
                    if so:
                        pending_links.append((node_id, "source", so, f"Subform ({ctrl.get('name', '')})"))
                    pr = str(ctrl.get("printReportName", "") or "").strip()
                    if pr:
                        pending_links.append((node_id, "report", pr, "PrintTreeReport"))

        # Resolve all pending edges
        for src_id, kind, target_name, lbl in pending_links:
            if kind == "module":
                mod_nid = self._find_node("module", target_name)
                if mod_nid:
                    self._add_edge({"source": src_id, "target": mod_nid, "type": "HAS_MODULE", "label": lbl})
            elif kind == "report":
                rep_nid = self._find_node("report", target_name)
                if rep_nid:
                    self._add_edge({"source": src_id, "target": rep_nid, "type": "OPENS_REPORT", "label": lbl})
            elif kind == "source":
                if re.match(r'^\s*SELECT\b', target_name, re.IGNORECASE):
                    for ref in _clean_sql_for_tables(target_name):
                        tgt = self._find_source_node(ref)
                        if tgt:
                            self._add_edge({"source": src_id, "target": tgt, "type": "USES_SOURCE", "label": lbl})
                else:
                    tgt = self._find_source_node(target_name)
                    if tgt:
                        self._add_edge({"source": src_id, "target": tgt, "type": "USES_SOURCE", "label": lbl})

    def extract_from_core(self, core_client, db_path: str) -> None:
        """Primary native extraction via OpenAccess Studio --pipe JSON-RPC (0% Office/ODBC)."""
        raw_tables = core_client.list_tables(db_path, include_system=False)
        tables = [str(t.get("name") or "") for t in raw_tables if t.get("name") and not _is_internal_table(str(t.get("name")))]

        for tname in tables:
            fields_list = []
            pk_fields = set()
            try:
                tinfo = core_client.get_table(db_path, tname)
                pk_fields = set(str(p) for p in (tinfo.get("primaryKey") or []) if p)
                for col in (tinfo.get("columns") or []):
                    cname = str(col.get("name") or "")
                    ctype = str(col.get("dataType") or "TEXT")
                    is_pk = cname in pk_fields
                    is_auto = bool(col.get("autoNumber")) or ("COUNTER" in ctype.upper())
                    fields_list.append({
                        "name": cname,
                        "type": ctype,
                        "is_pk": is_pk,
                        "is_autonumber": is_auto,
                        "required": not bool(col.get("nullable", True)),
                    })
            except Exception as e:
                logger.debug(f"Core get_table failed for {tname}: {e}")

            self.table_schemas[tname] = {
                "name": tname,
                "fields": fields_list,
                "pk": list(pk_fields),
            }
            self._register_node({
                "id": f"table:{tname}",
                "label": tname,
                "type": "table",
                "object_name": tname,
                "fields": fields_list,
                "field_count": len(fields_list),
                "pk": list(pk_fields),
            })

        # Relations via OpenAccess Core rel.list
        try:
            for rel in core_client.list_relations(db_path):
                ptbl = str(rel.get("table") or "")
                ftbl = str(rel.get("foreignTable") or "")
                src_node = self._find_node("table", ptbl)
                dst_node = self._find_node("table", ftbl)
                if not src_node or not dst_node:
                    continue
                fpairs = []
                labels = []
                for fld in (rel.get("fields") or []):
                    pcol = str(fld.get("name") or "")
                    fcol = str(fld.get("foreignName") or "")
                    if pcol and fcol:
                        fpairs.append({"primary_field": pcol, "foreign_field": fcol})
                        labels.append(f"{pcol} = {fcol}")
                if fpairs:
                    self._add_edge({
                        "source": src_node,
                        "target": dst_node,
                        "type": "FOREIGN_KEY",
                        "label": ", ".join(labels),
                        "field_pairs": fpairs,
                        "cardinality": "1:N",
                    })
        except Exception as e:
            logger.debug(f"Core list_relations warning: {e}")

        # Saved queries with full SQL via query.list + query.getDef
        try:
            for qname in core_client.list_queries(db_path):
                if _is_internal_table(qname):
                    continue
                sql_text = ""
                try:
                    qdef = core_client.get_query_def(db_path, qname)
                    sql_text = str(qdef.get("sql") or "")
                except Exception:
                    pass
                ref_tables = _clean_sql_for_tables(sql_text) if sql_text else []
                q_node_id = f"query:{qname}"
                self._register_node({
                    "id": q_node_id,
                    "label": qname,
                    "type": "query",
                    "object_name": qname,
                    "sql": sql_text,
                    "referenced_tables": ref_tables,
                })
                for rt in ref_tables:
                    target = self._find_node("table", rt) or self._find_node("query", rt)
                    if target and target != q_node_id:
                        self._add_edge({
                            "source": q_node_id,
                            "target": target,
                            "type": "QUERIES_TABLE",
                            "label": "queries",
                        })
        except Exception as e:
            logger.debug(f"Core list_queries warning: {e}")

        self._infer_missing_foreign_keys()

        # OpenAccess App Store objects (Forms, Reports, Modules)
        rows = []
        try:
            for obj in core_client.app_list_objects(db_path, ""):
                otype = str(obj.get("type") or "").strip()
                oname = str(obj.get("name") or "").strip()
                if not otype or not oname:
                    continue
                tl = otype.lower()
                try:
                    if tl == "form":
                        res = core_client.app_get_form(db_path, oname)
                        rows.append(("Form", oname, json.dumps(res.get("definition") or {}, ensure_ascii=False)))
                    elif tl == "report":
                        res = core_client.app_get_report(db_path, oname)
                        rows.append(("Report", oname, json.dumps(res.get("definition") or {}, ensure_ascii=False)))
                    elif tl == "module":
                        res = core_client.app_get_module(db_path, oname)
                        rows.append(("Module", oname, str(res.get("code") or "")))
                except Exception:
                    pass
        except Exception as e:
            logger.debug(f"Core app_list_objects warning: {e}")

        if rows:
            self._ingest_oa_app_store_rows(rows, storage_name="USysOA_AppStore")

    def extract_from_pyodbc(self, pyodbc_conn) -> None:
        """Fallback extraction using ODBC driver when COM is not active."""
        cursor = pyodbc_conn.cursor()

        tables = [row.table_name for row in cursor.tables(tableType='TABLE') if not _is_internal_table(row.table_name)]

        for tname in tables:
            fields_list = []
            pk_fields = set()

            try:
                for pk_row in cursor.primaryKeys(table=tname):
                    pk_fields.add(pk_row.column_name)
            except Exception:
                pass

            try:
                for col_row in cursor.columns(table=tname):
                    cname = col_row.column_name
                    ctype = col_row.type_name
                    is_pk = cname in pk_fields
                    is_autonumber = "COUNTER" in str(ctype).upper() or "AUTOINCREMENT" in str(ctype).upper()
                    fields_list.append({
                        "name": cname,
                        "type": ctype,
                        "is_pk": is_pk,
                        "is_autonumber": is_autonumber,
                        "required": bool(col_row.nullable == 0)
                    })
            except Exception as e:
                logger.debug(f"Error reading columns for {tname}: {e}")

            self.table_schemas[tname] = {
                "name": tname,
                "fields": fields_list,
                "pk": list(pk_fields)
            }

            self._register_node({
                "id": f"table:{tname}",
                "label": tname,
                "type": "table",
                "object_name": tname,
                "fields": fields_list,
                "field_count": len(fields_list),
                "pk": list(pk_fields)
            })

        # Foreign keys via ODBC
        for tname in tables:
            try:
                for fk_row in cursor.foreignKeys(foreignTable=tname):
                    ptbl = fk_row.pktable_name
                    pcol = fk_row.pkcolumn_name
                    fcol = fk_row.fkcolumn_name

                    src_node = self._find_node("table", ptbl)
                    dst_node = self._find_node("table", tname)
                    if src_node and dst_node:
                        self._add_edge({
                            "source": src_node,
                            "target": dst_node,
                            "type": "FOREIGN_KEY",
                            "label": f"{pcol} = {fcol}",
                            "field_pairs": [{"primary_field": pcol, "foreign_field": fcol}],
                            "cardinality": "1:N"
                        })
            except Exception:
                pass

        # Saved views/queries via ODBC
        try:
            views = [row.table_name for row in cursor.tables(tableType='VIEW') if not _is_internal_table(row.table_name)]
            for vname in views:
                self._register_node({
                    "id": f"query:{vname}",
                    "label": vname,
                    "type": "query",
                    "object_name": vname,
                    "sql": "",
                    "referenced_tables": []
                })
        except Exception:
            pass

        self._infer_missing_foreign_keys()
        self.extract_oa_app_store_from_pyodbc(pyodbc_conn)

    def _infer_missing_foreign_keys(self) -> None:
        """Heuristic discovery of relationships between tables based on naming conventions."""
        existing_pairs = set()
        for edge in self.edges:
            if edge.get("type") == "FOREIGN_KEY":
                existing_pairs.add((edge["source"], edge["target"]))
                existing_pairs.add((edge["target"], edge["source"]))

        table_names = list(self.table_schemas.keys())
        for i, t1 in enumerate(table_names):
            t1_schema = self.table_schemas[t1]
            t1_pks = t1_schema.get("pk", [])
            t1_node = self._find_node("table", t1)
            if not t1_node:
                continue

            for j, t2 in enumerate(table_names):
                if i == j:
                    continue
                t2_node = self._find_node("table", t2)
                if not t2_node or (t1_node, t2_node) in existing_pairs:
                    continue

                t2_schema = self.table_schemas[t2]
                singular_t1 = t1[:-1] if len(t1) > 2 and t1[-1] in ("s", "S") else t1
                bare_t1 = re.sub(r'^tbl_?', '', singular_t1, flags=re.IGNORECASE)
                potential_fk_names = {
                    f"{t1}id".lower(), f"{t1}_id".lower(),
                    f"{singular_t1}id".lower(), f"{singular_t1}_id".lower(),
                    f"{bare_t1}id".lower(), f"{bare_t1}_id".lower(),
                }

                for f in t2_schema.get("fields", []):
                    if f["name"].lower() in potential_fk_names:
                        matched_pk = t1_pks[0] if t1_pks else "ID"
                        for t1_f in t1_schema.get("fields", []):
                            if t1_f["name"].lower() in ("id", f"{t1.lower()}id", f"{singular_t1.lower()}id", f"{bare_t1.lower()}id"):
                                matched_pk = t1_f["name"]
                                break

                        self._add_edge({
                            "source": t1_node,
                            "target": t2_node,
                            "type": "FOREIGN_KEY",
                            "label": f"{matched_pk} = {f['name']} (Inferred)",
                            "field_pairs": [{"primary_field": matched_pk, "foreign_field": f["name"]}],
                            "inferred": True,
                            "cardinality": "1:N"
                        })
                        existing_pairs.add((t1_node, t2_node))
                        break

    def compute_metrics_and_communities(self) -> Dict[str, Any]:
        """Compute degrees, identify hub nodes, and detect connected communities."""
        for nid in self.nodes:
            self.nodes[nid]["degree"] = len(self.adjacency.get(nid, set()))

        table_nodes = [n for n in self.nodes.values() if n["type"] == "table"]
        sorted_tables = sorted(table_nodes, key=lambda x: x.get("degree", 0), reverse=True)
        god_nodes = [t["object_name"] for t in sorted_tables if t.get("degree", 0) >= 2][:5]

        visited = set()
        communities = {}
        comm_id = 0

        for nid in self.nodes:
            if nid not in visited:
                queue = deque([nid])
                visited.add(nid)
                comp = []
                while queue:
                    curr = queue.popleft()
                    comp.append(curr)
                    for neighbor in self.adjacency.get(curr, set()):
                        if neighbor not in visited:
                            visited.add(neighbor)
                            queue.append(neighbor)
                communities[comm_id] = comp
                for member in comp:
                    self.nodes[member]["community"] = comm_id
                comm_id += 1

        return {
            "god_nodes": god_nodes,
            "communities_count": len(communities),
            "total_nodes": len(self.nodes),
            "total_edges": len(self.edges)
        }

    def get_subgraph_context(
        self,
        task_description: str,
        relevant_tables: Optional[str] = None,
        depth: int = 1,
        token_budget: int = 1500
    ) -> str:
        """
        Produce a compact, high-density schema cheat sheet for AI operations.
        Supports English and Arabic keywords/identifiers.
        """
        stop_words = {
            "the", "and", "for", "with", "add", "edit", "insert", "update", "delete",
            "table", "from", "into", "records", "data", "select", "where", "show",
            "على", "من", "في", "الى", "إلى", "عن", "مع", "جدول", "بيانات", "تعديل", "إضافة", "حذف"
        }

        keywords: Set[str] = set()
        if relevant_tables:
            for t in relevant_tables.split(","):
                t_clean = t.strip().lower()
                if t_clean:
                    keywords.add(t_clean)

        # Unicode-aware tokenization (supports English, Arabic, numbers, underscores)
        clean_words = re.findall(r'\w+', (task_description or "").lower(), re.UNICODE)
        for w in clean_words:
            if len(w) > 2 and w not in stop_words:
                keywords.add(w)

        scores: Dict[str, int] = {}
        for nid, node in self.nodes.items():
            name = str(node.get("object_name", "")).lower()
            score = 0
            for kw in keywords:
                if kw == name:
                    score += 50
                elif kw in name:
                    score += 20

            if node["type"] == "table":
                for fld in node.get("fields", []):
                    fname = str(fld.get("name", "")).lower()
                    for kw in keywords:
                        if kw == fname:
                            score += 15
                        elif kw in fname:
                            score += 5

            if score > 0:
                scores[nid] = score

        if not scores:
            for nid, node in self.nodes.items():
                if node["type"] == "table":
                    scores[nid] = 1

        sorted_seeds = sorted(scores.items(), key=lambda x: x[1], reverse=True)
        core_nodes = {item[0] for item in sorted_seeds[:5]}

        expanded_nodes = set(core_nodes)
        for _ in range(max(0, int(depth))):
            current_layer = list(expanded_nodes)
            for curr in current_layer:
                for neighbor in self.adjacency.get(curr, set()):
                    expanded_nodes.add(neighbor)

        selected_tables = [nid for nid in expanded_nodes if self.nodes.get(nid, {}).get("type") == "table"]
        selected_queries = [nid for nid in expanded_nodes if self.nodes.get(nid, {}).get("type") == "query"]
        selected_ui = [nid for nid in expanded_nodes if self.nodes.get(nid, {}).get("type") in ("form", "report")]

        relevant_edges = [
            edge for edge in self.edges
            if edge["source"] in expanded_nodes and edge["target"] in expanded_nodes
        ]

        lines = [
            "### Targeted Database Schema Context (Graph Subgraph)",
            f"**Focused Tables ({len(selected_tables)})** | Target Task: *{task_description}*\n"
        ]

        if relevant_edges:
            lines.append("#### Active Relationships & Dependencies:")
            for edge in relevant_edges:
                src_tbl = self.nodes.get(edge["source"], {}).get("object_name", edge["source"])
                dst_tbl = self.nodes.get(edge["target"], {}).get("object_name", edge["target"])
                lbl = edge.get("label", "")
                etype = edge.get("type", "")
                card = edge.get("cardinality", etype)
                inferred = " *(Inferred)*" if edge.get("inferred") else ""
                lines.append(f"- **{src_tbl}** --[{card}]--> **{dst_tbl}**: `{lbl}`{inferred}")
            lines.append("")

        lines.append("#### Table Definitions & Constraints:")
        for t_nid in selected_tables:
            node = self.nodes[t_nid]
            tname = node["object_name"]
            fields = node.get("fields", [])
            pk = node.get("pk", [])

            lines.append(f"**Table: `[{tname}]`** (Primary Key: `{', '.join(pk) if pk else 'None'}`)")
            field_defs = []
            for f in fields:
                flags = []
                if f.get("is_pk"):
                    flags.append("PK")
                if f.get("is_autonumber"):
                    flags.append("AutoNumber - DO NOT INSERT")
                if f.get("required") and not f.get("is_autonumber"):
                    flags.append("Required")
                flag_str = f" [{', '.join(flags)}]" if flags else ""
                field_defs.append(f"  - `{f['name']}`: {f['type']}{flag_str}")
            lines.append("\n".join(field_defs))
            lines.append("")

        if selected_queries:
            lines.append("#### Connected Saved Queries:")
            for q_nid in selected_queries[:4]:
                qnode = self.nodes[q_nid]
                qname = qnode["object_name"]
                sql = qnode.get("sql", "").strip()
                if len(sql) > 150:
                    sql = sql[:150] + "..."
                lines.append(f"- `[{qname}]`: `{sql}`")
            lines.append("")

        if selected_ui:
            lines.append("#### Connected Forms & Reports:")
            for u_nid in selected_ui[:6]:
                unode = self.nodes[u_nid]
                lines.append(f"- **{unode['type'].title()}** `[{unode['object_name']}]` ({unode.get('storage', 'db')})")
            lines.append("")

        lines.append("#### Execution Guidance:")
        lines.append("- Never insert into columns flagged as `AutoNumber`.")
        lines.append("- For date literals in SQL WHERE clauses, format as `#YYYY-MM-DD#`.")
        lines.append("- For multi-table JOINs in Access, wrap initial JOINs in parentheses: `FROM (TableA INNER JOIN TableB ON ...) INNER JOIN TableC ON ...`.")

        result = "\n".join(lines)
        max_chars = max(400, int(token_budget) * 4)
        if len(result) > max_chars:
            result = result[:max_chars] + "\n\n...[Truncated to strictly adhere to token budget]..."
        return result

    def find_path(self, source_table: str, target_table: str) -> Dict[str, Any]:
        """Find the shortest relationship path between two tables using case-insensitive BFS."""
        src_node = self._find_node("table", source_table)
        dst_node = self._find_node("table", target_table)

        if not src_node:
            return {"success": False, "error": f"Source table '{source_table}' not found in database."}
        if not dst_node:
            return {"success": False, "error": f"Target table '{target_table}' not found in database."}

        src_canonical = self.nodes[src_node]["object_name"]
        if src_node == dst_node:
            return {
                "success": True,
                "path": [src_canonical],
                "distance": 0,
                "join_sql": f"FROM [{src_canonical}]"
            }

        # Traverse ONLY table-to-table FOREIGN_KEY edges for clean SQL JOIN paths
        fk_adj: Dict[str, List[tuple]] = defaultdict(list)
        for edge in self.edges:
            if edge.get("type") == "FOREIGN_KEY":
                fk_adj[edge["source"]].append((edge["target"], edge))
                fk_adj[edge["target"]].append((edge["source"], edge))

        queue = deque([(src_node, [src_node], [])])
        visited = {src_node}

        while queue:
            curr, path, edge_path = queue.popleft()

            if curr == dst_node:
                table_names = [self.nodes[n]["object_name"] for n in path]
                current_from = f"[{table_names[0]}]"

                for i, edge in enumerate(edge_path):
                    next_table = table_names[i + 1]
                    pairs = edge.get("field_pairs", [])
                    src_tbl_name = self.nodes[edge["source"]]["object_name"]
                    dst_tbl_name = self.nodes[edge["target"]]["object_name"]
                    if pairs:
                        on_clause = " AND ".join(
                            f"[{src_tbl_name}].[{p['primary_field']}] = [{dst_tbl_name}].[{p['foreign_field']}]"
                            for p in pairs
                        )
                    else:
                        on_clause = f"[{src_tbl_name}].[ID] = [{dst_tbl_name}].[ID]"

                    if i == 0:
                        current_from = f"[{table_names[0]}] INNER JOIN [{next_table}] ON {on_clause}"
                    else:
                        current_from = f"({current_from}) INNER JOIN [{next_table}] ON {on_clause}"

                return {
                    "success": True,
                    "path": table_names,
                    "distance": len(edge_path),
                    "edges": edge_path,
                    "join_sql": f"FROM {current_from}"
                }

            for neighbor, matched_edge in fk_adj.get(curr, []):
                if neighbor not in visited:
                    visited.add(neighbor)
                    queue.append((neighbor, path + [neighbor], edge_path + [matched_edge]))

        return {
            "success": False,
            "error": f"No relationship path connects '{source_table}' and '{target_table}'."
        }

    def to_graphify_json(self) -> Dict[str, Any]:
        """Convert graph to Graphify-standard node-link format."""
        self.compute_metrics_and_communities()
        return {
            "version": "1.1.0",
            "database": os.path.basename(self.db_path),
            "nodes": list(self.nodes.values()),
            "edges": self.edges,
            "metadata": {
                "total_tables": sum(1 for n in self.nodes.values() if n["type"] == "table"),
                "total_queries": sum(1 for n in self.nodes.values() if n["type"] == "query"),
                "total_forms": sum(1 for n in self.nodes.values() if n["type"] == "form"),
                "total_reports": sum(1 for n in self.nodes.values() if n["type"] == "report"),
                "total_modules": sum(1 for n in self.nodes.values() if n["type"] == "module"),
                "total_relationships": len([e for e in self.edges if e.get("type") == "FOREIGN_KEY"]),
            }
        }

    def generate_interactive_html(self, output_file: str) -> str:
        """
        Generate a standalone interactive HTML visualizer with zero external dependencies.
        Properly escapes HTML/SQL characters (<, >, &) and </script> sequences.
        """
        graph_data = self.to_graphify_json()
        # Prevent </script> injection inside inline JS
        json_data_str = json.dumps(graph_data, ensure_ascii=False).replace("</", "<\\/")
        db_filename = (
            os.path.basename(self.db_path)
            .replace("&", "&amp;")
            .replace("<", "&lt;")
            .replace(">", "&gt;")
            .replace('"', "&quot;")
        )

        html_template = f"""<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Database Knowledge Graph - {db_filename}</title>
    <style>
        :root {{
            --bg-primary: #0b0f19;
            --bg-secondary: #131b2e;
            --bg-glass: rgba(19, 27, 46, 0.85);
            --border-color: rgba(255, 255, 255, 0.1);
            --text-primary: #f1f5f9;
            --text-secondary: #94a3b8;
            --accent-table: #10b981;
            --accent-query: #3b82f6;
            --accent-form: #8b5cf6;
            --accent-report: #f59e0b;
            --accent-module: #ec4899;
            --accent-pk: #fbbf24;
            --accent-fk: #06b6d4;
        }}
        * {{ margin: 0; padding: 0; box-sizing: border-box; font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Arial, sans-serif; }}
        body {{ background-color: var(--bg-primary); color: var(--text-primary); overflow: hidden; width: 100vw; height: 100vh; }}
        #graph-canvas {{ position: absolute; top: 0; left: 0; width: 100%; height: 100%; display: block; cursor: grab; }}
        #graph-canvas:active {{ cursor: grabbing; }}
        .header-bar {{
            position: absolute; top: 16px; left: 16px; right: 16px; height: 60px;
            background: var(--bg-glass); backdrop-filter: blur(12px);
            border: 1px solid var(--border-color); border-radius: 12px;
            display: flex; align-items: center; justify-content: space-between;
            padding: 0 24px; z-index: 10; box-shadow: 0 8px 32px rgba(0, 0, 0, 0.4);
        }}
        .brand-section {{ display: flex; align-items: center; gap: 12px; }}
        .brand-badge {{ background: linear-gradient(135deg, #3b82f6, #8b5cf6); padding: 6px 12px; border-radius: 8px; font-size: 13px; font-weight: 700; letter-spacing: 0.5px; text-transform: uppercase; }}
        .brand-title {{ font-size: 17px; font-weight: 600; color: var(--text-primary); }}
        .stats-group {{ display: flex; gap: 12px; }}
        .stat-pill {{ background: rgba(255, 255, 255, 0.05); border: 1px solid var(--border-color); padding: 4px 12px; border-radius: 20px; font-size: 12px; display: flex; align-items: center; gap: 6px; }}
        .stat-dot {{ width: 8px; height: 8px; border-radius: 50%; }}
        .controls-panel {{
            position: absolute; bottom: 24px; left: 24px; background: var(--bg-glass);
            backdrop-filter: blur(12px); border: 1px solid var(--border-color); border-radius: 12px;
            padding: 16px; z-index: 10; box-shadow: 0 8px 32px rgba(0, 0, 0, 0.4);
            display: flex; flex-direction: column; gap: 12px; width: 280px;
        }}
        .search-box {{ width: 100%; background: rgba(255, 255, 255, 0.08); border: 1px solid var(--border-color); border-radius: 8px; padding: 8px 12px; color: var(--text-primary); font-size: 13px; outline: none; }}
        .search-box:focus {{ border-color: #3b82f6; }}
        .filter-row {{ display: flex; flex-wrap: wrap; gap: 8px; }}
        .filter-btn {{ background: rgba(255, 255, 255, 0.05); border: 1px solid var(--border-color); color: var(--text-secondary); font-size: 11px; padding: 4px 10px; border-radius: 6px; cursor: pointer; user-select: none; }}
        .filter-btn.active {{ background: rgba(59, 130, 246, 0.2); color: #60a5fa; border-color: #3b82f6; }}
        .action-buttons {{ display: flex; gap: 8px; }}
        .btn-action {{ flex: 1; background: rgba(255, 255, 255, 0.08); border: 1px solid var(--border-color); color: var(--text-primary); font-size: 12px; padding: 6px; border-radius: 6px; cursor: pointer; text-align: center; }}
        .btn-action:hover {{ background: rgba(255, 255, 255, 0.15); }}
        .inspector-drawer {{
            position: absolute; top: 92px; right: 16px; bottom: 24px; width: 420px;
            background: var(--bg-glass); backdrop-filter: blur(16px); border: 1px solid var(--border-color);
            border-radius: 12px; padding: 24px; z-index: 10; box-shadow: 0 8px 32px rgba(0, 0, 0, 0.5);
            display: flex; flex-direction: column; gap: 16px; transform: translateX(460px);
            transition: transform 0.3s cubic-bezier(0.16, 1, 0.3, 1); overflow-y: auto;
        }}
        .inspector-drawer.open {{ transform: translateX(0); }}
        .drawer-header {{ display: flex; justify-content: space-between; align-items: center; padding-bottom: 12px; border-bottom: 1px solid var(--border-color); }}
        .drawer-title {{ font-size: 18px; font-weight: 700; display: flex; align-items: center; gap: 8px; }}
        .btn-close {{ background: none; border: none; color: var(--text-secondary); font-size: 20px; cursor: pointer; padding: 4px; }}
        .badge-pill {{ padding: 2px 8px; border-radius: 12px; font-size: 10px; font-weight: 700; text-transform: uppercase; }}
        .fields-table {{ width: 100%; border-collapse: collapse; font-size: 12px; margin-top: 8px; }}
        .fields-table th, .fields-table td {{ padding: 8px 6px; text-align: left; border-bottom: 1px solid rgba(255, 255, 255, 0.05); }}
        .fields-table th {{ color: var(--text-secondary); font-weight: 600; }}
        .field-tag {{ display: inline-block; padding: 1px 4px; border-radius: 3px; font-size: 9px; font-weight: 700; margin-right: 4px; }}
        .tag-pk {{ background: var(--accent-pk); color: #000; }}
        .tag-auto {{ background: #c084fc; color: #000; }}
        .relation-link {{ background: rgba(255, 255, 255, 0.05); border: 1px solid var(--border-color); padding: 8px 12px; border-radius: 6px; font-size: 12px; cursor: pointer; display: flex; justify-content: space-between; align-items: center; margin-bottom: 6px; }}
        .relation-link:hover {{ background: rgba(255, 255, 255, 0.1); }}
        .sql-snippet {{ background: #060911; padding: 10px; border-radius: 6px; font-family: monospace; font-size: 11px; color: #38bdf8; white-space: pre-wrap; word-break: break-all; max-height: 220px; overflow-y: auto; }}
        .legend {{ position: absolute; bottom: 24px; right: 24px; background: var(--bg-glass); backdrop-filter: blur(12px); border: 1px solid var(--border-color); border-radius: 12px; padding: 12px 16px; z-index: 9; display: flex; gap: 16px; font-size: 12px; }}
        .legend-item {{ display: flex; align-items: center; gap: 6px; }}
        .legend-circle {{ width: 10px; height: 10px; border-radius: 50%; }}
    </style>
</head>
<body>
    <div class="header-bar">
        <div class="brand-section">
            <div class="brand-badge">Schema Graph</div>
            <div class="brand-title">{db_filename}</div>
        </div>
        <div class="stats-group">
            <div class="stat-pill"><div class="stat-dot" style="background: var(--accent-table);"></div><span id="stat-tables">0</span> Tables</div>
            <div class="stat-pill"><div class="stat-dot" style="background: var(--accent-fk);"></div><span id="stat-relations">0</span> Relations</div>
            <div class="stat-pill"><div class="stat-dot" style="background: var(--accent-query);"></div><span id="stat-queries">0</span> Queries</div>
            <div class="stat-pill"><div class="stat-dot" style="background: var(--accent-form);"></div><span id="stat-forms">0</span> Forms</div>
            <div class="stat-pill"><div class="stat-dot" style="background: var(--accent-report);"></div><span id="stat-reports">0</span> Reports</div>
        </div>
    </div>

    <div class="controls-panel">
        <input type="text" class="search-box" id="search-input" placeholder="Search tables, fields, queries...">
        <div class="filter-row">
            <div class="filter-btn active" data-type="table">Tables</div>
            <div class="filter-btn active" data-type="query">Queries</div>
            <div class="filter-btn active" data-type="form">Forms</div>
            <div class="filter-btn active" data-type="report">Reports</div>
            <div class="filter-btn active" data-type="module">Modules</div>
        </div>
        <div class="action-buttons">
            <div class="btn-action" id="btn-fit">Fit View</div>
            <div class="btn-action" id="btn-physics">Pause Physics</div>
        </div>
    </div>

    <div class="inspector-drawer" id="inspector">
        <div class="drawer-header">
            <div class="drawer-title" id="drawer-title">Object Details</div>
            <button class="btn-close" id="btn-close-drawer">&times;</button>
        </div>
        <div id="drawer-content"></div>
    </div>

    <div class="legend">
        <div class="legend-item"><div class="legend-circle" style="background: var(--accent-table);"></div>Table</div>
        <div class="legend-item"><div class="legend-circle" style="background: var(--accent-query);"></div>Query</div>
        <div class="legend-item"><div class="legend-circle" style="background: var(--accent-form);"></div>Form</div>
        <div class="legend-item"><div class="legend-circle" style="background: var(--accent-report);"></div>Report</div>
        <div class="legend-item"><div class="legend-circle" style="background: var(--accent-module);"></div>Module</div>
    </div>

    <canvas id="graph-canvas"></canvas>

    <script>
        const graphData = {json_data_str};

        function escHtml(s) {{
            return String(s == null ? '' : s)
                .replace(/&/g, '&amp;')
                .replace(/</g, '&lt;')
                .replace(/>/g, '&gt;')
                .replace(/"/g, '&quot;')
                .replace(/'/g, '&#39;');
        }}

        document.getElementById('stat-tables').innerText = graphData.metadata.total_tables || 0;
        document.getElementById('stat-relations').innerText = graphData.metadata.total_relationships || 0;
        document.getElementById('stat-queries').innerText = graphData.metadata.total_queries || 0;
        document.getElementById('stat-forms').innerText = graphData.metadata.total_forms || 0;
        document.getElementById('stat-reports').innerText = graphData.metadata.total_reports || 0;

        const canvas = document.getElementById('graph-canvas');
        const ctx = canvas.getContext('2d');
        let width = canvas.width = window.innerWidth;
        let height = canvas.height = window.innerHeight;
        window.addEventListener('resize', () => {{
            width = canvas.width = window.innerWidth;
            height = canvas.height = window.innerHeight;
        }});

        const TYPE_COLORS = {{
            'table': '#10b981', 'query': '#3b82f6', 'form': '#8b5cf6', 'report': '#f59e0b', 'module': '#ec4899'
        }};
        const activeTypes = new Set(['table', 'query', 'form', 'report', 'module']);

        const nodes = graphData.nodes.map((n, i) => {{
            const angle = (i / Math.max(1, graphData.nodes.length)) * Math.PI * 2;
            const radius = 250 + (i % 3) * 80;
            return {{
                ...n,
                x: width / 2 + Math.cos(angle) * radius + (Math.random() - 0.5) * 50,
                y: height / 2 + Math.sin(angle) * radius + (Math.random() - 0.5) * 50,
                vx: 0, vy: 0,
                radius: n.type === 'table' ? Math.max(16, Math.min(32, 14 + (n.degree || 0) * 2)) : 14
            }};
        }});
        const nodeMap = new Map();
        nodes.forEach(n => nodeMap.set(n.id, n));
        const edges = graphData.edges.map(e => ({{
            ...e, sourceNode: nodeMap.get(e.source), targetNode: nodeMap.get(e.target)
        }})).filter(e => e.sourceNode && e.targetNode);

        let transform = {{ x: 0, y: 0, scale: 1 }};
        let isDragging = false, dragNode = null, startPan = {{ x: 0, y: 0 }};
        let physicsEnabled = true, selectedNode = null, hoveredNode = null, searchQuery = "";
        const REPULSION = 1200, SPRING_LENGTH = 140, SPRING_STRENGTH = 0.05, DAMPING = 0.85, CENTER_GRAVITY = 0.01;

        function simulate() {{
            if (!physicsEnabled) return;
            const visibleNodes = nodes.filter(n => activeTypes.has(n.type));
            for (let i = 0; i < visibleNodes.length; i++) {{
                const na = visibleNodes[i];
                for (let j = i + 1; j < visibleNodes.length; j++) {{
                    const nb = visibleNodes[j];
                    const dx = nb.x - na.x, dy = nb.y - na.y;
                    const dist = Math.sqrt(dx * dx + dy * dy) || 1;
                    if (dist < 400) {{
                        const force = REPULSION / (dist * dist);
                        const fx = (dx / dist) * force, fy = (dy / dist) * force;
                        if (na !== dragNode) {{ na.vx -= fx; na.vy -= fy; }}
                        if (nb !== dragNode) {{ nb.vx += fx; nb.vy += fy; }}
                    }}
                }}
            }}
            for (const edge of edges) {{
                if (!activeTypes.has(edge.sourceNode.type) || !activeTypes.has(edge.targetNode.type)) continue;
                const na = edge.sourceNode, nb = edge.targetNode;
                const dx = nb.x - na.x, dy = nb.y - na.y;
                const dist = Math.sqrt(dx * dx + dy * dy) || 1;
                const force = (dist - SPRING_LENGTH) * SPRING_STRENGTH;
                const fx = (dx / dist) * force, fy = (dy / dist) * force;
                if (na !== dragNode) {{ na.vx += fx; na.vy += fy; }}
                if (nb !== dragNode) {{ nb.vx -= fx; nb.vy -= fy; }}
            }}
            for (const n of visibleNodes) {{
                if (n === dragNode) continue;
                n.vx = (n.vx + (width / 2 - n.x) * CENTER_GRAVITY) * DAMPING;
                n.vy = (n.vy + (height / 2 - n.y) * CENTER_GRAVITY) * DAMPING;
                n.x += n.vx; n.y += n.vy;
            }}
        }}

        function draw() {{
            ctx.clearRect(0, 0, width, height);
            ctx.save();
            ctx.translate(transform.x, transform.y);
            ctx.scale(transform.scale, transform.scale);

            for (const edge of edges) {{
                if (!activeTypes.has(edge.sourceNode.type) || !activeTypes.has(edge.targetNode.type)) continue;
                const active = (selectedNode && (edge.sourceNode === selectedNode || edge.targetNode === selectedNode)) ||
                               (hoveredNode && (edge.sourceNode === hoveredNode || edge.targetNode === hoveredNode));
                ctx.beginPath();
                ctx.moveTo(edge.sourceNode.x, edge.sourceNode.y);
                ctx.lineTo(edge.targetNode.x, edge.targetNode.y);
                if (active) {{
                    ctx.strokeStyle = '#38bdf8'; ctx.lineWidth = 3;
                }} else {{
                    ctx.strokeStyle = edge.type === 'FOREIGN_KEY' ? 'rgba(16, 185, 129, 0.35)' : 'rgba(255, 255, 255, 0.16)';
                    ctx.lineWidth = edge.type === 'FOREIGN_KEY' ? 2 : 1;
                }}
                ctx.stroke();
                if (active && edge.label) {{
                    ctx.fillStyle = '#94a3b8'; ctx.font = '11px sans-serif'; ctx.textAlign = 'center';
                    ctx.fillText(edge.label, (edge.sourceNode.x + edge.targetNode.x) / 2, (edge.sourceNode.y + edge.targetNode.y) / 2 - 6);
                }}
            }}

            for (const node of nodes) {{
                if (!activeTypes.has(node.type)) continue;
                const isSelected = selectedNode === node;
                const isHovered = hoveredNode === node;
                const matchesSearch = searchQuery && node.label.toLowerCase().includes(searchQuery);
                const color = TYPE_COLORS[node.type] || '#94a3b8';
                if (isSelected || isHovered || matchesSearch) {{
                    ctx.beginPath();
                    ctx.arc(node.x, node.y, node.radius + 8, 0, Math.PI * 2);
                    ctx.fillStyle = isSelected ? 'rgba(59, 130, 246, 0.4)' : (matchesSearch ? 'rgba(251, 191, 36, 0.4)' : 'rgba(255, 255, 255, 0.15)');
                    ctx.fill();
                }}
                ctx.beginPath();
                ctx.arc(node.x, node.y, node.radius, 0, Math.PI * 2);
                ctx.fillStyle = color; ctx.fill();
                ctx.strokeStyle = isSelected ? '#ffffff' : 'rgba(255, 255, 255, 0.3)';
                ctx.lineWidth = isSelected ? 3 : 1.5; ctx.stroke();

                ctx.fillStyle = '#0f172a';
                ctx.font = `bold ${{Math.max(10, node.radius * 0.8)}}px sans-serif`;
                ctx.textAlign = 'center'; ctx.textBaseline = 'middle';
                const initial = node.type === 'table' ? 'T' : (node.type === 'query' ? 'Q' : (node.type === 'form' ? 'F' : (node.type === 'report' ? 'R' : 'M')));
                ctx.fillText(initial, node.x, node.y);

                ctx.font = isSelected ? 'bold 13px sans-serif' : '12px sans-serif';
                ctx.fillStyle = isSelected ? '#ffffff' : (matchesSearch ? '#fbbf24' : '#e2e8f0');
                ctx.textBaseline = 'top';
                ctx.fillText(node.label, node.x, node.y + node.radius + 6);
            }}
            ctx.restore();
        }}

        function loop() {{ simulate(); draw(); requestAnimationFrame(loop); }}
        loop();

        function screenToWorld(sx, sy) {{ return {{ x: (sx - transform.x) / transform.scale, y: (sy - transform.y) / transform.scale }}; }}

        canvas.addEventListener('mousedown', e => {{
            const w = screenToWorld(e.clientX, e.clientY);
            const clicked = nodes.slice().reverse().find(n => activeTypes.has(n.type) && Math.hypot(n.x - w.x, n.y - w.y) <= n.radius + 5);
            if (clicked) {{ dragNode = clicked; selectNode(clicked); }}
            else {{ isDragging = true; startPan = {{ x: e.clientX - transform.x, y: e.clientY - transform.y }}; }}
        }});
        window.addEventListener('mousemove', e => {{
            const w = screenToWorld(e.clientX, e.clientY);
            if (dragNode) {{ dragNode.x = w.x; dragNode.y = w.y; dragNode.vx = 0; dragNode.vy = 0; }}
            else if (isDragging) {{ transform.x = e.clientX - startPan.x; transform.y = e.clientY - startPan.y; }}
            else {{ hoveredNode = nodes.slice().reverse().find(n => activeTypes.has(n.type) && Math.hypot(n.x - w.x, n.y - w.y) <= n.radius + 5) || null; }}
        }});
        window.addEventListener('mouseup', () => {{ dragNode = null; isDragging = false; }});
        canvas.addEventListener('wheel', e => {{
            e.preventDefault();
            const zoomFactor = e.deltaY < 0 ? 1.1 : 0.9;
            const mouseWorld = screenToWorld(e.clientX, e.clientY);
            transform.scale = Math.max(0.2, Math.min(4, transform.scale * zoomFactor));
            transform.x = e.clientX - mouseWorld.x * transform.scale;
            transform.y = e.clientY - mouseWorld.y * transform.scale;
        }});

        const inspector = document.getElementById('inspector');
        const drawerTitle = document.getElementById('drawer-title');
        const drawerContent = document.getElementById('drawer-content');
        document.getElementById('btn-close-drawer').addEventListener('click', () => {{ inspector.classList.remove('open'); selectedNode = null; }});

        function selectNode(node) {{
            selectedNode = node;
            inspector.classList.add('open');
            const color = TYPE_COLORS[node.type] || '#94a3b8';
            drawerTitle.innerHTML = `<span style="color: ${{color}};">●</span> ${{escHtml(node.label)}} <span class="badge-pill" style="background: ${{color}}22; color: ${{color}};">${{escHtml(node.type)}}</span>`;

            let html = "";
            if (node.type === 'table') {{
                html += `<div><strong>Columns (${{node.fields ? node.fields.length : 0}}):</strong></div>`;
                html += `<table class="fields-table"><thead><tr><th>Name</th><th>Type</th><th>Key</th></tr></thead><tbody>`;
                if (node.fields) {{
                    for (const f of node.fields) {{
                        let badges = "";
                        if (f.is_pk) badges += `<span class="field-tag tag-pk">PK</span>`;
                        if (f.is_autonumber) badges += `<span class="field-tag tag-auto">Auto</span>`;
                        html += `<tr><td>${{escHtml(f.name)}}</td><td style="color: var(--text-secondary);">${{escHtml(f.type)}}</td><td>${{badges}}</td></tr>`;
                    }}
                }}
                html += `</tbody></table>`;
            }} else if (node.type === 'query') {{
                html += `<div><strong>Query SQL:</strong></div><div class="sql-snippet">${{escHtml(node.sql || 'No SQL available')}}</div>`;
            }} else {{
                html += `<div style="color: var(--text-secondary);">Object Name: <strong>${{escHtml(node.object_name)}}</strong></div>`;
                if (node.record_source) html += `<div style="margin-top: 6px;">Record Source: <strong>${{escHtml(node.record_source)}}</strong></div>`;
                if (node.storage) html += `<div style="margin-top: 4px; font-size: 11px; color: var(--text-secondary);">Storage: ${{escHtml(node.storage)}}</div>`;
                if (node.module_type) html += `<div style="margin-top: 8px;">Type: ${{escHtml(node.module_type)}} (${{node.line_count || 0}} lines)</div>`;
            }}

            const connectedEdges = edges.filter(e => e.sourceNode === node || e.targetNode === node);
            if (connectedEdges.length > 0) {{
                html += `<div style="margin-top: 16px;"><strong>Connected Dependencies (${{connectedEdges.length}}):</strong></div><div style="margin-top: 8px;">`;
                for (const ce of connectedEdges) {{
                    const otherNode = ce.sourceNode === node ? ce.targetNode : ce.sourceNode;
                    const direction = ce.sourceNode === node ? "-->" : "<--";
                    html += `<div class="relation-link" data-focus-id="${{escHtml(otherNode.id)}}">
                        <div><strong>${{escHtml(otherNode.label)}}</strong> <span style="font-size: 10px; color: var(--text-secondary);">${{escHtml(direction)}} ${{escHtml(otherNode.type)}}</span></div>
                        <div style="font-size: 11px; color: #38bdf8;">${{escHtml(ce.label || ce.type || '')}}</div>
                    </div>`;
                }}
                html += `</div>`;
            }}

            drawerContent.innerHTML = html;
            drawerContent.querySelectorAll('[data-focus-id]').forEach(el => {{
                el.addEventListener('click', () => window.focusNode(el.getAttribute('data-focus-id')));
            }});
        }}

        window.focusNode = function(nodeId) {{
            const target = nodeMap.get(nodeId);
            if (target) {{
                selectNode(target);
                transform.x = width / 2 - target.x * transform.scale;
                transform.y = height / 2 - target.y * transform.scale;
            }}
        }};

        document.getElementById('btn-fit').addEventListener('click', () => {{
            const visibleNodes = nodes.filter(n => activeTypes.has(n.type));
            if (visibleNodes.length === 0) return;
            let minX = Infinity, maxX = -Infinity, minY = Infinity, maxY = -Infinity;
            for (const n of visibleNodes) {{ minX = Math.min(minX, n.x); maxX = Math.max(maxX, n.x); minY = Math.min(minY, n.y); maxY = Math.max(maxY, n.y); }}
            const scaleX = (width - 100) / Math.max(100, maxX - minX + 100);
            const scaleY = (height - 100) / Math.max(100, maxY - minY + 100);
            transform.scale = Math.min(1.5, Math.max(0.3, Math.min(scaleX, scaleY)));
            transform.x = width / 2 - ((minX + maxX) / 2) * transform.scale;
            transform.y = height / 2 - ((minY + maxY) / 2) * transform.scale;
        }});

        const btnPhysics = document.getElementById('btn-physics');
        btnPhysics.addEventListener('click', () => {{
            physicsEnabled = !physicsEnabled;
            btnPhysics.innerText = physicsEnabled ? "Pause Physics" : "Resume Physics";
        }});

        document.querySelectorAll('.filter-btn').forEach(btn => {{
            btn.addEventListener('click', () => {{
                const type = btn.dataset.type;
                if (activeTypes.has(type)) {{ activeTypes.delete(type); btn.classList.remove('active'); }}
                else {{ activeTypes.add(type); btn.classList.add('active'); }}
            }});
        }});

        document.getElementById('search-input').addEventListener('input', e => {{
            searchQuery = e.target.value.trim().toLowerCase();
            if (searchQuery) {{
                const match = nodes.find(n => activeTypes.has(n.type) && n.label.toLowerCase().includes(searchQuery));
                if (match) {{
                    transform.x = width / 2 - match.x * transform.scale;
                    transform.y = height / 2 - match.y * transform.scale;
                }}
            }}
        }});
    </script>
</body>
</html>"""

        out_dir = os.path.dirname(output_file)
        if out_dir:
            os.makedirs(out_dir, exist_ok=True)

        tmp_file = output_file + ".tmp"
        with open(tmp_file, "w", encoding="utf-8") as f:
            f.write(html_template)
        os.replace(tmp_file, output_file)
        return os.path.abspath(output_file)
