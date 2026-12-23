# OpenAccess & MS Access MCP Server

    

A production-grade **Model Context Protocol (MCP)** server for building, querying, analyzing, and migrating **OpenAccess Studio (`v1.0`)** and **Microsoft Access (`.accdb` / `.mdb`)** databases directly from AI agents such as **Claude Desktop**, **Kiro**, **Cursor**, **Antigravity**, and custom MCP clients.

Unlike legacy COM-heavy Access automation scripts, **v2.2** is engineered around OpenAccess Studio v1.0's **Single-File Native Storage (`USysOA_AppStore`)**—eliminating legacy MS Access UI creation bloat, external `.oa_app` sidecar folders, and temporary tree tables, while introducing a zero-dependency **Database Knowledge Graph Engine** that drastically cuts LLM token consumption.

---

## prompt sample openaccess beta4.0

It is preferable to administer Promet in two phases.

the first phase:-

You are an expert OpenAccess Studio (v1.0) database architect connected to the Flexible Access DB MCP Server (v2.2 — OpenAccess Only). Execute PHASE 1 ONLY (Data Layer: Database, Normalized Tables, Foreign Keys, Rich Seed Data, and Verified Saved Queries) to build a Northwind-grade foundation. Do NOT create Forms, Reports, or VBA yet — stop after verifying all queries and launching OpenAccess Studio on screen.

Target Configuration

* Database Path: C:\\Users\\it\\Desktop\\Concat\\openaccess1.accdb
* OpenAccess Studio Executable: F:\\NEW_MSACCESS\\bin\\OpenAccessStudio_win64.exe
* Business Domain: Accounting, Sales & Inventory ERP with Chart of Accounts tree (self-referencing), Customers (with real Jordan MapLocation coordinates), Suppliers, Products, Purchases, Invoices (Master-Detail with InvoiceLines), Journal Entries, and Trial Balance / Stock Status / Locations Directory reports.
* Language / Direction: English LTR

Live On-Screen Demo Presentation Rules (For Camtasia Screen Recording)

* Announce each milestone briefly in a clean single line before calling tools (e.g., "Step 1: Creating Normalized Tables & Foreign Keys...", "Step 2: Inserting Multi-Month Seed Data...", "Step 3: Saving & Verifying SQL Queries...").
* Work cleanly and decisively with zero unnecessary chatter.
* Note: C:\\Users\\it\\Desktop\\Concat\\openaccess.accdb already exists as an empty database — reuse it directly (or call create_database with overwrite=False / skip creation if it already exists).

Strict SQL & Schema Rules

1. MS ACCESS SQL RULES: Use Access DDL types (COUNTER PRIMARY KEY, LONG, TEXT(100), MEMO, CURRENCY, DOUBLE, DATETIME, YESNO), wrap multi-JOINs in parentheses FROM (A INNER JOIN B ON ...) INNER JOIN C ON ..., format date literals as #YYYY-MM-DD#, and never insert values into COUNTER (AutoNumber) columns.
2. NO INLINE DERIVED-TABLE SUBQUERIES IN FROM/JOIN: Never write FROM (SELECT ...) AS alias or LEFT/INNER JOIN (SELECT ... GROUP BY ...) AS alias inside saved queries. Whenever a query needs aggregated totals joined to another table (such as Stock Status combining Purchased vs. Sold quantities), ALWAYS save each aggregation first as a separate named query via save_query (e.g., qryPurchasedByProduct, qrySoldByProduct) and LEFT JOIN those saved queries directly by name.
3. ZERO TEMPORARY TABLES: Never create TempTreeDisplay or scratch tables. Use clean self-referencing parent-child columns (e.g., AccountID, ParentAccountID, AccountCode, AccountName, AccountType, IsActive) for hierarchical tables.
4. DO NOT TOUCH USysOA\_*: Never create, query, or modify USysOA\_* internal tables directly via raw SQL.
5. LOCATION & DATE COLUMNS FOR MAPS & MODERN DATEPICKERS:
   * Include a dedicated TEXT(200) column `MapLocation` on Customers and Suppliers populated with real coordinates (e.g., "31.9539, 35.9106" in Amman, Aqaba, Irbid, Zarqa) so Google Maps controls in Phase 2 render live pins and printable Directions QR cards immediately.
   * Use proper DATETIME columns for all dates (InvoiceDate, DueDate, PurchaseDate, EntryDate) so Phase 2 binds them cleanly to the Modern DatePicker control.

Phase 1 Execution Plan (Execute in Order)

1. Prepare Database: Verify C:\\Users\\it\\Desktop\\Concat\\openaccess.accdb is ready (call create_database(db_name="C:\\Users\\it\\Desktop\\Concat\\openaccess.accdb", overwrite=False) if needed).
2. Create Normalized Tables & Foreign Keys: Call create_table for all core tables (parent tables first, child tables second) with explicit FOREIGN KEY constraints.
3. Insert Rich Northwind-Grade Seed Data: Call insert_data to populate every table with realistic, cohesive sample records across multiple months/dates (10–20 rows per table, parent tables first, omitting AutoNumber columns) so dashboards, monthly charts, maps, and grouped reports display meaningful data.
4. Create & Verify Saved Queries: Call save_query to create at least 5 business queries (saving helper aggregation queries first and joining them by name):
   * qryInvoiceLineDetail (joined transactional detail with customer/product names)
   * qryMonthlySales (monthly sales totals for dashboard chart)
   * qryPurchasedByProduct & qrySoldByProduct -> qryStockStatus (LEFT JOIN saved helper queries)
   * qrySalesByCustomer (grouped customer sales summary)
   * qryTrialBalance (Chart of Accounts + Journal summary)
   * qryLocationsDirectory (Customers with MapLocation for Google Maps QR report) Verify EVERY saved query with run_query(..., max_rows=20) and confirm non-empty rows and clean column names.
5. Show Progress Live on Screen: Launch OpenAccess Studio in the foreground with the database so the viewer sees the newly built Tables and Queries live on screen: Start-Process "F:\\NEW_MSACCESS\\bin\\OpenAccessStudio_win64.exe" -ArgumentList '"C:\\Users\\it\\Desktop\\Concat\\openaccess.accdb"'

Phase 1 Output Return a concise summary listing: database path, every table with its columns and row count, all foreign keys, and every saved query with its verified column names and sample row count. Stop here and wait for Phase 2.

the second phase2 You are an expert OpenAccess Studio (v1.0) database architect connected to the Flexible Access DB MCP Server (v2.2 — OpenAccess Only). Execute PHASE 2 (Application Layer) on the existing database created in Phase 1, storing all Forms, Reports, VBA Modules, and App Config inside USysOA_AppStore, and then launch OpenAccess Studio on screen to showcase the finished application live.

Target Configuration

* Database Path: C:\\Users\\it\\Desktop\\Concat\\openaccess1.accdb
* OpenAccess Studio Executable: F:\\NEW_MSACCESS\\bin\\OpenAccessStudio_win64.exe
* Language / Direction: English LTR

Live On-Screen Demo Presentation Rules (For Camtasia Screen Recording)

* First, if OpenAccessStudio_win64.exe is currently open from Phase 1, close it cleanly before writing Phase 2 objects so there is no file lock conflict.
* Announce each step concisely in one line before calling tools (e.g., "Step 1: Building Executive Dashboard (frmMainMenu)...", "Step 2: Building Master-Detail Invoices & TreeView Chart of Accounts...", "Step 3: Generating Banded & QR-Maps Reports...", "Step 4: Wiring VBA & Launching Live App...").

Strict Architectural & Tool Rules

1. SINGLE-FILE OPENACCESS ARCHITECTURE: Use ONLY the oa\_\* tools (oa_create_form_from_spec, oa_generate_form, oa_create_master_detail_form, oa_create_tree_crud_form, oa_generate_report, oa_create_report_from_spec, oa_patch_form_control, oa_patch_report_control, oa_save_module, oa_attach_event_vba, oa_save_config, oa_validate_app_object). Do NOT use oa_clone_access_form, oa_clone_access_report, or COM batch tools, and never query USysOA\_\* directly with raw SQL.
2. PIXEL-ONLY FORM LAYOUTS (NO TWIPS): All form and control dimensions (width, sections.header.height, sections.detail.height, left, top, height) MUST be in CSS pixels (px), NEVER MS Access Twips. Target desktop proportions: form width 900–1060 px, detail height 520–680 px, buttons/textboxes 28–36 px tall, labels 22–28 px tall.
3. EXPLICIT TOP-LEVEL controls ARRAY: When calling oa_create_form_from_spec, ALWAYS pass all controls in the top-level spec\["controls"\] list using canonical section names ("header", "detail", "footer"), with unique control name values and proper number formatting ("Standard", "Currency", or "Integer" for numeric KPIs).
4. ZERO TEMPORARY TABLES FOR TREES: Use native treeview controls (showPrintButton: true, linked searchControl) and reports with tree_mode: {"enabled": true, ...}.
5. ROUNDED CORNERS & MODERN DATEPICKER UI STANDARDS:
   * Rounded Corners (`borderRadius`, integer `0`–`64` px): Apply clean modern rounding across forms (`borderRadius: 6` on inputs, comboboxes, datepickers, and standard buttons; `borderRadius: 10`–`12` on KPI cards, action panels, charts, and Google Map containers; omit on `line` and `pagebreak`).
   * Modern DatePicker (`type: "datepicker"`): For ALL `DATETIME` fields on custom forms (or patched on generated forms), use `type: "datepicker"` (width `180`, height `28`–`32`, `format: "Short Date"`, `showDatePicker: "For Dates"`, `borderRadius: 6`) instead of plain textboxes. For any date-bound `textbox`, explicitly set `showDatePicker: "For Dates"` (or `"Always"`).
6. NATIVE GOOGLE MAPS INTEGRATION (ZERO API KEY):
   * Form Control (`type: "googlemap"`): On `frmCustomers` and `frmSuppliers` (which have `MapLocation`), include a `googlemap` control (`width: 360`, `height: 240`, `borderRadius: 10`) bound via `controlSource: "MapLocation"` with `mapZoom: 15`, `mapType: "Roadmap"`, `mapShowToolbar: True`, and `mapDefaultLocation: "Amman, Jordan"`.
   * Report Control (`type: "googlemap"`): On `rptLocationsDirectory`, include a `googlemap` control (`width: 120`, `height: 132`) with `controlSource: "MapLocation"`, `mapLinkMode: "directions"`, `mapShowCaption: True`, and `ecLevel: "M"` (renders a scannable Google Maps Directions QR card in Print Preview/PDF). Apply via `oa_patch_report_control` if needed.
   * Built-in Maps VBA Helpers: Use OpenAccess Studio's native VBA functions directly without external libraries: `OpenGoogleMaps(location, [zoom])`, `OpenGoogleMapsDirections(origin, destination)`, `MapsBuildUrl(location, [zoom])`, `MapsExtractCoords(urlOrText)`, and `MapsDistanceKm(lat1, lng1, lat2, lng2)`.

Phase 2 Execution Plan (Execute in Order)

1. Inspect Existing Schema: Call `list_tables` and `query_database_context` on `C:\Users\it\Desktop\Concat\openaccess.accdb` to confirm exact table, saved query, and column names.
2. Create OpenAccess Forms (in USysOA_AppStore):
   * Main Menu / Executive Dashboard (`frmMainMenu`): Use `oa_create_form_from_spec` with `width: 980`, `sections: {"header": {"height": 64, "visible": True}, "detail": {"height": 600, "visible": True}}`, `bgEffect: "Aurora"` (`bgOpacity: 85`), header title label, 4 rounded KPI summary textboxes (`=DCount(...)` / `=DSum(...)` with `format: "Standard"` or `"Currency"`, `borderRadius: 10`), an interactive Monthly Sales Chart control (`chartDateGroup: "Month"`, `chartAggregate: "sum"`, `chartInteractive: True`, `borderRadius: 10`), and clean rounded navigation buttons (`borderRadius: 8`) wired via `oa_attach_event_vba` (`DoCmd.OpenForm` / `DoCmd.OpenReport`).
   * Master-Detail Form (`frmInvoices` + `subInvoiceLines`): Use `oa_create_master_detail_form` with FK ComboBoxes (`columnWidths: '0";2"'`), Modern DatePicker (`showDatePicker: "For Dates"`), and `borderRadius: 6` via `oa_patch_form_control`.
   * Hierarchical TreeView Form (`frmChartOfAccounts`): Use `oa_create_tree_crud_form` with live search (`include_search=True`) and built-in Print Tree bar.
   * Master Data Entry Forms (`frmCustomers`, `frmSuppliers`, `frmProducts`, `frmPurchases`, `frmJournalEntries`): Ensure lookup ComboBoxes display readable names, date fields use `datepicker`, inputs/buttons use `borderRadius: 6`, and `frmCustomers` & `frmSuppliers` include a bound `googlemap` control.
3. Create OpenAccess Reports (in USysOA_AppStore):
   * `rptSalesByCustomer`: Grouped summary report via `oa_generate_report` with verified `group_field`, aggregates (`Sum`/`Count`), A4 layout, and `=PageOfPages` footer.
   * `rptChartOfAccountsTree`: Hierarchical Tree Report via `oa_generate_report` with `tree_mode={"enabled": True, "keyField": "AccountID", "parentField": "ParentAccountID", "displayField": "AccountName", "codeField": "AccountCode", "maxLevel": 2}`.
   * `rptStockStatus` & `rptTrialBalance`: Analytical tabular reports from verified saved queries.
   * `rptLocationsDirectory`: Location report including a `googlemap` control (`mapLinkMode: "directions"`, `mapShowCaption: True`, `ecLevel: "M"`) for printable scan-for-directions QR cards.
4. Create Shared VBA Module & Event Handlers:
   * Call `oa_save_module` to create `modAppHelpers` with `Option Explicit` and OpenAccess-compatible utility functions (including Google Maps helpers using `OpenGoogleMaps` / `OpenGoogleMapsDirections` / `MapsDistanceKm`).
   * Call `oa_attach_event_vba` to bind every navigation button's On Click event on `frmMainMenu` and form Open Map events cleanly to `[Event Procedure]`.
5. Configure Startup & Datasheet Lookups:
   * Call `oa_save_config` to set `appTitle: "OpenAccess ERP Showcase"`, `startupForm: "frmMainMenu"`, `theme: "classic"`, `singleWindowMode: True`, and `tableLookups` for every foreign key column.
6. Mandatory Quality & Integrity Audit:
   * Run `oa_validate_app_object` on EVERY Form and EVERY Report created. Fix ANY error immediately and re-validate until `valid: true` (0 errors) for ALL objects.
   * Call `oa_list_objects` and `export_graphify_graph` to confirm all objects are saved in `USysOA_AppStore`.
7. Launch Finished App Live on Screen:
   * Launch OpenAccess Studio in the foreground so `frmMainMenu` (with Aurora dashboard, KPIs, and interactive chart) opens automatically for Camtasia recording: Start-Process "F:\\NEW_MSACCESS\\bin\\OpenAccessStudio_win64.exe" -ArgumentList '"C:\\Users\\it\\Desktop\\Concat\\openaccess.accdb"'

## Final Output Return a concise summary listing: all forms (with control counts, DatePickers, Rounded Corners, and Google Maps controls), reports, VBA modules, startup config, dependency graph files, and validation results confirming 0 errors across every object. prompt end

## Table of Contents

* [Key Features](#key-features)
* [Single-File Architecture](#single-file-architecture)
* [Repository Structure](#repository-structure)
* [Prerequisites](#prerequisites)
* [Installation](#installation)
* [MCP Client Configuration](#mcp-client-configuration)
  * [Claude Desktop](#claude-desktop)
  * [Generic / CLI MCP Client](#generic--cli-mcp-client)
* [Complete Tools Reference (43 Tools)](#complete-tools-reference-43-tools)
  * [1. Database, Tables, SQL & Session Management (12 Tools)](#1-database-tables-sql--session-management-12-tools)
  * [2. Knowledge Graph & AI Context Engine (5 Tools)](#2-knowledge-graph--ai-context-engine-5-tools)
  * [3. OpenAccess Studio — Single-File Store, Config & Snapshots (13 Tools)](#3-openaccess-studio--single-file-store-config--snapshots-13-tools)
  * [4. OpenAccess Studio — Native Builders, Patchers, Migration & Validation (13 Tools)](#4-openaccess-studio--native-builders-patchers-migration--validation-13-tools)
* [Embedded Storage Schema](#embedded-storage-schema)
* [Quick-Start AI Prompt](#quick-start-ai-prompt)
* [Safety & Reliability Guarantees](#safety--reliability-guarantees)
* [Troubleshooting](#troubleshooting)
* [License](#license)

---

## Key Features

* **Single-File `.accdb` Application Store (`USysOA_AppStore`):** All Forms (JSON schema v3), Reports (JSON schema v2), VBA Modules, and App Configuration (`app_config`) are read from and written directly inside the `.accdb` file—100% synchronized with **OpenAccess Studio `v1.0`**. Tables prefixed with `USysOA_*` auto-hide in Microsoft Access when *Show System Objects* is unchecked and survive *Compact & Repair*.
* **Automatic Versioning & Rollback (`USysOA_Snapshots`):** Every save or delete operation automatically records a snapshot before modifying an object, enabling one-call restoration.
* **OpenAccess-Only UI Generation (Zero Legacy COM Form/Report Creation):** Legacy MS Access `LoadFromText` form/report/VBA writers have been permanently removed to prevent database corruption and hidden Access GUI hangs. Migration from existing MS Access apps is supported cleanly via `oa_clone_access_form` and `oa_clone_access_report`.
* **Modern `v1.0` UI Capabilities Out of the Box:**
  * **Smart Foreign-Key ComboBoxes:** Automatically resolves human-readable display columns from parent tables and sets Access-style `columnWidths: '0";2"'` to hide raw IDs.
  * **Rounded Corners & Modern DatePicker:** Built-in support for `borderRadius` (`0–64 px`) across controls and dedicated `datepicker` controls (`showDatePicker: "For Dates"`) with instant Month/Year navigation and RTL/LTR awareness.
  * **Zero-Key Google Maps & Directions QR:** Native `googlemap` form controls for live map pins and report `googlemap` controls rendering scannable Directions QR cards, plus built-in VBA map helpers (`OpenGoogleMaps`, `OpenGoogleMapsDirections`, `MapsBuildUrl`, `MapsExtractCoords`, `MapsDistanceKm`).
  * **Executive Dashboards & Interactive Charts:** Supports KPI summary cards and interactive Bar, Stacked Bar, Multi-Line, and Pie charts with Date Grouping (`Day`, `Month`, `Quarter`, `Year`) and multi-series breakdown.
  * **Native `TreeView` + Direct Print Bar:** Generates fast hierarchical CRUD forms bound directly to self-referencing tables (zero `TempTreeDisplay` tables) with live search and built-in **Print Tree** support.
  * **In-Memory Hierarchical Tree Reports (`treeMode`):** Prints multi-level hierarchies (e.g., Chart of Accounts) at any depth (`Level 1`, `Up to Level 2`, `All Levels`) purely in memory.
  * **Animated Form Backgrounds:** Built-in support for `Rain`, `SunClouds`, `Aurora`, `NightStars`, and `Particles` HTML5 Canvas presets (\~45 bytes in `.accdb`).
  * **Native QR Codes & 7-Band Grouped Reports:** Proportional column sizing, `canGrow`, aligned group subtotals, grand totals, and `=PageOfPages` footers.
* **Graphify-Compatible Knowledge Graph & Subgraph Context Engine:**
  * Extracts tables, columns, PK/FK relationships, saved queries (`Query → Table` and `Query → Query`), and `USysOA_AppStore` UI dependencies (`Form/Report → RecordSource/RowSource/Subform/Module`).
  * **Token Reduction:** `query_database_context` returns only targeted tables and 1-hop FK neighbors within a strict token budget, with full **English and Arabic (Unicode)** keyword support.
  * **Interactive HTML Visualizer:** Generates a dependency-free, XSS-safe 2D Canvas force-directed graph explorer.

---

## Single-File Architecture

```text
┌──────────────────────────────────────────────────────────────────────┐
│                   AI Client (Claude Desktop / Kiro)                  │
└──────────────────────────────────┬───────────────────────────────────┘
                                   │ MCP (stdio)
                                   ▼
┌──────────────────────────────────────────────────────────────────────┐
│                       server.py (FastMCP v2.2)                       │
│   43 Tools · Thread-Safe COM · Headless DAO · ODBC · Lock Manager    │
├──────────────────────────────────┬───────────────────────────────────┤
│          oa_tools.py             │          graph_tools.py           │
│  • USysOA_AppStore CRUD          │  • Headless DAO / ODBC Extractor  │
│  • USysOA_Snapshots Versioning   │  • Case-Insensitive & Arabic NLP  │
│  • Form/Report/Tree Builders     │  • Subgraph Context & Path Finder │
│  • Event VBA & Live Validator    │  • Graphify JSON & 2D Canvas HTML │
└─────────────────┬────────────────┴──────────────────┬────────────────┘
                  │ pyodbc / DAO.DBEngine.120         │
                  ▼                                   ▼
┌──────────────────────────────────────────────────────────────────────┐
│                    Single-File Database (.accdb)                     │
│  [User Tables] [Saved Queries] [USysOA_AppStore] [USysOA_Snapshots]  │
└──────────────────────────────────────────────────────────────────────┘
                                   ▲
                                   │ Opens directly (Zero sidecar files)
                                   ▼
┌──────────────────────────────────────────────────────────────────────┐
│                      OpenAccess Studio (v1.0)                        │
└──────────────────────────────────────────────────────────────────────┘
```

---

## Repository Structure

```text
OpenAccess-and-MS-Access-MCP-Server/
├── server.py          # FastMCP entrypoint registering all 43 tools, SQL/DAO helpers & COM lifecycle
├── oa_tools.py        # OpenAccess Studio USysOA_AppStore & USysOA_Snapshots engine, builders & validators
├── graph_tools.py     # Pure-Python Knowledge Graph engine, subgraph context & interactive HTML generator
├── pyproject.toml     # Python package configuration and dependencies
└── README.md          # Full documentation and tools reference
```

---

## Prerequisites

1. **Operating System:** Windows 10 or Windows 11.
2. **Microsoft Access Database Engine (ACE ODBC / DAO):**
   * Installed automatically with Microsoft Access, or available standalone via the **Microsoft Access Database Engine 2016 Redistributable**.
3. **Python 3.10+ (Architecture Match Required):**

   > **CRITICAL:** Your Python interpreter bitness **must match** your installed Microsoft Access ODBC driver bitness:
   > * If you have **64-bit Microsoft Office / ACE Driver** (recommended with 64-bit OpenAccess Studio), use **64-bit Python**.
   > * If you have **32-bit Microsoft Office / ACE Driver**, use **32-bit Python** (e.g., Python 3.11 32-bit).
4. **Python Packages:** `fastmcp`, `pyodbc`, `pywin32`.

---

## Installation

1. **Clone the repository:**

   ```bash
   git clone https://github.com/ayamnash/OpenAccess-and-MS-Access-MCP-Server.git
   cd OpenAccess-and-MS-Access-MCP-Server
   ```

2. **Install dependencies** (using the Python interpreter that matches your Access ODBC driver bitness):

   ```bash
   pip install fastmcp pyodbc pywin32
   ```

3. **Verify your ODBC driver & Python bitness:**

   ```bash
   python -c "import platform, pyodbc; print(platform.architecture()[0]); print([d for d in pyodbc.drivers() if 'Access' in d])"
   ```

   Expected output includes `"Microsoft Access Driver (*.mdb, *.accdb)"`.

4. **Test server startup:**

   ```bash
   python server.py
   ```

   *(The server listens over `stdio` for MCP clients; press `Ctrl+C` to exit.)*

---

## MCP Client Configuration

### Claude Desktop

Open `%APPDATA%\Claude\claude_desktop_config.json` and register the server:

```json
{
  "mcpServers": {
    "openaccess-db": {
      "command": "C:\Path\To\Python\python.exe",
      "args": [
        "C:\Path\To\OpenAccess-and-MS-Access-MCP-Server\server.py"
      ]
    }
  }
}
```

Restart Claude Desktop completely (including from the system tray) to load all 43 tools.

### Generic / CLI MCP Client

Point any MCP-compatible host (Kiro, Cursor, Antigravity, FastMCP client, or custom bridge) to invoke `python server.py` via `stdio` transport using the matching Python executable.

---

## Complete Tools Reference (43 Tools)

### 1. Database, Tables, SQL & Session Management (12 Tools)

| Tool | Key Parameters | Description |
| :--- | :--- | :--- |
| `create_database` | `db_name`, `overwrite=False` | Creates an empty `.accdb` file via ADOX. Refuses to overwrite an existing database unless `overwrite=True`. |
| `find_database` | `db_name` | Resolves and checks where a `.accdb` or `.mdb` file exists across working, home, and absolute paths. |
| `list_tables` | `db_name`, `include_system=False` | Lists user tables in the database (hides `MSys*`, `~*`, `USysOA_*`, and legacy `OA_Sys*` internal tables by default). |
| `create_table` | `db_name`, `table_name`, `schema` | Creates a table with automatic SQL-to-Access DDL sanitization (`AUTOINCREMENT` → `COUNTER`, `BOOLEAN` → `YESNO`, etc.). |
| `insert_data` | `db_name`, `table`, `rows` | Inserts parameterized rows into a table using safely bracketed identifiers (`[Table]`, `[Column]`). |
| `run_query` | `db_name`, `sql`, `max_rows=100` | Executes `SELECT`, `PARAMETERS`, `TRANSFORM`, or action SQL (`INSERT`/`UPDATE`/`DELETE`) with a row cap to protect context limits. |
| `save_query` | `db_name`, `query_name`, `sql` | Creates or replaces a saved `QueryDef` using headless `DAO.DBEngine` first, fixing Access `JOIN` parentheses while preserving `Format()` quotes cleanly. |
| `save_and_close_access_database` | `db_name`, `force_close=False` | Saves and closes an active MS Access window matching `db_name` (supports `force_close=True` if VBA errors block save). |
| `force_close_access` | `db_name=None` | Force-closes an active MS Access instance without saving (`acQuitSaveNone = 2`). |
| `begin_batch_operation` | `db_name` | Opens a persistent COM Access session for multiple sequential migration/COM operations. |
| `commit_batch_operation` | *(none)* | Saves changes and cleanly closes the active COM batch session. |
| `rollback_batch_operation` | *(none)* | Cancels the active COM batch session without saving (`acQuitSaveNone = 2`; never blocks on hidden prompts). |

---

### 2. Knowledge Graph & AI Context Engine (5 Tools)

| Tool | Key Parameters | Description |
| :--- | :--- | :--- |
| `export_graphify_graph` | `db_name`, `output_path=""` | Extracts the complete database dependency graph (Tables, FKs, Queries, `Query → Query`, and `USysOA_AppStore` Forms/Reports/Modules) into `<db>.graph.json` and `<db>.index.html`. |
| `query_database_context` | `db_name`, `task_description`, `relevant_tables=""`, `depth=1`, `token_budget=1500` | Returns a compact Markdown schema cheat sheet containing only task-relevant tables, PK/FK/AutoNumber flags, and 1-hop neighbors. Supports English & Arabic queries. |
| `get_table_neighborhood` | `db_name`, `table_name`, `depth=1` | Returns a focused summary of a single table, its columns, relationships, connected queries, and linked Forms/Reports. |
| `find_relationship_path` | `db_name`, `source_table`, `target_table` | Runs case-insensitive BFS over FK edges to find the shortest join path and outputs valid parenthesized Access `INNER JOIN` SQL. |
| `generate_interactive_graph_html` | `db_name`, `output_file="database_graph.html"` | Builds a standalone, zero-dependency, XSS-safe 2D Canvas force-directed graph visualizer with search, filters, and schema inspector drawer. |

---

### 3. OpenAccess Studio — Single-File Store, Config & Snapshots (13 Tools)

| Tool | Key Parameters | Description |
| :--- | :--- | :--- |
| `oa_list_objects` | `db_name`, `object_type="all"` | Lists all Forms, Reports, and Modules in `USysOA_AppStore` (also detects Protected Runtime status and un-migrated `.oa_app` sidecar items). |
| `oa_get_form` | `db_name`, `form_name` | Reads an OpenAccess Form JSON definition (schema v3) from `USysOA_AppStore` (with legacy fallback). |
| `oa_save_form` | `db_name`, `form_name`, `definition` | Saves a Form JSON definition directly into `USysOA_AppStore` and records an automatic version snapshot. |
| `oa_get_report` | `db_name`, `report_name` | Reads an OpenAccess Report JSON definition (schema v2 + `treeMode`) from `USysOA_AppStore`. |
| `oa_save_report` | `db_name`, `report_name`, `definition` | Saves a Report JSON definition directly into `USysOA_AppStore` and records an automatic version snapshot. |
| `oa_get_module` | `db_name`, `module_name` | Reads an OpenAccess VBA module and extracts its procedure list from `USysOA_AppStore`. |
| `oa_save_module` | `db_name`, `module_name`, `code` | Saves sanitized VBA source code directly into `USysOA_AppStore` with an automatic version snapshot. |
| `oa_delete_object` | `db_name`, `object_name`, `object_type` | Deletes a Form, Report, or Module from `USysOA_AppStore` (and legacy sidecar if present) after saving a `pre_delete` snapshot. |
| `oa_get_config` | `db_name` | Reads `Config:app_config` (`startupForm`, `appTitle`, `runtimeMode`, `theme`, `singleWindowMode`, `tableLookups`). |
| `oa_save_config` | `db_name`, `config`, `merge=True` | Saves or deep-merges `app_config` settings (including datasheet `tableLookups`) into `USysOA_AppStore`. |
| `oa_list_snapshots` | `db_name`, `object_name=""`, `object_type=""` | Lists historical snapshots stored in `USysOA_Snapshots`, optionally filtered by object name or type. |
| `oa_restore_snapshot` | `db_name`, `snap_id` | Restores a Form, Report, or Module snapshot back into `USysOA_AppStore` (saving a `pre_restore` snapshot first). |
| `oa_migrate_sidecar_to_db` | `db_name` | One-click import of legacy `<db>.oa_app/` forms, reports, modules, and `app_config.json` into `USysOA_AppStore`. |

---

### 4. OpenAccess Studio — Native Builders, Patchers, Migration & Validation (13 Tools)

| Tool | Key Parameters | Description |
| :--- | :--- | :--- |
| `oa_generate_form` | `db_name`, `form_name`, `record_source`, `form_type="single"`, `include_treeview=False`, `treeview_config=None`, `include_search=False`, `include_crud_buttons=True`, `bg_effect="None"`, `custom_instructions=""` | Generates a complete OpenAccess Form from table/query schema with smart FK ComboBoxes (`0";2"`), Modern DatePickers, optional TreeView + Print bar, animated `bgEffect`, optional QR code, and CRUD buttons. |
| `oa_generate_report` | `db_name`, `report_name`, `record_source`, `report_type="tabular"`, `group_field=None`, `aggregates=None`, `page_size="A4"`, `orientation="portrait"`, `right_to_left=False`, `tree_mode=None` | Generates a 7-band OpenAccess Report (Tabular, Grouped with aligned subtotals/grand totals, or In-Memory Hierarchical `treeMode` with zero temp tables). |
| `oa_create_form_from_spec` | `db_name`, `form_name`, `spec` | Builds a custom OpenAccess Form from a structured JSON spec (supports `auto_fields`, `bgEffect`, `borderRadius`, `datepicker`, `googlemap`, interactive charts, `sections`, custom controls, and `vba_code`). |
| `oa_create_master_detail_form` | `db_name`, `form_name`, `master_source`, `detail_source`, `link_master_field=""`, `link_child_field=""`, `include_qrcode_field=""`, `include_crud_buttons=True` | Creates a 2-column Master-Detail form with auto-detected link fields, embedded Subform, smart FK ComboBoxes, and optional QR code. |
| `oa_create_tree_crud_form` | `db_name`, `form_name`, `table_name`, `key_field=""`, `parent_field=""`, `display_field=""`, `code_field=""`, `root_parent_value="0"`, `include_search=True`, `include_crud_buttons=True` | Generates a complete native TreeView CRUD manager with live search, built-in Print Tree bar, and clean SQL-escaped VBA code-behind (zero `TempTreeDisplay`). |
| `oa_create_report_from_spec` | `db_name`, `report_name`, `spec` | Builds a custom 7-band Report from JSON spec (supports `treeMode`, logos, QR codes, `googlemap` Directions QR cards, grouping, running sums, and VBA). |
| `oa_patch_form_control` | `db_name`, `form_name`, `action`, `control_name=""`, `properties=None` | Surgically adds, updates, or deletes a control inside a Form, or patches form-level properties (`action="update_form"`). |
| `oa_patch_report_control` | `db_name`, `report_name`, `action`, `control_name=""`, `properties=None` | Surgically adds, updates, or deletes a control inside a Report, or patches report/`treeMode` properties (`action="update_report"`). |
| `oa_attach_event_vba` | `db_name`, `object_name`, `object_type`, `control_name`, `event_name`, `vba_body`, `replace_existing=True` | Binds any event (`On Click`, `After Update`, `On Load`, etc.) to `[Event Procedure]` and injects or replaces the matching VBA Sub in `USysOA_AppStore`. |
| `oa_clone_access_form` | `db_name`, `access_form_name`, `oa_form_name=None`, `target_db=None` | Migrates a legacy MS Access Form via `SaveAsText` into `USysOA_AppStore` using a stack-aware parser, converting ActiveX/ListBox trees and QR images while stripping legacy `TempTreeDisplay` VBA. |
| `oa_clone_access_report` | `db_name`, `access_report_name`, `oa_report_name=None`, `target_db=None` | Migrates a legacy MS Access Report (preserving `GroupLevel` sorting/grouping and `CodeBehindReport` VBA) into `USysOA_AppStore`. |
| `oa_inspect_object` | `db_name`, `object_name`, `object_type="Form"` | Returns a compact, token-efficient structural summary of a Form or Report (recordSource, controls, bounds, events, and attached VBA procedures). |
| `oa_validate_app_object` | `db_name`, `object_name`, `object_type="Form"` | Validates a Form or Report against the live database schema and `USysOA_AppStore` (checks `recordSource`, `controlSource`, `rowSource`, `treeMode` fields, `sourceControl`, `searchControl`, and `[Event Procedure]` handlers). |

---

## Embedded Storage Schema

When creating or modifying OpenAccess objects, `oa_tools.py` automatically creates and maintains two hidden system tables identical to **OpenAccess Studio v1.0**:

### `USysOA_AppStore`

| Column | Access DDL Type | Purpose |
| :--- | :--- | :--- |
| `StoreId` | `COUNTER PRIMARY KEY` | Auto-increment row identifier |
| `ObjKey` | `TEXT(200)` | Composite key (`Form:frmMain`, `Report:rptSales`, `Module:Form_frmMain`, `Config:app_config`) |
| `ObjType` | `TEXT(20)` | `Form`, `Report`, `Module`, or `Config` |
| `ObjName` | `TEXT(128)` | Sanitized object name |
| `Payload` | `MEMO` | UTF-8 JSON definition or VBA source code |
| `UpdatedUtc` | `TEXT(32)` | UTC ISO-8601 timestamp (`YYYY-MM-DDTHH:MM:SS`) |

### `USysOA_Snapshots`

| Column | Access DDL Type | Purpose |
| :--- | :--- | :--- |
| `SnapId` | `COUNTER PRIMARY KEY` | Snapshot ID used by `oa_restore_snapshot` |
| `ObjKey` | `TEXT(200)` | Target object composite key |
| `ObjType` | `TEXT(20)` | `Form`, `Report`, or `Module` |
| `ObjName` | `TEXT(128)` | Object name |
| `Stamp` | `TEXT(64)` | Timestamped snapshot identifier (`YYYYMMDD_HHMMSS_micro_tag`) |
| `Tag` | `TEXT(32)` | Origin tag (`mcp_save`, `pre_delete`, `pre_restore`) |
| `Payload` | `MEMO` | Full historical JSON/VBA snapshot |
| `SizeBytes` | `LONG` | UTF-8 payload size in bytes |

> **Legacy Compatibility:** If a database still uses older `OA_SysAppStore` / `OA_SysSnapshots`, `~OAApplicationStore`, or `<database>.oa_app/` sidecar folders, `oa_tools.py` seamlessly reads from them as a fallback and provides `oa_migrate_sidecar_to_db` to consolidate everything into `USysOA_AppStore`.

---

## Quick-Start AI Prompt

Copy and paste the following prompt into Claude Desktop, Kiro, or Antigravity to build a complete OpenAccess Studio v1.0 application in one run:

```text
You are an expert OpenAccess Studio (v1.0) database architect connected to the Flexible Access DB MCP Server (v2.2).
Build a complete, production-ready, single-file OpenAccess Studio application database from scratch inside `USysOA_AppStore`.

- Database Path: F:\my_new_app.accdb
- Business Domain: Accounting & Inventory ERP (Chart of Accounts tree, Customers, Products, Invoices Master-Detail, Trial Balance)
- Direction: English LTR

Execution Rules:
1. Build all Forms, Reports, VBA Modules, and App Config exclusively via `oa_*` tools (never use `oa_clone_*` or COM batch tools when building from scratch).
2. Never create `TempTreeDisplay` tables; use native `treeview` controls (`oa_create_tree_crud_form`) and reports with `tree_mode: {"enabled": True, ...}`.
3. Follow Access SQL syntax (`COUNTER PRIMARY KEY`, `YESNO`, `CURRENCY`, parenthesized multi-JOINs, `#YYYY-MM-DD#` dates, no inserts into AutoNumber columns).

Steps:
1. Create the database (`create_database`), normalized tables with Foreign Key constraints (`create_table`), and 5-15 seed rows per table (`insert_data`).
2. Save at least 3 business queries (`save_query`) and verify each with `run_query`.
3. Create `frmMainMenu` (`oa_create_form_from_spec` with `bgEffect: "Aurora"` and `DoCmd.OpenForm`/`OpenReport` navigation buttons), a Master-Detail invoice form (`oa_create_master_detail_form`), a Chart of Accounts tree manager (`oa_create_tree_crud_form`), and master entry forms (`oa_generate_form`).
4. Create a grouped summary report and a hierarchical Tree Report (`oa_generate_report` with `tree_mode`).
5. Add shared VBA helpers (`oa_save_module`), configure `startupForm` and `tableLookups` (`oa_save_config`), validate every Form and Report (`oa_validate_app_object` until 0 errors), and export the knowledge graph (`export_graphify_graph`).
```

---

## Safety & Reliability Guarantees

* **Protected Runtime Guard (`.oade`):** Detects `Meta:Protected` and `OAENC1:` encrypted payloads and refuses destructive writes or reads on sealed runtime databases.
* **No Accidental Overwrites:** `create_database` rejects overwriting an existing `.accdb` unless `overwrite=True` is explicitly passed and the file is unlocked.
* **Non-Intrusive COM Handling:** Thread-isolated `CoInitialize`/`CoUninitialize` apartments ensure the server only closes Access instances it created—never killing a user's open MS Access windows.
* **Lock-File Awareness:** Detects both `.laccdb` and `.ldb` lock files (case-insensitive) and waits cleanly before issuing COM/DAO writes.
* **Per-Database Graph Caching:** Stores graph exports as `<db_stem>.graph.json` and verifies `database` metadata match so multiple `.accdb` files in the same folder never collide.

---

## Troubleshooting

| Symptom | Cause | Fix |
| :--- | :--- | :--- |
| `Microsoft Access ODBC driver not found` or `IM002` | Python bitness (64-bit vs 32-bit) does not match installed Access ACE ODBC driver. | Switch the MCP client `command` to the Python executable matching your ACE driver (e.g., 64-bit Python for 64-bit Office/ACE, or 32-bit Python for 32-bit Office/ACE). |
| `Timeout: Database still locked (.laccdb)` | File is open with an exclusive lock in MS Access or OpenAccess Studio. | Close the database in MS Access (or call `save_and_close_access_database`) and retry. |
| `Database is a Protected Runtime (.oade)` | Attempting to edit Forms/Reports/Modules in an encrypted runtime export. | Edit the unencrypted source `.accdb` instead and re-export from OpenAccess Studio. |
| Forms/Reports created by AI don't appear in OpenAccess Studio | Server is running an outdated `v1` copy writing to `.oa_app/` instead of `USysOA_AppStore`. | Update to `v2.2` and run `oa_migrate_sidecar_to_db` once to import existing sidecar objects into the `.accdb`. |

---

## License

Released under the **MIT License**. See `LICENSE` for details.
