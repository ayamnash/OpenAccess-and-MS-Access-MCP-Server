# OpenAccess & MS Access MCP Server (v1.0 — Native OpenAccess Core)

Build complete, production-ready **OpenAccess Studio v1.0** desktop database applications—tables, foreign keys, saved queries, Aurora KPI dashboards, Master-Detail forms, hierarchical TreeViews, Modern DatePickers, native zero-API-key Google Maps, banded reports with printable Directions QR cards, and VBA modules—directly from **Antigravity, Claude Desktop, Cursor, or Gemini CLI**, with **0% Microsoft Office, 0% ACE/ODBC drivers, and 0% 32-bit/64-bit bitness conflicts**.

* **Main Desktop Application**: [OpenAccess Studio (GitHub)](https://github.com/ayamnash/OpenAccess/releases/tag/V1.0.0)
* **MCP Server Repository**: [OpenAccess & MS Access MCP Server](https://github.com/ayamnash/OpenAccess-and-MS-Access-MCP-Server)


---

## Ready-to-Use Two-Phase Prompt Templates

Use these two battle-tested, two-phase prompts to build complete single-file `.accdb` applications end to end. Replace `<Database Path>` and `<OpenAccess Studio Executable>` in `Target Configuration` with your local paths (the default installed path is `C:\Program Files\OpenAccess Studio\OpenAccessStudio_win64.exe`).

> **Tip**: Run **Phase 1** first so the AI builds and verifies the entire relational schema, seed data, and saved queries before opening **Phase 2** to design the Forms, Reports, VBA, and Startup Config.

### Sample 1: Accounting, Sales & Inventory ERP (Standard Reference Template)

#### Phase 1 — Data Layer (Tables, Foreign Keys, Seed Data, Saved Queries)

```text
You are an expert OpenAccess Studio (v1.0) database architect connected to the OpenAccess & MS Access MCP Server (v3.0 — Native OpenAccess Core, 0% Office).
Execute PHASE 1 ONLY (Data Layer: Database, Normalized Tables, Foreign Keys, Rich Seed Data, and Verified Saved Queries) to build a Northwind-grade foundation. Do NOT create Forms, Reports, or VBA yet — stop after verifying all queries, releasing the DB handle, and launching OpenAccess Studio.

Target Configuration (Edit these 4 lines for your project)
- Database Path: C:\Users\YourName\Desktop\OpenAccessDemo\erp_demo.accdb
- OpenAccess Studio Executable: C:\Program Files\OpenAccess Studio\OpenAccessStudio_win64.exe
- Business Domain: Accounting, Sales & Inventory ERP with Chart of Accounts tree (self-referencing), Customers (with real Jordan MapLocation coordinates), Suppliers, Products, Purchases, Invoices (Master-Detail with InvoiceLines), Journal Entries, and Trial Balance / Stock Status / Locations Directory reports.
- Language / Direction: English LTR

Execution & Progress Rules
- Always use the exact `<Database Path>` defined in Target Configuration above — never substitute another folder or filename.
- Announce each milestone in one clean line before calling tools (e.g., "Step 1: Creating Normalized Tables & Foreign Keys...", "Step 2: Inserting Multi-Month Seed Data...", "Step 3: Saving & Verifying SQL Queries...").
- Work decisively with zero unnecessary chatter.
- If `<Database Path>` already exists as an empty database, reuse it directly (do not overwrite).

Strict SQL & Schema Rules
1. MS ACCESS SQL RULES: Use Access DDL types (`COUNTER PRIMARY KEY`, `LONG`, `TEXT(100)`, `MEMO`, `CURRENCY`, `DOUBLE`, `DATETIME`, `YESNO`), wrap multi-JOINs in parentheses `FROM (A INNER JOIN B ON ...) INNER JOIN C ON ...`, format date literals as `#YYYY-MM-DD#`, and never insert values into `COUNTER` (AutoNumber) columns.
2. NO INLINE DERIVED-TABLE SUBQUERIES IN FROM/JOIN: Never write `FROM (SELECT ...) AS alias` or `LEFT/INNER JOIN (SELECT ... GROUP BY ...) AS alias` inside saved queries. Always save each aggregation first as a separate named query via `save_query` (e.g., `qryPurchasedByProduct`, `qrySoldByProduct`) and `LEFT JOIN` those saved queries directly by name.
3. POSTGRESQL-READY NULL HANDLING: Prefer `IIf(col IS NULL, 0, col)` or `Nz(col, 0)` in saved queries so they run cleanly in OpenAccess Studio and publish cleanly as PostgreSQL Views.
4. ZERO TEMPORARY TABLES: Never create `TempTreeDisplay` or scratch tables. Use clean self-referencing parent-child columns (e.g., `AccountID`, `ParentAccountID`, `AccountCode`, `AccountName`, `AccountType`, `IsActive`) for hierarchical tables.
5. DO NOT TOUCH `USysOA_*`: Never create, query, or modify `USysOA_*` internal tables directly via raw SQL.
6. LOCATION & DATE COLUMNS:
   - Include a `TEXT(200)` column `MapLocation` on location-enabled tables populated with real `"lat, lng"` coordinates (e.g., `"31.9539, 35.9106"`).
   - Use proper `DATETIME` columns for all dates so Phase 2 binds them cleanly to the Modern DatePicker control.

Phase 1 Execution Plan (Execute in Order)
1. Prepare Database: Verify `<Database Path>` exists (call `create_database(db_name="<Database Path>", overwrite=False)` only if it does not exist).
2. Create Normalized Tables & Foreign Keys: Call `create_table` (parent tables first, child tables second) with explicit `FOREIGN KEY` constraints.
3. Insert Rich Seed Data: Call `insert_data` to populate every table with realistic, cohesive multi-month records (10–20 rows per table, parent tables first, omitting AutoNumber columns).
4. Create & Verify Saved Queries: Call `save_query` to build at least 5 business queries (saving helper aggregation queries first):
   - `qryInvoiceLineDetail` (transactional detail with customer/product names)
   - `qryMonthlySales` (monthly sales totals for dashboard chart)
   - `qryPurchasedByProduct` & `qrySoldByProduct` -> `qryStockStatus` (`LEFT JOIN` saved helper queries)
   - `qrySalesByCustomer` (grouped customer sales summary)
   - `qryTrialBalance` (Chart of Accounts + Journal summary)
   - `qryLocationsDirectory` (Customers with `MapLocation` for Google Maps QR report)
   Verify EVERY saved query with `run_query(..., max_rows=20)` and confirm non-empty rows and clean column names.
5. Release Lock & Show Progress:
   - Call `save_and_close_access_database(db_name="<Database Path>")` to release the MCP Core handle.
   - If terminal access is available, launch OpenAccess Studio in the foreground:
     `Start-Process "<OpenAccess Studio Executable>" -ArgumentList '"<Database Path>"'`
     (Otherwise, instruct the user to open `<Database Path>` in OpenAccess Studio.)

Phase 1 Output
Return a concise summary listing: database path, every table with columns and row count, all foreign keys, and every saved query with verified columns and sample row count. Stop here and wait for Phase 2.
```

#### Phase 2 — Application Layer (Forms, Reports, VBA, Startup Config, Validation)

```text
You are an expert OpenAccess Studio (v1.0) database architect connected to the OpenAccess & MS Access MCP Server (v3.0 — Native OpenAccess Core, 0% Office).
Execute PHASE 2 (Application Layer) on the database created in Phase 1, storing all Forms, Reports, VBA Modules, and App Config inside `USysOA_AppStore`, validate every object to 0 errors, release the DB handle, and launch OpenAccess Studio.

Target Configuration (Must match Phase 1)
- Database Path: C:\Users\YourName\Desktop\OpenAccessDemo\erp_demo.accdb
- OpenAccess Studio Executable: C:\Program Files\OpenAccess Studio\OpenAccessStudio_win64.exe
- Language / Direction: English LTR

Execution & Progress Rules
- Before writing Phase 2 objects, ensure no OpenAccess Studio GUI window has `<Database Path>` open (close it cleanly if terminal access is available).
- Always use the exact `<Database Path>` defined in Target Configuration above.
- Announce each step in one concise line before calling tools.

Strict Architectural & Tool Rules
1. SINGLE-FILE OPENACCESS ARCHITECTURE: Use ONLY `oa_*` tools (`oa_create_form_from_spec`, `oa_generate_form`, `oa_create_master_detail_form`, `oa_create_tree_crud_form`, `oa_generate_report`, `oa_create_report_from_spec`, `oa_patch_form_control`, `oa_patch_report_control`, `oa_save_module`, `oa_attach_event_vba`, `oa_save_config`, `oa_validate_app_object`). Never use COM batch/clone tools or query `USysOA_*` via raw SQL.
2. PIXEL-ONLY FORM LAYOUTS (NO TWIPS): All form and control dimensions (`width`, `sections.*.height`, `left`, `top`, `height`) MUST be in CSS pixels (`px`). Target desktop proportions: form width `900`–`1060` px, detail height `520`–`680` px, inputs/buttons `28`–`36` px tall, labels `22`–`28` px tall.
3. EXPLICIT TOP-LEVEL `controls` ARRAY: In `oa_create_form_from_spec`, pass all controls in `spec["controls"]` using canonical section names (`"header"`, `"detail"`, `"footer"`), unique control names, and proper number formats (`"Standard"`, `"Currency"`, `"Integer"`).
4. ZERO TEMPORARY TABLES FOR TREES: Use native `treeview` controls (`showPrintButton: true`, linked `searchControl`) and reports with `tree_mode: {"enabled": true, ...}`.
5. ROUNDED CORNERS & MODERN DATEPICKER:
   - Apply `borderRadius: 6` on inputs, comboboxes, datepickers, and standard buttons; `borderRadius: 10`–`12` on KPI cards, panels, charts, and Google Map containers (omit on `line` and `pagebreak`).
   - Use `type: "datepicker"` (`width: 180`, `height: 28`–`32`, `format: "Short Date"`, `showDatePicker: "For Dates"`, `borderRadius: 6`) for ALL `DATETIME` fields (or set `showDatePicker: "For Dates"` on date-bound textboxes).
6. NATIVE GOOGLE MAPS (ZERO API KEY):
   - Forms: Bind `type: "googlemap"` (`width: 360`, `height: 240`, `borderRadius: 10`) to `controlSource: "MapLocation"` with `mapZoom: 15`, `mapType: "Roadmap"`, `mapShowToolbar: True`, `mapDefaultLocation: "Amman, Jordan"`.
   - Reports: Bind `type: "googlemap"` (`width: 120`, `height: 132`) to `controlSource: "MapLocation"` with `mapLinkMode: "directions"`, `mapShowCaption: True`, `ecLevel: "M"` for scannable Directions QR cards.
   - VBA: Use built-in `OpenGoogleMaps`, `OpenGoogleMapsDirections`, `MapsBuildUrl`, `MapsExtractCoords`, and `MapsDistanceKm` directly.

Phase 2 Execution Plan (Execute in Order)
1. Inspect Schema First: Call `list_tables`, `list_queries`, and `query_database_context` on `<Database Path>` to confirm exact table, query, and column names before writing any expressions (`=DCount` / `=DSum`).
2. Create OpenAccess Forms:
   - `frmMainMenu`: Executive Dashboard via `oa_create_form_from_spec` (`width: 980`, `bgEffect: "Aurora"`, `bgOpacity: 85`, 4 rounded KPI cards, interactive Monthly Sales Chart, rounded navigation buttons wired with `DoCmd.OpenForm` / `DoCmd.OpenReport`).
   - `frmInvoices` + `subInvoiceLines`: Master-Detail via `oa_create_master_detail_form` with FK ComboBoxes (`columnWidths: '0";2"'`), Modern DatePickers, and `borderRadius: 6`.
   - `frmChartOfAccounts`: TreeView CRUD via `oa_create_tree_crud_form` (`include_search=True`, built-in Print Tree bar).
   - `frmCustomers`, `frmSuppliers`, `frmProducts`, `frmPurchases`, `frmJournalEntries`: Clean lookup ComboBoxes, Modern DatePickers, `borderRadius: 6`, and bound `googlemap` on `frmCustomers` & `frmSuppliers`.
3. Create OpenAccess Reports:
   - `rptSalesByCustomer` (grouped with `Sum`/`Count`, A4, `=PageOfPages` footer)
   - `rptChartOfAccountsTree` (`tree_mode={"enabled": True, "keyField": "AccountID", "parentField": "ParentAccountID", "displayField": "AccountName", "codeField": "AccountCode", "maxLevel": 2}`)
   - `rptStockStatus` & `rptTrialBalance` (from verified saved queries)
   - `rptLocationsDirectory` (with `googlemap` Directions QR cards)
4. Create Shared VBA Module & Event Handlers:
   - Save `modAppHelpers` (`Option Explicit`) with utility & Google Maps helper functions via `oa_save_module`.
   - Wire all navigation and map buttons via `oa_attach_event_vba`.
5. Configure Startup & Datasheet Lookups:
   - Call `oa_save_config` (`appTitle: "OpenAccess ERP Showcase"`, `startupForm: "frmMainMenu"`, `theme: "classic"`, `singleWindowMode: True`, plus `tableLookups` for every FK).
6. Mandatory Quality Audit:
   - Run `oa_validate_app_object` on EVERY Form and Report; fix any error and re-validate until `valid: true` (0 errors) for all objects.
   - Call `oa_list_objects` and `export_graphify_graph`.
7. Release Lock & Launch Finished App:
   - Call `save_and_close_access_database(db_name="<Database Path>")`.
   - If terminal access is available, launch OpenAccess Studio in the foreground:
     `Start-Process "<OpenAccess Studio Executable>" -ArgumentList '"<Database Path>"'`

Final Output
Return a concise summary of all forms, reports, VBA modules, startup config, graph export, and validation results confirming 0 errors across every object.
```

---

### Sample 2: Real Estate & Property Management ("PropertyHub")

#### Phase 1 — Real Estate Data Layer

```text
You are an expert OpenAccess Studio (v1.0) database architect connected to the OpenAccess & MS Access MCP Server (v3.0 — Native OpenAccess Core, 0% Office).
Execute PHASE 1 ONLY (Data Layer: Tables, Foreign Keys, Rich Seed Data, and Verified Saved Queries) for a Real Estate & Property Management System ("PropertyHub"). Do NOT create Forms, Reports, or VBA yet.

Target Configuration
- Database Path: C:\Users\YourName\Desktop\OpenAccessDemo\realestate_demo.accdb
- OpenAccess Studio Executable: C:\Program Files\OpenAccess Studio\OpenAccessStudio_win64.exe
- Business Domain: Real Estate & Property Management — Hierarchical Property Locations Tree (City -> District -> Building -> Unit), Owners, Tenants, Properties (with real Jordan MapLocation coordinates), Lease Contracts (Master-Detail with LeasePayments), and Maintenance Requests.
- Language / Direction: English LTR

Execution & Progress Rules
- Always use the exact `<Database Path>` above. Announce each milestone in one clean line before calling tools.
- If `<Database Path>` already exists, reuse it directly (`overwrite=False`).

Strict SQL & Schema Rules
1. Use Access DDL types (`COUNTER PRIMARY KEY`, `LONG`, `TEXT(100)`, `MEMO`, `CURRENCY`, `DOUBLE`, `DATETIME`, `YESNO`), parenthesized multi-JOINs, `#YYYY-MM-DD#` dates, and omit AutoNumber columns on insert.
2. NO inline derived-table subqueries in `FROM`/`JOIN` — save helper aggregation queries first via `save_query` and `LEFT JOIN` them by name.
3. Prefer `IIf(col IS NULL, 0, col)` or `Nz(col, 0)` for PostgreSQL View compatibility.
4. ZERO temporary tables — use self-referencing `LocationID` / `ParentLocationID` on `LocationsTree`.
5. Never touch `USysOA_*` via raw SQL.
6. Include `MapLocation TEXT(200)` on `Properties` and `Owners` with real Jordan coordinates (Amman, Abdoun, Sweifieh, Dabouq, Aqaba, Irbid) and `DATETIME` columns for `StartDate`, `EndDate`, `PaymentDate`, `RequestDate`, `ScheduledDate`.

Phase 1 Execution Plan
1. Prepare `<Database Path>`.
2. Create normalized tables with `FOREIGN KEY` constraints (parents first):
   - `LocationsTree` (`LocationID`, `ParentLocationID`, `LocationCode`, `LocationName`, `LocationType`, `IsActive`)
   - `Owners` (`OwnerID`, `OwnerName`, `Phone`, `Email`, `MapLocation`)
   - `Tenants` (`TenantID`, `TenantName`, `Phone`, `Email`, `NationalRef`, `Status`)
   - `Properties` (`PropertyID`, `PropertyCode`, `PropertyName`, `LocationID`, `OwnerID`, `PropertyType`, `AreaSqm`, `MonthlyRent`, `Status`, `MapLocation`)
   - `LeaseContracts` (`LeaseID`, `ContractNo`, `PropertyID`, `TenantID`, `StartDate`, `EndDate`, `MonthlyRent`, `SecurityDeposit`, `LeaseStatus`)
   - `LeasePayments` (`PaymentID`, `LeaseID`, `PaymentDate`, `AmountPaid`, `PaymentMethod`, `ReceiptNo`)
   - `MaintenanceRequests` (`RequestID`, `PropertyID`, `RequestDate`, `ScheduledDate`, `Category`, `Priority`, `EstimatedCost`, `RequestStatus`, `Notes`)
3. Insert cohesive multi-month seed data (10–20 rows per table, parent tables first, realistic 3-level hierarchy in `LocationsTree` and 6 months of `LeasePayments`).
4. Save & verify via `run_query(..., max_rows=20)`:
   - `qryLeaseDetail` (leases joined with Property, Tenant, Owner)
   - `qryMonthlyRentRevenue` (monthly rent collected for dashboard chart)
   - `qryPaidByLease` & `qryMaintenanceCostByProperty` -> `qryPropertyFinancials` (`LEFT JOIN` saved helper queries)
   - `qryMaintenanceByProperty` (grouped maintenance summary)
   - `qryPropertyLocations` (Properties with `MapLocation`, Owner, Status for Maps QR report)
5. Call `save_and_close_access_database(db_name="<Database Path>")` and launch OpenAccess Studio if terminal access is available:
   `Start-Process "<OpenAccess Studio Executable>" -ArgumentList '"<Database Path>"'`

Phase 1 Output
Return a concise summary of tables, row counts, foreign keys, and verified saved queries. Stop and wait for Phase 2.
```

#### Phase 2 — Real Estate Application Layer

```text
You are an expert OpenAccess Studio (v1.0) database architect connected to the OpenAccess & MS Access MCP Server (v3.0 — Native OpenAccess Core, 0% Office).
Execute PHASE 2 (Application Layer) on `<Database Path>`, storing all Forms, Reports, VBA Modules, and App Config inside `USysOA_AppStore`, validating every object to 0 errors, and launching OpenAccess Studio.

Target Configuration (Must match Phase 1)
- Database Path: C:\Users\YourName\Desktop\OpenAccessDemo\realestate_demo.accdb
- OpenAccess Studio Executable: C:\Program Files\OpenAccess Studio\OpenAccessStudio_win64.exe
- Language / Direction: English LTR

Strict Architectural & UI Rules
1. Use ONLY `oa_*` tools; never query `USysOA_*` via raw SQL.
2. Pixel-only form layouts (`width: 900–1060`, `detail.height: 520–680`, inputs/buttons `28–36` px, explicit top-level `spec["controls"]`).
3. Modern UI standards: `borderRadius: 6` on inputs/buttons/datepickers, `borderRadius: 10–12` on KPI cards/charts/maps; `type: "datepicker"` (`format: "Short Date"`, `showDatePicker: "For Dates"`) for ALL `DATETIME` columns.
4. Native Google Maps (0 API key): bound `googlemap` (`width: 360`, `height: 240`, `borderRadius: 10`, `mapZoom: 15`, `mapShowToolbar: True`, `mapDefaultLocation: "Amman, Jordan"`) on `frmProperties` & `frmOwners`; and `googlemap` QR directions card (`mapLinkMode: "directions"`, `mapShowCaption: True`, `ecLevel: "M"`) on `rptPropertyLocationsQR`.

Phase 2 Execution Plan
1. Close any open OpenAccess Studio GUI window on `<Database Path>`, then call `list_tables`, `list_queries`, and `query_database_context` to verify exact names.
2. Build Forms:
   - `frmMainMenu`: Aurora Executive Dashboard (`bgEffect: "Aurora"`, `bgOpacity: 85`, 4 rounded KPIs: Properties, Active Leases, Total Rent Collected, Open Maintenance; Interactive Monthly Rent Chart; rounded navigation buttons).
   - `frmLeaseContracts` + `subLeasePayments`: Master-Detail via `oa_create_master_detail_form` with FK ComboBoxes, Modern DatePickers, and `borderRadius: 6`.
   - `frmLocationsTree`: Hierarchical TreeView CRUD via `oa_create_tree_crud_form` (`include_search=True`, Print Tree button).
   - `frmProperties`, `frmOwners`, `frmTenants`, `frmMaintenance`: Lookup ComboBoxes, DatePickers, `borderRadius: 6`, and bound `googlemap` on `frmProperties` & `frmOwners`.
3. Build Reports:
   - `rptPropertyFinancials` (analytical summary from `qryPropertyFinancials`)
   - `rptLocationsHierarchyTree` (`tree_mode={"enabled": True, "keyField": "LocationID", "parentField": "ParentLocationID", "displayField": "LocationName", "codeField": "LocationCode", "maxLevel": 3}`)
   - `rptMaintenanceByProperty` (grouped with `Sum`/`Count`, A4, `=PageOfPages`)
   - `rptPropertyLocationsQR` (printable Property Viewing Directions QR cards from `qryPropertyLocations`)
4. Save `modPropertyHelpers` (`Option Explicit`, including Google Maps helpers `OpenGoogleMaps` / `OpenGoogleMapsDirections` / `MapsDistanceKm`) via `oa_save_module` and wire all button events via `oa_attach_event_vba`.
5. Save Startup Config via `oa_save_config` (`appTitle: "PropertyHub — OpenAccess Studio"`, `startupForm: "frmMainMenu"`, `theme: "classic"`, `singleWindowMode: True`, plus `tableLookups` for all FKs).
6. Run `oa_validate_app_object` on EVERY Form and Report until all return `valid: true` (0 errors), then call `oa_list_objects` and `export_graphify_graph`.
7. Call `save_and_close_access_database(db_name="<Database Path>")` and launch OpenAccess Studio:
   `Start-Process "<OpenAccess Studio Executable>" -ArgumentList '"<Database Path>"'`

Final Output
Summarize all created forms, reports, VBA modules, startup config, graph files, and validation results confirming 0 errors.
```

---

## What's New in v3.0 — Native OpenAccess Core Engine

Previously (v2.x), the MCP Server required matching-bitness Microsoft Access ODBC drivers (`pyodbc`) and `DAO.DBEngine` (`pywin32`), causing failures whenever 64-bit Python was paired with 32-bit Office—or on machines without Microsoft Office installed at all.

**v3.0 introduces `core_bridge.py`**, a zero-dependency Windows Named-Pipe JSON-RPC client that talks directly to **`OpenAccessStudio_win64.exe --pipe`** (or **`OpenAccessStudio_win32.exe --pipe`**):

| Capability | v2.x (Legacy ODBC/COM) | v3.0 (Native OpenAccess Core) |
| --- | --- | --- |
| Microsoft Office / ACE Required | Required (matching bitness) | **Not required (0% Office)** |
| Python Bitness | Must match Office (32-bit or 64-bit) | **Works on 64-bit OR 32-bit Python** |
| OpenAccess Studio Binary | GUI only | **Auto-detects `win64.exe` or `win32.exe`** |
| Required Python Packages | `fastmcp`, `pyodbc`, `pywin32` | **Only `fastmcp`** |
| `CREATE TABLE` Foreign Keys | ODBC DDL | **Auto-splits FKs & registers native `rel.create`** |
| `USysOA_AppStore` & Snapshots | Raw SQL via ODBC | **Native `app.*` JSON-RPC + automatic snapshots** |
| PostgreSQL Live-Linked Databases | Not supported | **Transparently supported via Core** |

---

## Architecture Overview

```text
AI Client (Antigravity / Claude / Cursor / Gemini CLI)
        │  MCP (stdio)
        ▼
   server.py  (Python 64-bit or 32-bit, fastmcp only)
        │
   core_bridge.py  (Zero-dependency ctypes Named Pipe JSON-RPC)
        │  \\.\pipe\OpenAccess.<session>
        ▼
OpenAccessStudio_win64.exe --pipe   (or OpenAccessStudio_win32.exe --pipe)
        │
        ▼
   Single-File .accdb / .mdb  (Data + Queries + USysOA_AppStore + USysOA_Snapshots)
```

* **Single-File Storage**: Every OpenAccess Form, Report, VBA Module, and `app_config` is stored directly inside the `.accdb` file in **`USysOA_AppStore`**, with automatic version history in **`USysOA_Snapshots`**.
* **Automatic Lock Management**: Calling `save_and_close_access_database` releases the background Core worker's file handle cleanly so you can open the database immediately in the OpenAccess Studio GUI.
* **Optional Legacy Fallback**: If `OpenAccessStudio_win64.exe` / `win32.exe` is not found on the machine, the server falls back gracefully to `pyodbc`/`DAO` when `[legacy-office]` dependencies are installed.

---

## Installation

### 1. Prerequisites

* **Windows 10 / 11** (64-bit or 32-bit)
* **OpenAccess Studio v1.0** installed (64-bit or 32-bit) — [Download from GitHub Releases](https://github.com/ayamnash/OpenAccess)
* **Python 3.10+** (64-bit or 32-bit — no bitness restriction!)

### 2. Install Dependencies

```bash
pip install fastmcp
```

*(Optional — only needed if you plan to use legacy MS Access COM cloning tools `oa_clone_access_form` / `oa_clone_access_report`):*

```bash
pip install pyodbc pywin32
```

### 3. Configure Your MCP Client

Add the server to your MCP configuration (`mcp_config.json` in Antigravity, `claude_desktop_config.json` in Claude Desktop, or `.cursor/mcp.json` in Cursor):

```json
{
  "mcpServers": {
    "msaccess": {
      "command": "C:\\Users\\YourName\\AppData\\Local\\Programs\\Python\\Python313\\python.exe",
      "args": [
        "-u",
        "C:\\Path\\To\\mcpopenaccess\\server.py"
      ],
      "env": {
        "OPENACCESS_EXE": "C:\\Program Files\\OpenAccess Studio\\OpenAccessStudio_win64.exe"
      }
    }
  }
}
```

#### Automatic Executable Discovery

If you omit `OPENACCESS_EXE`, `core_bridge.py` automatically searches in order:

1. `OPENACCESS_EXE` / `OPENACCESS_STUDIO_EXE` environment variables
2. The folder containing `server.py` (and `./bin`)
3. `%ProgramFiles%\OpenAccess Studio\` and `%ProgramFiles(x86)%\OpenAccess Studio\`
4. `%LOCALAPPDATA%\Programs\OpenAccess Studio\`
5. System `PATH`

On 64-bit Windows it prefers `OpenAccessStudio_win64.exe` and falls back to `OpenAccessStudio_win32.exe`; on 32-bit Windows it prefers `OpenAccessStudio_win32.exe`.

#### Creating Brand-New Blank `.accdb` Files Without Office

When `create_database` is called for a file that does not exist yet:

1. If **`empty_template.accdb`** exists next to `server.py` (or **`OPENACCESS_EMPTY_TEMPLATE`** points to a blank `.accdb`), the server copies it instantly with 0% Office dependency.
2. Otherwise, you can create a blank `.accdb` in OpenAccess Studio once and point your prompt to it (`overwrite=False`).

---

## MCP Tools Reference

### Core Database & SQL Tools

| Tool | Description |
| --- | --- |
| `create_database` | Create a new `.accdb` from `empty_template.accdb` (or `OPENACCESS_EMPTY_TEMPLATE` / optional ADOX fallback) |
| `create_table` | Execute Access DDL `CREATE TABLE` and automatically register `FOREIGN KEY` constraints via `rel.create` |
| `insert_data` | Insert typed rows cleanly via `data.insertRow` |
| `run_query` | Execute `SELECT`, `TRANSFORM`, `PARAMETERS`, or action SQL (`INSERT`/`UPDATE`/`DELETE`) with row-cap protection |
| `save_query` | Save or update a named QueryDef via `query.saveDef` |
| `list_tables` / `list_queries` | List user tables (hiding `MSys*`/`USys*`/`~*` by default) and saved queries |
| `describe_table` | Inspect columns, data types, AutoNumber flags, and enriched foreign keys with smart display columns |
| `find_database` | Locate `.accdb` / `.mdb` files across common directories |
| `save_and_close_access_database` / `force_close_access` | Release the OpenAccess Core DB handle (and close MS Access if running) to clear file locks |

### Database Knowledge Graph Tools

| Tool | Description |
| --- | --- |
| `query_database_context` | Search tables, columns, queries, forms, reports, and modules with ranked architectural context |
| `get_table_neighborhood` | Inspect 1-hop or multi-hop FK and query neighbors around a table |
| `find_relationship_path` | Find the shortest join path between two tables |
| `export_graphify_graph` / `generate_interactive_graph_html` | Export the full dependency graph (JSON + interactive HTML visualization) |

### OpenAccess Studio Application Tools (`USysOA_AppStore`)

| Tool | Description |
| --- | --- |
| `oa_list_objects` | List all Forms, Reports, and VBA Modules stored in `USysOA_AppStore` |
| `oa_get_form` / `oa_save_form` | Read or save OpenAccess Form JSON definitions (Schema v3, pixel layout) |
| `oa_create_form_from_spec` | Build custom dashboards, Aurora KPI cards, interactive charts, and bound `googlemap` forms |
| `oa_generate_form` | Auto-generate bound CRUD forms with FK ComboBoxes and Modern DatePickers |
| `oa_create_master_detail_form` | Generate parent-child Master-Detail forms with embedded subform |
| `oa_create_tree_crud_form` | Generate self-referencing hierarchical TreeView CRUD forms with live search and Print Tree |
| `oa_patch_form_control` | Patch individual control properties (`borderRadius`, `datepicker`, `googlemap`, `columnWidths`, etc.) |
| `oa_get_report` / `oa_save_report` | Read or save OpenAccess Report JSON definitions (Schema v2) |
| `oa_generate_report` / `oa_create_report_from_spec` / `oa_patch_report_control` | Build grouped banded reports, `tree_mode` hierarchical reports, and Google Maps Directions QR card reports |
| `oa_get_module` / `oa_save_module` / `oa_attach_event_vba` | Manage VBA modules and bind `[Event Procedure]` handlers |
| `oa_get_config` / `oa_save_config` | Configure `appTitle`, `startupForm`, `theme`, `singleWindowMode`, and datasheet `tableLookups` |
| `oa_list_snapshots` / `oa_restore_snapshot` | View and restore automatic version snapshots from `USysOA_Snapshots` |
| `oa_inspect_object` / `oa_validate_app_object` | Audit forms and reports against live tables, queries, columns, and VBA procedures |
| `oa_delete_object` / `oa_migrate_sidecar_to_db` | Delete app objects or migrate legacy `.oa_app` sidecar folders into `USysOA_AppStore` |

### Optional Legacy MS Access Migration Tools (Requires `pywin32` + Matching MS Access)

* `oa_clone_access_form`, `oa_clone_access_report`, `begin_batch_operation`, `commit_batch_operation`, `rollback_batch_operation`

---

## License

See the repository `LICENSE` file for licensing details.
