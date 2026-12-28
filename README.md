# WinReg DWH — Windows Registry Auditor Based on Data WareHouse

> **[Русская версия документации (README_RU.md)](README_RU.md)**

**WinReg DWH** is an autonomous, zero-dependency Windows Registry auditor and relational Data Warehousing system built on **Win32 API**, **Direct Binary Hive Parsing (`regf`)**, **VBA**, **Microsoft Access (`AccDB`)**, and **Excel**.

---

## Core Concepts

* **DWH (Data WareHouse):** A dedicated system for storing and managing large volumes of data consolidated from multiple sources for analytics and reporting. In WinReg DWH, the warehouse serves as an independent foundation for collecting registry snapshots (`IPNT`), enabling unlimited downstream analytical projects.
* **CC (Collation + Comparison):** A two-stage reconciliation process—first **collating** records by structure, then **comparing** their attributes. The output table **`RG.CC`** is named after **C**ollation and **C**omparison.
* **Why 3D Reconciliation?** Every entry is evaluated across three dimensions:
  1. **`CCK`** — Collation of text keys (registry path and value name);
  2. **`CCV`** — Comparison of data types and values (including 64-bit hashes of binary `BLOB`s);
  3. **`CCN`** — Comparison of numeric keys (hierarchical coordinate classification codes `SORT_PATH`).

---

## Modular Architecture (v4.0)

1. **WinReg DWH by Win32 API (`RegToDWH`):** Live registry acquisition via `advapi32.dll` (`RegOpenKeyExW`, `RegEnumKeyExW`, `RegEnumValueW`) **without freezing system operations** during traversal.
2. **WinReg DWH by Low Level (`LLtoDWH`):** Direct binary parser for raw Windows registry hive files (`regf`, `nk`, `vk`, `lf/lh/li/ri`, `db`). Essential for **dead/unbootable (`BSOD`) systems** and offline disk forensics (~1.8 s to parse a 32 MB `SYSTEM` hive).
3. **3D Point Reconciliation (`DWHAnalytics`):** Streaming 2-way Merge Join (`O(1)` RAM) between any two DWH snapshots, exporting differences to a compact **`RG.CC`** Excel workbook.
4. **Hybrid Storage Routing (JCL-inspired `DD` Dictionary):** Decouples logical datasets (`PNTS`, `DWH`, `CC`) from physical backends (`EXCEL`, `ACCDB`), keeping multi-million-row `DWH` snapshots in fast local `AccDB` without client-server network overhead while delivering clean reports in `Excel`.

---

## What's New in v4.0 (v4.0 vs v3.0)

| Feature | v4.0 (New: Universal DWH & Forensics) | Replaces in v3.0 (Classic Model) |
| :--- | :--- | :--- |
| **Data Schema** | **Single universal vertical table (`RG.DWH`)** + `RG.CC` mart | Multi-table horizontal (`KEYS`, `VALS`, `KVALS`, `CCKVALS`) |
| **Nesting Depth** | **Unlimited depth** (`Nmm = 1..N`), 100% full registry tree | Capped at 15 levels (`K01..K15`) |
| **Acquisition Engines** | **Dual engines:** Live API (`RegToDWH`) + **Low-Level Binary Hive Parser (`LLtoDWH` / `regf`)** | Live Win32 API only (`WinRegCore`) |
| **Dead OS / BSOD Recovery** | **Supported:** parses raw `SYSTEM`/`SOFTWARE`/`NTUSER.DAT` files | Not supported (requires booted OS) |
| **Storage Routing** | **JCL-inspired `DD` Dictionary** (`DefaultDD` / `jobDD`) for hybrid `AccDB + Excel` | Fixed single-DBMS target per job |
| **3D Diff Algorithm** | **Streaming 2-Way Merge Join (`O(1)` RAM)** with on-the-fly diff filtering | Full-table Sort + Merge Join (`KVALS` -> `CCKVALS`) |
| **Binary `BLOB` Handling** | **External files (`DWH_Registry_BLOBs\`)** with 64-bit content hashes (`LEN/H`) | Truncated / hex-encoded in cells |

## What's New in v4.1.0 (Integrity Audit, CAS Deduplication & Inline `HEX:`)

* **Inline Binary Payloads (`HEX:`):** Binary values up to `64` bytes (`INLINE_BIN_MAX_BYTES = 64`, up to `132` characters including the `HEX:` prefix) are stored directly inside `DWH.Kmm`, keeping rows compact and avoiding thousands of tiny files.
* **Content-Addressed BLOB Storage (`DWH_Registry_BLOBs\CAS\`):** Binary values over `64` bytes (`.bin`) and strings over `2 000` UTF-8 bytes (`.txt`) are saved once under `CAS\<SHA256>.bin` / `CAS\<SHA256>.txt` (`BLOB:LEN=0000000184|CAS\<SHA256>.bin`, zero-padded 10-digit byte length up to `9 999 999 999` bytes so `ORDER BY Kmm DESC` sorts largest payloads first without duplicating `H=<SHA256>`). Across two `HKLM\SYSTEM` snapshots (`12 854` external `BLOB:` references), deduplication reduces disk storage to **`1 871` unique files (`1 904 386` bytes)**, down from `18 928` files per snapshot before inline `HEX:` and CAS.

* **Extended `PNTS` Metadata (17 Columns) & Two-Level `SHA-256` Audit:** `PNTS` now tracks `MAXLVL`, `SizeS`, `SizeT`, `CRCS` (source seal), `CRCT` (verified target seal), `SRC`, and `TGT` (`SQLaccess\ReCreate_RG_Pnts.SQLaccess` also defines `CREATE UNIQUE INDEX UX_PNTS_IPNT ON PNTS (IPNT)`). Module `DWHIntegrityAudit.bas` (invoked via `J4304VerifyIntegrity`) hashes `TDWH|Nmm|Kmm` rows (`ORDER BY IDWH ASC`) in `50 000`-row batches and verifies `CAS\` file existence, byte length, and `SHA-256` before reports run.
* **Dedicated Reconciliation Jobs:**
  * `J4302FullCCToAccDB` — verifies integrity of both snapshots (`writeCrctStr = "0"`) and writes the full `CC` table into `TS_RG_CC.accdb`.
  * `J4303DiffCCToExcel` — verifies integrity of both snapshots (`writeCrctStr = "0"`) and exports only differences into `TS_RG_CC.xlsx`.
  * `J4304VerifyIntegrity` — standalone acceptance (`writeCrctStr = "1"`, records initial `CRCT`) and pre-report audit (`writeCrctStr = "0"`, never overwrites `CRCT` on mismatch).
* **SQL Analytics Pack (`SQLdbvis/`):** Updated to eight scripts (`00_DWH_TDWH_Breakdown.sqldbvis` – `07_DWH_Inline_HEX_vs_BLOB.sqldbvis`, saved as UTF-8 with BOM).

## WinReg DWH v4.1.1

* **Added `SQLdbvis/08_DWH_Top_CAS_Duplicates.sqldbvis`:** Lists the top 20 most duplicated external `CAS` BLOB references inside `IPNT = 1` (`TDWH = 4`, `Kmm LIKE 'BLOB:%'`).
* **Added `SQLdbvis/09_DWH_Trace_Parent_By_IDWH.sqldbvis`:** Performs a fast lookup of the 25 nearest preceding registry keys (`TDWH = 1`) within a configurable `5 000`-row window before a target `IDWH`, with bilingual usage notes in the query header.
* **Updated Documentation:** Extended the `SQLdbvis/` query range in `README.md` and `README_RU.md` to `00_DWH_TDWH_Breakdown.sqldbvis` – `09_DWH_Trace_Parent_By_IDWH.sqldbvis`.

---
## What's New in v4.2.0 (Chained Multi-Hive LL Engine & Symmetric ON vs LL Cross-Check)

* **Semicolon-Separated Multi-Hive Lists (`LLCore.LLtoDWH` & `WinRegDWHCore.RegToDWH`):** Both engines accept matching `;`-delimited lists (for example, `HKLM\SYSTEM;HKLM\SAM;HKU\.DEFAULT` paired with `Hives\SYSTEM.hiv;Hives\SAM.hiv;Hives\DEFAULT.hiv`) into a single `IPNT` snapshot with shared `IDWH` chains, `CAS\` deduplication, and `SHA-256` sealing (`J4300OnToAccDB` and `J4301LLOfflineHive` updated to match).
* **Per-Key Enumeration Deduplication (`WinRegDWHCore.ScanDwhNode`):** Added `seenKeys` (`Scripting.Dictionary`, `vbTextCompare`) to skip duplicate subkey names returned by `RegEnumKeyExW` on live kernel symlinks (such as `HKLM\SYSTEM\CurrentControlSet`).
* **Symmetric Cross-Engine Pipeline (`Test4_On_vs_LL_SameHives.bat`):** Saves fresh hives via `reg save`, loads `IPNT = 1` via `ON` and `IPNT = 2` via `LL` from the same list, and builds full `CC` in `TS_RG_CC.accdb`. Across `172 914` matched parameters (`CCK = 3`), zero parser decoding discrepancies were observed; the only `13` value differences (`CCV = 1`) reflect live `bam`, `W32Time`, `IdentityCRL` DPAPI timestamps, and Office Click-to-Run VFS path virtualization inside `EXCEL.EXE`.



## Quick Start

1. **Requirements:** Windows 10/11 (64-bit), Microsoft Excel & Access Database Engine (`ACE.OLEDB.12.0`). Enable **Trust access to the VBA project object model** in Excel (*File → Options → Trust Center → Macro Settings*).
2. **Build Add-ins (First Run):** Extract the release archive to a local folder (e.g., `J:\WinReg-4.0.2`) and run `Install_WinReg.bat` to assemble the `.xlam` add-ins. *(If a background `EXCEL.EXE` process locks a file, run `KillExcel.bat` first).*
3. **Test 0 (Initialize Clean Storage):** Run `Test0_Init_Pipeline.bat` (calls `Step0_Init_Storage.bat`) to recreate empty `TS_RG_Pnts.xlsx` and `TS_RG_DWH.accdb` before starting a new snapshot series. All loader steps always append to existing storage.
4. **Test 1 (Live Engine across one or two PCs):** Run `Test1_On_Full_Pipeline.bat` (or step-by-step: `Step1_On_PC1_Snapshot1.bat` → `Step2_On_PC2_Snapshot2.bat` → `Step3_Compare_1_vs_2_ToExcel.bat`).
5. **Test 2 (Low-Level Offline Binary Hive Engine):** Run `Test2_LL_Full_Pipeline.bat` as Administrator (or place offline `SYSTEM_PC1.hiv` / `SYSTEM_PC2.hiv` files into `Hives\` and run `Step1_LL_Hive1_ToDWH.bat` → `Step2_LL_Hive2_ToDWH.bat` → `Step3_Compare_1_vs_2_ToExcel.bat`).
6. **Test 3 (Full `CC` Table into `AccDB` for SQL Analytics):** After loading `IPNT=1` and `IPNT=2` (via `Test 1` or `Test 2`), run `Test3_FullCC_ToAccDB_Pipeline.bat` (calls `Step3_Compare_1_vs_2_ToAccDB.bat` → `J4302FullCCToAccDB`). It verifies integrity of both snapshots (`CRCS = CRCT` and `CAS\` files) and writes the complete `CC` table into `TS_RG_CC.accdb` for queries `05_CC_Changes_Breakdown.sqldbvis` and `06_CC_Modified_Values.sqldbvis` in DbVisualizer.
7. **Encoding Note:** VBA source files (`.bas`/`.cls`) use **ANSI (Windows-1251)**; `.bat` scripts use **UTF-8 without BOM** (`chcp 65001`).


> *Note: Legacy v3.0 remains available in the repository history under tag [`v3.0.0`](../../releases/tag/v3.0.0).*


## SQL-Based Analytics (UCanAccess + DbVisualizer)

You can query `TS_RG_DWH.accdb` and `TS_RG_CC.accdb` directly with SQL using ready-made scripts from the `SQLdbvis/` folder (`.sqldbvis` files).

1. **Install DbVisualizer Free:** Download the client from [DbVisualizer Download](https://dbvis.com "DbVisualizer Free official download").
2. **Download the UCanAccess JDBC driver:** Get the archive from [UCanAccess on SourceForge](https://sourceforge.net "UCanAccess JDBC driver official download SourceForge") (or [UCanAccess on GitHub](https://github.com "UCanAccess JDBC driver GitHub repository")) and register its JAR files in DbVisualizer (*Tools → Driver Manager → Create Driver*).
3. **Create a connection to `TS_RG_DWH.accdb`:**
   1. In the **Databases** pane, click **+** (**Create Database Connection**).
   2. Set **Name** to `WinReg_AccDB_DWH`.
   3. Keep **Settings Format** set to **Server Info** and select **Microsoft Access (UCanAccess)** in **Driver Type**.
   4. In **Database File**, enter the plain file path **without** the `jdbc:ucanaccess://` prefix (DbVisualizer adds it automatically in **Server Info** mode):
      ```text
      J:\DWH_Registry_AccDB_DWH\TS_RG_DWH.accdb
      ```
      *(Replace `J:` with your drive letter if needed; for reconciliation results, point to `...\DWH_Registry_AccDB_CC\TS_RG_CC.accdb`. For multi-hundred-MB full snapshots, switch **Settings Format** to **Database URL** and append `;memory=false` so UCanAccess keeps data on disk instead of loading the entire file into RAM: `jdbc:ucanaccess://J:/DWH_Registry_AccDB_DWH/TS_RG_DWH.accdb;memory=false`).*
   5. Leave **Database Userid** and **Database Password** empty, then click **Connect**.
   
4. **Run `.sqldbvis` queries:** Open any file from `SQLdbvis/` (`00_DWH_TDWH_Breakdown.sqldbvis – 12_CC_Changed_Services.sqldbvis`), choose `WinReg_AccDB_DWH` in **Database Connection**, and execute it. Keep default comment stripping enabled (*Tool Properties → General → SQL Commander → Strip Comments*).
 

5. **Alternative (Windows ODBC):** You can also install the 64-bit [Microsoft Access Database Engine 2016 Redistributable](https://microsoft.com "Microsoft Access Database Engine 2016 Redistributable official download") and configure a DSN via `odbcad32.exe` using **Microsoft Access Driver (*.mdb, *.accdb)**.

## DWH Table Schema & `TDWH` Codes

All snapshots live in a single vertical table `DWH`, where every registry node is stored as ordered rows within a point `IPNT`:

| Column | Type | Meaning |
| :--- | :--- | :--- |
| `IPNT` | `LONG` | Snapshot (checkpoint) identifier |
| `IDWH` | `LONG` | Monotonic descent chain number inside `IPNT` (increments when `Nmm <= prevNmm`; `(IPNT, IDWH, Nmm)` is unique) |
| `TDWH` | `INTEGER` | Record type code (`1`..`4`, see below) |
| `Nmm` | `INTEGER` | Vertical depth coordinate in the tree (`1..N`, no 15-level cap) |
| `Kmm` | `MEMO / TEXT` | Payload text (key segment, value name, type code, scalar value, or `BLOB:...` ref) |

| `TDWH` | Meaning |
| :---: | :--- |
| **`1`** | Registry key (subkey segment at depth `Nmm`) |
| **`2`** | Value name belonging to the preceding key |
| **`3`** | Registry value data type (`REG_SZ`, `REG_DWORD`, `REG_BINARY`, etc.) |
| **`4`** | Value data payload or external reference `BLOB:<relPath>\|LEN=<bytes>\|H=<16hex>` |

## Author

**Anatoly Sazanovich** — Data Engineering & Systems Architecture
