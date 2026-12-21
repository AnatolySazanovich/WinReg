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

---
## Quick Start

1. **Requirements:** Windows 10/11 (64-bit), Microsoft Excel & Access Database Engine (`ACE.OLEDB.12.0`). Enable **Trust access to the VBA project object model** in Excel (*File → Options → Trust Center → Macro Settings*).
2. **Build Add-ins (First Run):** Extract the release archive to a local folder (e.g., `J:\WinReg`) and run `Install_WinReg.bat` to assemble the `.xlam` add-ins. *(If a background `EXCEL.EXE` process locks a file, run `KillExcel.bat` first).*
3. **Test 1 (Live Engine across one or two PCs):** Run `Test1_On_Full_Pipeline.bat` (or step-by-step: `Step1_On_PC1_Snapshot1.bat` → `Step2_On_PC2_Snapshot2.bat` → `Step3_Compare_1_vs_2_ToExcel.bat`).
4. **Test 2 (Low-Level Offline Binary Hive Engine):** Run `Test2_LL_Full_Pipeline.bat` as Administrator (or place offline `SYSTEM_PC1.hiv` / `SYSTEM_PC2.hiv` files into `Hives\` and run `Step1_LL_Hive1_ToDWH.bat` → `Step2_LL_Hive2_ToDWH.bat` → `Step3_Compare_1_vs_2_ToExcel.bat`).
5. **Encoding Note:** VBA source files (`.bas`/`.cls`) use **ANSI (Windows-1251)**; `.bat` scripts use **UTF-8 without BOM** (`chcp 65001`).

> *Note: Legacy v3.0 remains available in the repository history under tag [`v3.0.0`](../../releases/tag/v3.0.0).*

## Author

**Anatoly Sazanovich** — Data Engineering & Systems Architecture
