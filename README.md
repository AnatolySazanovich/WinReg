# WinReg DWH — Windows Registry Relational Snapshot & 3D Differential Analysis (VBA / Excel)

*[Читать на русском (README_RU.md)](README_RU.md)*

**WinReg DWH** is a standalone relational modeling, snapshot, and 3D differential analysis engine for the Windows Registry built on **Win32 Registry API** and **Microsoft Excel (VBA / ADODB)**.

The system transforms the hierarchical Windows Registry tree into a normalized relational storage model with a coordinate path vector (`LVL`, `N01..N15`, `K01..K15`), enabling you to capture point-in-time snapshots (`IPNT`) and detect any added, deleted, or modified registry keys and values between snapshots.

---

## Why WinReg DWH?

Standard Windows tools (`regedit.exe`, `reg export`) store registry data as flat, unstructured text files that are difficult to query, filter, or compare reliably across large trees. **WinReg DWH** bridges this gap by bringing Data Warehouse (DWH) principles directly to Windows system administration:

* **Zero External Dependencies:** Runs natively on any Windows workstation with 64-bit Excel—no SQL Server, Python, or third-party agents required.
* **SQL-Like Querying & Filtering:** Converts nested registry hives into tabular datasets (`KEYS`, `VALS`, `KVALS`), allowing instant AutoFilter, pivot analysis, and `ADODB` SQL queries.
* **Accurate Before/After Auditing:** Ideal for tracking software installations, system updates, GPO deployments, or malware/configuration drift between two points in time (`IPNT = 1` vs `IPNT = 2`).
* **Enterprise Mainframe-Style Reliability:** Uses a layered `INI -> API -> PGM -> JOB` architecture with buffered streaming (`ADODB Merge Join`) to handle hundreds of thousands of registry entries without memory overflow.

---

## Key Features

* **Direct Win32 Registry API Access:** Scans keys and values of all types (`REG_SZ`, `REG_EXPAND_SZ`, `REG_MULTI_SZ`, `REG_DWORD`, `REG_QWORD`, `REG_BINARY`, etc.) with safe handling of large binary objects (LOB) and protection against hangs on locked keys.
* **Targeted & Multi-Branch Scanning (`branchList`):** Supports dumping either the entire registry (`HKCR`, `HKCU`, `HKLM`, `HKU`, `HKCC`) or a custom list of target branches in a single pass into a unified `IPNT` snapshot.
* **Streaming Data Processing (`ADODB Merge Join`):** Joins the keys table (`KEYS`) and values table (`VALS`) into an analytical data mart (`KVALS`) via a server-side `ACE.OLEDB` cursor without exhausting RAM.
* **3D Differential Analysis (`CCKVALS`):** Automatically classifies changes between two snapshots (`IPNT1` and `IPNT2`) using status codes:
  * `CCK = 1` — records added or modified in snapshot 2;
  * `CCK = 2` — records present in snapshot 1 and deleted in snapshot 2;
  * `CCK = 3` — unchanged records across both snapshots.
* **Batch Pipeline Execution (JCL-inspired):** Executes a sequence of `JOB` steps inside a single background Excel session via `.bat` and `cscript`.

---

## Architecture

The project is organized into a multi-layer modular architecture (8 `.xlam` add-ins), isolating each layer's responsibilities:

| Layer | Add-ins | Responsibility |
| :--- | :--- | :--- |
| **Jobs (JOB)** | `WinRegJob` | Batch pipeline scenarios (`J3111`–`J3141`) and stage launchers (`J3101`–`J3103`) |
| **Business Logic (PGM)** | `WinRegPgm`, `WinLockPgm` | Registry traversal engine (`WinRegCore`), storage driver (`ExcelDriver`), streaming analytics (`ExcelAnalytics`), DDL script interpreter (`ModuleSQLExcel`), logging (`MsgLogger`) |
| **System API** | `WinRegAPI`, `WinLockAPI`, `WinKernelAPI` | Win32 API wrappers (`advapi32.dll`, `kernel32.dll`, `ntdll.dll`) |
| **Configuration (INI)** | `WinRegIni`, `WinLockIni` | Global constants, storage paths, and buffering thresholds |

### Relational Storage Structure (Excel Environment)

1. **`TS_RG_Pnts.xlsx` (`PNTS`)** — Registry snapshot control log (`IPNT`, start/end timestamps, user, OS version, statistics).
2. **`TS_RG_Keys.xlsx` (`KEYS`)** — Registry key hierarchy with coordinate path matrix (`LVL`, `N01..N15`, `K01..K15`).
3. **`TS_RG_Vals.xlsx` (`VALS`)** — Registry values linked to keys (`IKEY`, `IVAL`, `NM`, `TP`, `SVL`, `VL`).
4. **`TS_RG_KVals.xlsx` (`KVALS`)** — Denormalized analytical view combining full key paths and values.
5. **`TS_RG_CCKVals.xlsx` (`CCKVALS`)** — Final comparison matrix between two snapshots with pre-configured AutoFilter on `CCK`.

---

## Requirements & Excel Setup

1. **OS & Office:** Windows 10 / 11 and **64-bit Microsoft Excel** (2016 / 2019 / 2021 / Microsoft 365).
2. **VBA Project Object Model Access** (required once during automated build from source):
   * Open Excel: **File -> Options -> Trust Center -> Trust Center Settings -> Macro Settings**.
   * Check **Trust access to the VBA project object model**.
3. **VBE Debugger Setting**:
   * In the VBA Editor (`Alt + F11`): **Tools -> Options -> General -> Error Trapping** must be set to **`Break on Unhandled Errors`** (default).

---

## One-Click Installation & Build

The project is distributed as plain-text VBA source modules (`.bas`, `.cls`), avoiding binary macro trust issues and allowing deployment on any drive:

1. Copy the `WinReg` folder (containing `Src_VBA_GitHub`, `SQLExcel`, and `.vbs`/`.bat` scripts) to any drive (e.g., `D:\WinReg\` or a USB drive).
2. Close all open Microsoft Excel windows.
3. Double-click **`Install_WinReg.vbs`**.
   * The script automatically builds all 8 clean `.xlam` add-ins, wires up their internal `References`, links `ADODB`, and registers `WinRegJob.xlam` in Excel.

---

## Jobs & Pipeline Execution

### Interactive 3-Stage Batch Workflow (`J3101`–`J3103`)

For manual step-by-step auditing (for example, capturing a baseline, installing software or changing system settings, and then capturing the resulting state), run the three stage scripts in sequence:

* **`J3101.bat` (Baseline Capture — Point 1):** Initializes/recreates the 5 empty storage workbooks (`J3111ReCreate5Tables`), scans the Windows Registry into `IPNT = 1` (`J3121RegToKeysVals1`), and builds the `KVALS` analytical mart for point 1 (`J3131KeysValsToKVals1`).
* **`J3102.bat` (Target Capture — Point 2):** Captures the updated registry state into `IPNT = 2` (`J3122RegToKeysVals2`) and appends point 2 data to the `KVALS` mart (`J3132KeysValsToKVals2`).
* **`J3103.bat` (Differential Comparison):** Compares snapshots `1` and `2` (`J3141KValsToCCKVals`) and generates the final change report in **`TS_RG_CCKVals.xlsx`**.

### Atomic Excel Environment Jobs (`WinRegJob`)

* **`J3111ReCreate5Tables`** — Creates (or recreates) the 5 empty storage workbooks (`PNTS`, `KEYS`, `VALS`, `KVALS`, `CCKVALS`).
* **`J3112ReCreateKVals`** — Recreates only `TS_RG_KVals.xlsx` without clearing accumulated `KEYS` and `VALS` snapshots.
* **`J3121RegToKeysVals1`** — Captures baseline registry snapshot into `IPNT = 1`.
* **`J3122RegToKeysVals2`** — Captures target registry snapshot into `IPNT = 2`.
* **`J3131KeysValsToKVals1`** — Builds the `KVALS` analytical mart for snapshot `1`.
* **`J3132KeysValsToKVals2`** — Builds the `KVALS` analytical mart for snapshot `2`.
* **`J3141KValsToCCKVals`** — Performs 3D comparison between snapshots `1` and `2` into `TS_RG_CCKVals.xlsx`.

### Automated Single-Pass Execution & Customizing `branchList`

* **Full Pipeline Script:** Run **`Test_Full_Pipeline_Excel.bat`** to execute the entire 6-step pipeline automatically inside a single background Excel session. You can adjust the pause duration between snapshots via `PAUSE_SEC` at the top of the `.bat` file, or run individual step `.bat` scripts (`J3111_ReCreate5Tables.bat`, `J3121_RegToKeysVals1.bat`, etc.) independently.
* **Customizing Target Branches (`branchList`):** By default, `J3121RegToKeysVals1` and `J3122RegToKeysVals2` scan the configured registry branches. To target specific hives or subkeys (for example, auditing a specific vendor's installation path), edit the `branchList` array inside both `J3121RegToKeysVals1` and `J3122RegToKeysVals2` in `WinRegJob`:
  ```vba
  branchList = Array( _
      "HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\Run", _
      "HKCU\Software\MyVendorApp" _
  )
  ```

---

## Viewing Results

After `J3103.bat` (`J3141KValsToCCKVals`) completes, open **`TS_RG_CCKVals.xlsx`** (created in `DWH_Registry_Excel_CCKVals\` on the same drive):

1. Use the AutoFilter dropdown in column **`CCK`**:
   * Select **`1`** to view added and modified entries;
   * Select **`2`** to view deleted entries;
   * Select **`1` and `2`** to view all differences without unchanged rows (`CCK = 3`).
2. Empty hierarchy levels are automatically hidden for clean readability.
