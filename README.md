# WinReg DWH — Windows Registry Relational Snapshot & 3D Differential Analysis (VBA / Excel)

*[Читать на русском (README_RU.md)](README_RU.md)*

**WinReg DWH** is a standalone relational modeling, snapshot, and 3D differential analysis engine for the Windows Registry built on **Win32 Registry API** and **Microsoft Excel (VBA / ADODB)**.

The system transforms the hierarchical Windows Registry tree into a normalized relational storage model with a coordinate path vector (`LVL`, `N01..N15`, `K01..K15`), enabling you to capture point-in-time snapshots (`IPNT`) and detect any added, deleted, or modified registry keys and values between snapshots.

---

## Key Features

* **Direct Win32 Registry API Access:** Scans keys and values of all types (`REG_SZ`, `REG_EXPAND_SZ`, `REG_MULTI_SZ`, `REG_DWORD`, `REG_QWORD`, `REG_BINARY`, etc.) with safe handling of large binary objects (LOB) and protection against hangs on locked keys.
* **Targeted & Multi-Branch Scanning (`branchList`):** Supports dumping either the entire registry (`HKCR`, `HKCU`, `HKLM`, `HKU`, `HKCC`) or a custom list of target branches in a single pass into a unified `IPNT` snapshot.
* **Streaming Data Processing (`ADODB Merge Join`):** Joins the keys table (`KEYS`) and values table (`VALS`) into an analytical data mart (`KVALS`) via a server-side `ACE.OLEDB` cursor without exhausting RAM.
* **3D Differential Analysis (`CCKVALS`):** Automatically classifies changes between two snapshots (`IPNT1` and `IPNT2`) using status codes:
* **3D Differential Analysis (`CCKVALS`):** Classifies each key path and value name (`K01..K15` + `NM`) between snapshot A (`IPNT1`) and snapshot B (`IPNT2`) using comparison codes:
  * `CCK = 1` — records added in snapshot B (absent in snapshot A);
  * `CCK = 2` — records present in snapshot A and deleted in snapshot B;
  * `CCK = 3` — records with matching key path and value name across both snapshots. Only when `CCK = 3` are two additional indicators calculated (for `CCK = 1` and `CCK = 2` they remain empty):
    * `CCV = 0` — parameter values (`TP`, `SVL`, `VL`) in snapshots A and B are equal (`1` — values differ);
    * `CCN = 0` — numeric coordinate path classification codes (`N01..N15`, `IVAL`) in snapshots A and B are equal (`1` — codes differ).

* **Batch Pipeline Execution (JCL-inspired):** Executes a sequence of `JOB` steps inside a single background Excel session via `.bat` and `cscript`.

---

## Architecture

The project is organized into a multi-layer modular architecture (8 `.xlam` add-ins), isolating each layer's responsibilities:

| Layer | Add-ins | Responsibility |
| :--- | :--- | :--- |
| **Jobs (JOB)** | `WinRegJob` | Batch pipeline scenarios (`J3111`–`J3141`) |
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
   * Open Excel: **File → Options → Trust Center → Trust Center Settings → Macro Settings**.
   * Check **Trust access to the VBA project object model**.
3. **VBE Debugger Setting:**
   * In the VBA Editor (`Alt + F11`): **Tools → Options → General → Error Trapping** must be set to **`Break on Unhandled Errors`** (default).

---

## One-Click Installation & Build

The project is distributed as plain-text VBA source modules (`.bas`, `.cls`), avoiding binary macro trust issues and allowing deployment on any drive:

1. Copy the `WinReg` folder (containing `Src_VBA_GitHub`, `SQLExcel`, and `.vbs`/`.bat` scripts) to any drive (e.g., `D:\WinReg\` or a USB drive).
2. Close all open Microsoft Excel windows.
3. Double-click **`Install_WinReg.vbs`**.
   * The script automatically builds all 8 clean `.xlam` add-ins, wires up their internal `References`, links `ADODB`, and registers `WinRegJob.xlam` in Excel.

---

## Jobs & Pipeline Execution

### Excel Environment Jobs (`WinRegJob`)

* **`J3111ReCreate5Tables`** — Creates (or recreates) the 5 empty storage workbooks (`PNTS`, `KEYS`, `VALS`, `KVALS`, `CCKVALS`).
* **`J3112ReCreateKVals`** — Recreates only `TS_RG_KVals.xlsx` without clearing accumulated `KEYS` and `VALS` snapshots.
* **`J3121RegToKeysVals1`** — Captures baseline registry snapshot into `IPNT = 1`.
* **`J3122RegToKeysVals2`** — Captures target registry snapshot into `IPNT = 2`.
* **`J3131KeysValsToKVals1`** — Builds the `KVALS` analytical mart for snapshot `1`.
* **`J3132KeysValsToKVals2`** — Builds the `KVALS` analytical mart for snapshot `2`.
* **`J3141KValsToCCKVals`** — Performs 3D comparison between snapshots `1` and `2` into `TS_RG_CCKVals.xlsx`.

### Batch Execution

Run **`Test_Full_Pipeline_Excel.bat`** to execute the entire 6-step pipeline inside a single background Excel session. You can adjust the pause duration between snapshots via `PAUSE_SEC` at the top of the `.bat` file, or run individual step `.bat` scripts (`J3111_ReCreate5Tables.bat`, `J3121_RegToKeysVals1.bat`, etc.) independently.

---

## Viewing Results

After `J3141KValsToCCKVals` completes, open **`TS_RG_CCKVals.xlsx`** (created in `DWH_Registry_Excel_CCKVals\` on the same drive):

1. Use the AutoFilter dropdowns in the header row (`CCK`, `CCV`, `CCN`):
   * In column **`CCK`**, select **`1`** to view records added in snapshot B (`IPNT2`);
   * In column **`CCK`**, select **`2`** to view records deleted from snapshot A (`IPNT1`);
   * To view **modified values of existing parameters**, select **`CCK = 3`** and filter column **`CCV`** by **`1`**;
   * To inspect shifts in numeric path classification codes for matching key names, select **`CCK = 3`** and filter column **`CCN`** by **`1`**.
2. The full registry key path is represented via levels **`K01..K15`** (key names) and **`N01..N15`** (numeric classification codes), while value attributes are separated by snapshot side: **`IPNT1`**, **`SVL`**, **`IKEY`**, **`IVAL`**, **`VL`** (snapshot A) and **`IPNT2`**, **`SVL2`**, **`IKEY2`**, **`IVAL2`**, **`VL2`** (snapshot B). Empty hierarchy levels are automatically hidden for clean readability.

