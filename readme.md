# SECVIZ — Cable Tray Sections Visualizer

**SECVIZ** automates AutoCAD cable tray cross-section drawings directly from Excel (`.xlsx` / `.xlsm`) calculation sheets with named `Print_Area` ranges. It draws **1:1 mm** cable tray cross-sections paired with **live-linked Excel `DataLink` tables**, arranged in a clean, aligned, updatable grid.

---

## Key Features (v1.0.0-alpha)

- **1:1 mm Cable Tray Cross-Sections:** Curled-flange tray profile with True Color olive-yellow fill (`RGB 127,127,0`), embedded orange `HONEY` hatch (no external `.pat` file required), and dynamic tray height parsed directly from the Excel `C.T Size AT Model` row (defaults to `75 mm`).
- **Exact Dimensioning:** Vertical tray height dimension anchored at the inside bottom corner to the top crest (exact internal clearance, zero overhang).
- **Parallel Power & Paired Earth Cables:** Supports multi-run power cables (`2R`/`3R`) paired side-by-side with earth cables (`2C`/`3C`), exact `max(d, d)` intra-group spacing, inter-group spacing from Excel's `SPACE` row, and green curly grouping braces with single leaders and `SR. NO.` callouts.
- **Natural Sheet Sorting:** Sorts `Print_Area1`, `Print_Area2`, … naturally regardless of their physical order inside the Excel workbook.
- **Live Excel `DataLink` Tables with Unit Auto-Scaling:** Creates `AcExcel` `DataLink` `ACAD_TABLE`s centered below each section, compacts rows 4+ while keeping header rows 1–3 untouched, and automatically scales to the active drawing's `INSUNITS` (**Inches** and **Millimeters** field-verified; cm/m supported).
- **Flexible Grid & Tallest-Row-Wins Alignment:** User-configurable `Sections per column <7>:`, horizontal row alignment across all columns, and automatic downward shifting if a table in a later column is taller than earlier columns in the same row.
- **Invisible `XDATA` Fingerprints (In-Place Replacement):** Every tray section and table carries an invisible `SECVIZ` fingerprint. `Auto-locate` recognizes and replaces sections in place—even if dragged off-grid or split into a brand-new DWG—with zero manual deletion required.
- **Safe Editing & Guardrails:** Single `Ctrl+Z` Undo Mark per run, automatic `OSMODE` protection/restore, duplicate blocking in `VIZBATCH`, auto-swap on reversed `VIZRANGE` inputs, and unique timestamped DXF filenames to prevent AutoCAD block-cache collisions.

---

## Requirements

- **Windows** with **AutoCAD 2024 and earlier** (`.NET 4.8`) **or AutoCAD 2025 and later** (`.NET 8`)
- **Desktop Microsoft Excel** (required for AutoCAD `AcExcel` `DataLink` tables)
- **Python 3** in `PATH` (`openpyxl` is installed automatically on first run if missing)
- **.NET 8 SDK** *(AutoCAD 2025+ only)*:
  ```powershell
  winget install Microsoft.DotNet.SDK.8
  ```

---

## Quick Installation (Recommended — One-Click `.bundle`)

1. Download or unzip this repository into a simple English-only folder (e.g., `C:\SECVIZ`).
2. **Close AutoCAD** completely.
3. Double-click **`Install_SECVIZ.bat`**.
   - Automatically detects AutoCAD `<= 2024`, `2025+`, or **both** side by side.
   - Compiles the matching `SecVizTables.dll` and unblocks it.
   - Installs a clean Autodesk `.bundle` to `%APPDATA%\Autodesk\ApplicationPlugins\SECVIZ.bundle\` (no admin rights or registry edits required).
4. Open AutoCAD and type **`SECVIZ`**. No `APPLOAD`, Support File Search Path, or Startup Suite setup needed.

To uninstall later without touching your source files, close AutoCAD and double-click **`Uninstall_SECVIZ.bat`**.

### Manual Setup (Optional Fallback)
1. Close AutoCAD and run **`Build_SECVIZ_2024_and_Earlier.bat`** (for 2024 & earlier) or **`Build_SECVIZ_2025_and_Later.bat`** (for 2025+).
2. In AutoCAD, add the folder to `OPTIONS → Files → Support File Search Path`.
3. Add `SECVIZ.lsp` to `APPLOAD → Startup Suite → Contents...`.

---

## Commands

| Command | Description |
|---|---|
| `SECVIZ` | Main menu (`[All/Specify]`) |
| `VIZALL` | Exports all `Print_Area` sections into an aligned grid and saves `GRID_MAP` |
| `VIZSINGLE` | Updates a single section by number (`Print_Area number <1>:`) |
| `VIZBATCH` | Updates multiple selected numbers with built-in duplicate skipping |
| `VIZRANGE` | Updates a numeric range (`From`/`To`, auto-swaps if reversed) with `[All/Even/Odd]` filter |

---

## Repository Files

| File | Purpose |
|---|---|
| `SECVIZ.lsp` | AutoCAD command interface, grid alignment, tallest-row-wins, `XDATA` fingerprints |
| `cable_tray_visualizer.py` | Excel `Print_Area` parser and 1:1 mm DXF cross-section generator |
| `SecVizTables.cs` | AutoCAD .NET plugin (`SECVIZ_TABLE_ONE`) for live Excel `DataLink` tables |
| `Install_SECVIZ.bat` | One-click Autodesk `.bundle` installer (2024-, 2025+, and dual-AutoCAD PCs) |
| `Uninstall_SECVIZ.bat` | Removes only the installed `.bundle` folder |
| `Build_SECVIZ_2024_and_Earlier.bat` | Standalone `.NET 4.8` DLL builder |
| `Build_SECVIZ_2025_and_Later.bat` | Standalone `.NET 8` DLL builder |
| `README_EN.txt` / `README_AR.txt` | Compact bilingual plain-text setup guides |

---

## Known Notes & Tips

- **Excel file path:** Avoid mapped network drives (`Y:\`) with non-English or very long paths, as Windows converts them to 8.3 short names (`~`) that `openpyxl` may fail to open. Use a short English local path (e.g., `C:\SECVIZ_Work\sections.xlsx`).
- **Drawing units:** Set `INSUNITS` explicitly to **Inches (`1`)** or **Millimeters (`4`)**. Avoid `Unitless (`0`)`, which defaults to Inches table scaling.
- **Table height on colleagues' PCs:** If tables look stretched tall on another machine, verify the template's `TABLESTYLE` (use `acad.dwt` margins/text heights rather than `acadiso.dwt`), check `STYLE` `Standard` height is `0.0000`, and test Windows Display Scaling at `100%`.
- **Single Undo:** Every `SECVIZ` run is wrapped in one undo mark—a single `Ctrl+Z` reverts the entire insertion or in-place replacement.
