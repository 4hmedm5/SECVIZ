[readme.md](https://github.com/user-attachments/files/36842238/readme.md)
# SECVIZ — Cable Tray Sections Visualizer

AutoCAD & Excel automation tool that generates 1:1 mm cable tray cross-sections paired with live-linked Excel `DataLink` tables, invisible `XDATA` in-place updates, and a one-click Autodesk `.bundle` installer for **AutoCAD 2024 and earlier** (`.NET 4.8`) and **AutoCAD 2025+** (`.NET 8`).

> **Status:** `v1.0.0-alpha` (Locked Checkpoint)

---

## Key Features

- **Live Excel `DataLink` Tables:** Embeds live-linked tables (`TargetTableWidth = 51.0`) with rows 1–3 preserved, rows 4+ collapsed, and automatic `INSUNITS` scaling (Inches / mm / cm / m).
- **Natural `Print_Area` Sorting:** Ignores physical sheet order and sorts naturally (`Print_Area1`, `Print_Area2`, … `Print_Area20`), so `Print_Area1` always lands at the top-left slot.
- **Cross-Column Alignment & Tallest-Row-Wins Spacing:** Aligns rows cleanly across columns (`row_ys` / `row_tbl_ys`) and shifts rows downward cleanly without overlaps.
- **`SAMPLE2` Curled-Flange Geometry:** Olive-yellow `RGB(127, 127, 0)` tray profile, embedded orange `HONEY` hatch, exact inside-corner height dimension (`75` / `100`), and dynamic tray height.
- **Cable & Annotation Rules:** `2R` / `3R` parallel power cables + paired `2C` / `3C` earth cables, `max(d, d)` intra-group spacing, green curly brace (`arrowwxx`), and single leader / `SR. NO.`.
- **In-Place `XDATA` Updates:** Invisible fingerprints let `VIZSINGLE`, `VIZBATCH`, and `VIZRANGE` replace existing sections accurately—even across split or dragged drawings—with `Auto-locate` and `Manual` fallbacks.
- **Safety:** Protects `OSMODE` and wraps each run in a single `Ctrl+Z` Undo Mark. Uses unique timestamped DXF filenames to avoid stale overwrites.

---

## Repository Files

| File | Purpose |
| --- | --- |
| `SECVIZ.lsp` | AutoCAD command interface, grid alignment, tallest-row-wins, `XDATA` fingerprints |
| `cable_tray_visualizer.py` | Excel `Print_Area` parser and 1:1 mm DXF cross-section generator |
| `SecVizTables.cs` | AutoCAD .NET plugin (`SECVIZ_TABLE_ONE`) for live Excel `DataLink` tables |
| `Install_SECVIZ.bat` | One-click Autodesk `.bundle` installer (2024-, 2025+, and dual-AutoCAD PCs) |
| `Uninstall_SECVIZ.bat` | Removes only the installed `.bundle` folder |
| `build-secviztables2024-dll.bat` | Standalone `.NET 4.8` DLL builder |
| `build-secviztables2025+-dll.bat` | Standalone `.NET 8` DLL builder |

> Do not commit compiled `SecVizTables.dll`, project `.xlsx`/`.dwg` files, or `__pycache__/` folders to the repository.

---

## Requirements

- **AutoCAD:** 2024 and earlier (`.NET 4.8`) and/or 2025+ (`.NET 8`)
- **Python 3** available in `PATH` (with required Excel/DXF dependencies)
- **Windows** (for the `.bat` installer and DLL builders)

---

## Installation (Recommended: One-Click `.bundle`)

1. Download or clone all source and script files into the same folder.
2. **Close AutoCAD.**
3. Double-click **`Install_SECVIZ.bat`**.
   - Installs cleanly into `%APPDATA%\Autodesk\ApplicationPlugins\SECVIZ.bundle\` (no admin rights or registry edits required).
   - **AutoCAD 2024 or earlier only:** builds `Contents\2024\SecVizTables.dll`.
   - **AutoCAD 2025+ only:** builds `Contents\2025\SecVizTables.dll`.
   - **Both installed:** builds **both** DLLs and writes `PackageContents.xml` (`SeriesMax="R24.3"` and `SeriesMin="R25.0"`) so AutoCAD loads the right one automatically.
   - Keeps your original separate source files untouched.
4. Open AutoCAD and type **`SECVIZ`**.

To uninstall, close AutoCAD and double-click **`Uninstall_SECVIZ.bat`**. It removes only the `.bundle` folder and leaves your source folder intact.

### Manual Standalone DLL Builders (Optional)

If you prefer compiling manually without the `.bundle` installer:
- **AutoCAD 2024 and earlier:** run **`build-secviztables2024-dll.bat`**
- **AutoCAD 2025+:** run **`build-secviztables2025+-dll.bat`**

---

## AutoCAD Commands

| Command | Description |
| --- | --- |
| `SECVIZ` | Main entry command to generate/update sections |
| `VIZALL` | Generates or updates all `Print_Area` sections |
| `VIZSINGLE` | Generates or updates a single section by number |
| `VIZBATCH` | Generates or updates a custom list of sections (with duplicate guard) |
| `VIZRANGE` | Generates or updates a numeric range (auto-swap + `All` / `Even` / `Odd`) |

Default grid prompt: `Sections per column <7>:` (supports split-sheet fallback via `First Print_Area number <1>:` with `INSUNITS`-scaled `5.5` gap).

---

## Known Notes & Tips

- **Previously loaded via Startup Suite?** Remove the old `SECVIZ.lsp` entry from AutoCAD's Startup Suite after switching to the `.bundle` installer so it doesn't double-load.
- **AutoCAD 2025+ (`.NET 8`):** The `.NET 8` build path (`build-secviztables2025+-dll.bat` and `Install_SECVIZ.bat`) is ready for a live field test on AutoCAD 2025+.
- **Minor cosmetic items left untouched in locked v1.0.0-alpha:**
  - `SECVIZ.lsp` line 801 alert text still references the old `Build_SECVIZ_DLL.bat` name (non-blocking).
  - Standalone `.bat` builders' `echo SUCCESS! Built:` drops `! Built:` under `EnableDelayedExpansion`.
  - On dual-AutoCAD PCs, the standalone builders pick the last alphabetical AutoCAD folder; use **`Install_SECVIZ.bat`** on dual-AutoCAD machines.
