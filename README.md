<p align="center">
  <img src="secviz-icon.png" width="210" alt="SECVIZ" />
</p>

<h1 align="center">SECVIZ</h1>

<p align="center">
  <strong>Cable Tray Sections Visualizer for AutoCAD &amp; Excel</strong><br/>
  Turns numbered Excel <code>Print_Area</code> ranges into 1:1 mm cable tray cross-sections paired with live-linked Excel tables.
</p>

<p align="center">
  <img src="https://img.shields.io/badge/AutoCAD-2024--%20%7C%202025%2B-1f6feb?style=flat-square" alt="AutoCAD" />
  <img src="https://img.shields.io/badge/Python-3.x-3776ab?style=flat-square" alt="Python 3" />
  <img src="https://img.shields.io/badge/License-MIT-2ea043?style=flat-square" alt="MIT License" />
</p>

---

## Install

Download and run **`SECVIZ_Setup.exe`** from this repository:

1. Close AutoCAD and double-click **`SECVIZ_Setup.exe`** *(no admin rights needed)*.
2. Tick your AutoCAD version (**2024 and Earlier** or **2025+**) and click **Install**.
3. Open AutoCAD and type **`SECVIZ`** *(no `APPLOAD` needed)*.

> **Requirements:** Windows · AutoCAD (2024- or 2025+) · Desktop Microsoft Excel · Python 3 *(Setup checks Python & `openpyxl` automatically; AutoCAD 2025+ requires `.NET 8 SDK`)*.

## Commands

| Command | Action |
| --- | --- |
| `SECVIZ` | Main entry — generate or update sections |
| `VIZALL` | Generate or update all detected `Print_Area` sections |
| `VIZSINGLE` | Generate or update one section by number |
| `VIZBATCH` | Generate or update a custom list of sections |
| `VIZRANGE` | Generate or update a numeric range (`All` / `Even` / `Odd`) |

Number your Excel print areas starting at **`Print_Area1`, `Print_Area2`, `Print_Area3`, ...** — SECVIZ reads only cells inside those boxes and sorts them naturally regardless of sheet order.

## Source Code (`src/`)

Open-source and modular—fork or adapt SECVIZ to your own Excel calculation sheet:

- **`src/SECVIZ.lsp`** — AutoCAD commands, grid layout, tallest-row-wins spacing, `XDATA` in-place updates.
- **`src/cable_tray_visualizer.py`** — Excel `Print_Area` parser & 1:1 mm DXF geometry generator *(edit this file to adapt SECVIZ to another table layout)*.
- **`src/SecVizTables.cs`** — AutoCAD .NET plugin (`SECVIZ_TABLE_ONE`) for live Excel `DataLink` tables.

---

<p align="center">
  Built by <strong>Ahmed Saleh &amp; Gemini</strong> · <a href="LICENSE">MIT License</a>
</p>
