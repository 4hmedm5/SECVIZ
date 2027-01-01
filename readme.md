&lt;p align=&quot;center&quot;&gt;
  &lt;img src=&quot;secviz-icon.png&quot; width=&quot;110&quot; alt=&quot;SECVIZ Icon&quot; /&gt;
&lt;/p&gt;

&lt;h1 align=&quot;center&quot;&gt;SECVIZ — Cable Tray Sections Visualizer&lt;/h1&gt;

&lt;p align=&quot;center&quot;&gt;
  Open-source AutoCAD &amp;amp; Excel tool that turns numbered Excel &lt;code&gt;Print_Area&lt;/code&gt; ranges into 1:1 mm cable tray cross-sections paired with live-linked Excel &lt;code&gt;DataLink&lt;/code&gt; tables.&lt;br/&gt;
  &lt;strong&gt;Built by Ahmed Saleh &amp;amp; Gemini&lt;/strong&gt; · MIT License
&lt;/p&gt;

## Install

Download and run **`SECVIZ_Setup.exe`** from this repository:

1. Close AutoCAD and double-click **`SECVIZ_Setup.exe`** *(no admin rights needed)*.
2. Tick your AutoCAD version (**2024 and Earlier** or **2025+**) and click **Install**.
3. Open AutoCAD and type **`SECVIZ`** *(no `APPLOAD` needed)*.

**Requirements:** Windows, AutoCAD (2024- or 2025+), Desktop Microsoft Excel, and Python 3 *(Setup checks Python & `openpyxl` automatically; AutoCAD 2025+ requires `.NET 8 SDK`)*.

## AutoCAD Commands

| Command | Action |
| --- | --- |
| `SECVIZ` | Main command — generate or update cable tray sections |
| `VIZALL` | Generate or update all detected `Print_Area` sections |
| `VIZSINGLE` | Generate or update a single section by number |
| `VIZBATCH` | Generate or update a list of sections |
| `VIZRANGE` | Generate or update a numeric range (`All` / `Even` / `Odd`) |

Number your Excel print areas starting from **`Print_Area1`, `Print_Area2`, `Print_Area3`, ...** — SECVIZ reads only cells inside those boxes and sorts them naturally regardless of sheet order.

## Source Code (`src/`)

Anyone can inspect, fork, or adapt SECVIZ to their own Excel table format:

- **`src/SECVIZ.lsp`** — AutoCAD commands, grid alignment, tallest-row-wins spacing, `XDATA` in-place updates.
- **`src/cable_tray_visualizer.py`** — Excel `Print_Area` parser & 1:1 mm DXF geometry generator *(edit this file to adapt SECVIZ to a different Excel table layout)*.
- **`src/SecVizTables.cs`** — AutoCAD .NET plugin (`SECVIZ_TABLE_ONE`) for live Excel `DataLink` tables.