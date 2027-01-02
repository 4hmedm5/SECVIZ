#!/usr/bin/env python3
"""
Cable Tray Cross-Section DXF Visualizer & Linked Table Placement Helper
Reads named Print_Area ranges from an Excel (.xlsx) cable tray calculation sheet
and exports:
  1. A 1:1 mm AutoCAD-compatible DXF (R2000 / AC1015) with:
     - Reusable '4core' and '1core' blocks (bottom-center origin at 0,0)
     - Hatched U-channel tray with outward return flanges (matching SECTIONS.dxf)
     - Architectural-tick dimension chains & green leader callouts
  2. A companion '<output>_tables.lsp' file with exact (cx, ty, target_w) coordinates
     so TrayViz.lsp scales and aligns each XL2TABLES DataLink ACAD_TABLE directly
     beneath its matching visualization.
"""

import argparse
import math
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path
from typing import List, Optional, Tuple

import openpyxl
from openpyxl.utils import range_boundaries


@dataclass
class CableItem:
    sr_no: int
    ref: str
    overall_diam: float
    earth_diam: float
    n_power: int = 1
    n_earth: int = 1
    space_after: Optional[float] = None


def _parse_cable_counts(size_text: str) -> Tuple[int, int]:
    """Parse parallel power runs (e.g. '2Rx4CX150') and earth run count (e.g. '2Rx1Cx70', '2x1Cx70', or '2Cx95')."""
    if not size_text:
        return (1, 1)
    s = str(size_text).strip()

    # Match each '<runs>Rx<cores>Cx<size>', '<runs>x<cores>Cx<size>', or '<cores>Cx<size>' clause
    clauses = list(
        re.finditer(
            r"(?:(\d+)\s*[Rr](?:\s*[Xx]|\s+)|(\d+)\s*[Xx]\s*)?(\d+)\s*[Cc]\s*[Xx]\s*\d",
            s,
        )
    )
    if clauses:
        first = clauses[0]
        pwr_tok = first.group(1) or first.group(2)
        n_power = max(1, int(pwr_tok)) if pwr_tok else 1

        if len(clauses) >= 2:
            last = clauses[-1]
            ear_tok = last.group(1) or last.group(2) or last.group(3)
            n_earth = max(1, int(ear_tok)) if ear_tok else 1
        else:
            n_earth = 1
        return (n_power, n_earth)

    m_pwr = re.search(r"(\d+)\s*[Rr](?:\b|\s*[Xx])", s)
    n_power = max(1, int(m_pwr.group(1))) if m_pwr else 1
    return (n_power, 1)


@dataclass
class TraySection:
    name: str
    section_id: str
    tray_width: float
    tray_height: float = 75.0
    left_gap: float = 0.0
    num_table_rows: int = 10
    sheet_range: str = ""
    cables: List[CableItem] = field(default_factory=list)


def _natural_key(text: str):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", text)]


def _to_float(val) -> Optional[float]:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    m = re.search(r"[-+]?(?:\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:[.,]\d+)?|\.\d+)", s)
    if not m:
        return None
    tok = m.group(0)
    if re.fullmatch(r"[-+]?\d{1,3}(?:,\d{3})+(?:\.\d+)?", tok):
        tok = tok.replace(",", "")
    else:
        tok = tok.replace(",", ".")
    return float(tok)


def parse_excel_sections(xlsx_path: str) -> List[TraySection]:
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    targets: List[Tuple[str, str, int, int, int, int]] = []

    for name, defn in wb.defined_names.items():
        if name.lower().startswith("print_area"):
            for sheet_name, coord in defn.destinations:
                if sheet_name in wb.sheetnames:
                    min_c, min_r, max_c, max_r = range_boundaries(coord)
                    targets.append((name, sheet_name, min_c, min_r, max_c, max_r))

    targets.sort(key=lambda x: _natural_key(x[0]))

    if not targets:
        for sname in wb.sheetnames:
            ws = wb[sname]
            if ws.print_area:
                for coord in str(ws.print_area).split(","):
                    clean = coord.split("!")[-1]
                    min_c, min_r, max_c, max_r = range_boundaries(clean)
                    targets.append((sname, sname, min_c, min_r, max_c, max_r))

    sections: List[TraySection] = []
    for area_name, sheet_name, min_c, min_r, max_c, max_r in targets:
        ws = wb[sheet_name]
        section_id = area_name
        tray_width = None
        tray_height = None
        cables: List[CableItem] = []
        leading_space: Optional[float] = None

        for r in range(min_r, max_r + 1):
            raw_row = [ws.cell(r, c).value for c in range(min_c, max_c + 1)]
            for idx, val in enumerate(raw_row):
                if isinstance(val, str):
                    low = val.strip().lower()
                    if "section id" in low:
                        for nxt in raw_row[idx + 1 :]:
                            if nxt is not None and str(nxt).strip():
                                section_id = str(nxt).strip()
                                break
                    elif "c.t size" in low or "at model" in low:
                        tail = raw_row[idx + 1 :]
                        seen_x = False
                        for j, nxt in enumerate(tail):
                            if nxt is None:
                                continue
                            s_nxt = str(nxt).strip()
                            if not s_nxt:
                                continue
                            # Handle combined cell like "450 x 100" or "450×100 mm"
                            m_comb = re.search(r"(\d+(?:\.\d+)?)\s*[xX×]\s*(\d+(?:\.\d+)?)", s_nxt)
                            if m_comb:
                                tray_width = float(m_comb.group(1))
                                tray_height = float(m_comb.group(2))
                                break
                            if tray_width is None:
                                w = _to_float(nxt)
                                if w is not None:
                                    tray_width = w
                                    continue
                            elif not seen_x:
                                if s_nxt.lower() in ("x", "×"):
                                    seen_x = True
                                    continue
                            else:
                                h_val = _to_float(nxt)
                                if h_val is not None:
                                    tray_height = h_val
                                    break

            col_a = raw_row[0] if len(raw_row) > 0 else None
            col_b = str(raw_row[1]).strip() if len(raw_row) > 1 and raw_row[1] is not None else ""
            col_e = _to_float(raw_row[4]) if len(raw_row) > 4 else None
            col_f = _to_float(raw_row[5]) if len(raw_row) > 5 else None
            col_l = _to_float(raw_row[11]) if len(raw_row) > 11 else None

            if tray_width is None and col_l is not None and col_l >= 50:
                tray_width = col_l

            if col_b.upper() == "SPACE" and col_e is not None:
                if not cables:
                    leading_space = col_e
                else:
                    cables[-1].space_after = col_e
            elif isinstance(col_a, (int, float)) and int(col_a) == col_a and col_e is not None:
                col_c = str(raw_row[2]).strip() if len(raw_row) > 2 and raw_row[2] is not None else ""
                n_pwr, n_ear = _parse_cable_counts(col_c)
                cables.append(
                    CableItem(
                        sr_no=int(col_a),
                        ref=col_b,
                        overall_diam=col_e,
                        earth_diam=col_f if col_f is not None else 0.0,
                        n_power=n_pwr,
                        n_earth=n_ear if (col_f is not None and col_f > 0) else 0,
                    )
                )

        if not cables:
            continue
        if tray_width is None:
            tray_width = 600.0
        if tray_height is None or tray_height <= 0:
            tray_height = 75.0
        left_gap = leading_space if leading_space is not None else round(0.5 * cables[0].overall_diam, 2)

        sections.append(
            TraySection(
                name=area_name,
                section_id=section_id,
                tray_width=tray_width,
                tray_height=tray_height,
                left_gap=left_gap,
                num_table_rows=max_r - min_r + 1,
                sheet_range=f"{sheet_name}!{openpyxl.utils.get_column_letter(min_c)}{min_r}:{openpyxl.utils.get_column_letter(max_c)}{max_r}",
                cables=cables,
            )
        )
    return sections


class DxfWriter:
    """Spec-compliant AutoCAD R2000 (AC1015) ASCII DXF writer with BLOCKS & INSERT support."""

    MODEL_SPACE_OWNER = "1F"
    BLOCK_4CORE_OWNER = "1E0"
    BLOCK_1CORE_OWNER = "1E1"

    def __init__(self):
        self.handle_counter = 0x300
        self.entities: List[str] = []

    def _next_handle(self) -> str:
        self.handle_counter += 1
        return f"{self.handle_counter:X}"

    def _ent_line(self, owner: str, x1: float, y1: float, x2: float, y2: float, layer: str, color: int) -> str:
        h = self._next_handle()
        return (
            f"0\nLINE\n5\n{h}\n330\n{owner}\n100\nAcDbEntity\n"
            f"8\n{layer}\n62\n{color}\n100\nAcDbLine\n"
            f"10\n{x1:.4f}\n20\n{y1:.4f}\n30\n0.0\n"
            f"11\n{x2:.4f}\n21\n{y2:.4f}\n31\n0.0"
        )

    @staticmethod
    def _rgb_tag(rgb: Optional[Tuple[int, int, int]]) -> str:
        if rgb is None:
            return ""
        r, g, b = rgb
        return f"420\n{(r << 16) | (g << 8) | b}\n"

    def _ent_lwpolyline(
        self,
        owner: str,
        points: List[Tuple[float, float]],
        layer: str,
        color: int,
        closed: bool = False,
        rgb: Optional[Tuple[int, int, int]] = None,
        const_width: float = 0.0,
    ) -> str:
        h = self._next_handle()
        flag = 1 if closed else 0
        pts = "\n".join(f"10\n{x:.4f}\n20\n{y:.4f}" for x, y in points)
        return (
            f"0\nLWPOLYLINE\n5\n{h}\n330\n{owner}\n100\nAcDbEntity\n"
            f"8\n{layer}\n62\n{color}\n{self._rgb_tag(rgb)}100\nAcDbPolyline\n90\n{len(points)}\n70\n{flag}\n43\n{const_width:.4f}\n{pts}"
        )

    def _ent_circle(self, owner: str, cx: float, cy: float, r: float, layer: str, color: int) -> str:
        h = self._next_handle()
        return (
            f"0\nCIRCLE\n5\n{h}\n330\n{owner}\n100\nAcDbEntity\n"
            f"8\n{layer}\n62\n{color}\n100\nAcDbCircle\n"
            f"10\n{cx:.4f}\n20\n{cy:.4f}\n30\n0.0\n40\n{r:.4f}"
        )

    def _ent_hatch_polygon(
        self,
        owner: str,
        points: List[Tuple[float, float]],
        layer: str,
        color: int,
        rgb: Optional[Tuple[int, int, int]] = None,
    ) -> str:
        h = self._next_handle()
        n = len(points)
        edges = []
        for i in range(n):
            x1, y1 = points[i]
            x2, y2 = points[(i + 1) % n]
            edges.append(f"72\n1\n10\n{x1:.4f}\n20\n{y1:.4f}\n11\n{x2:.4f}\n21\n{y2:.4f}")
        edge_str = "\n".join(edges)
        return (
            f"0\nHATCH\n5\n{h}\n330\n{owner}\n100\nAcDbEntity\n"
            f"8\n{layer}\n62\n{color}\n{self._rgb_tag(rgb)}100\nAcDbHatch\n"
            f"10\n0.0\n20\n0.0\n30\n0.0\n210\n0.0\n220\n0.0\n230\n1.0\n"
            f"2\nSOLID\n70\n1\n71\n0\n91\n1\n92\n1\n93\n{n}\n{edge_str}\n"
            f"97\n0\n75\n0\n76\n1\n98\n1\n10\n0.0\n20\n0.0"
        )

    def _ent_hatch_honey_polygon(
        self,
        owner: str,
        points: List[Tuple[float, float]],
        layer: str,
        color: int,
        scale: float = 20.0,
    ) -> str:
        h = self._next_handle()
        n = len(points)
        edges = []
        for i in range(n):
            x1, y1 = points[i]
            x2, y2 = points[(i + 1) % n]
            edges.append(f"72\n1\n10\n{x1:.4f}\n20\n{y1:.4f}\n11\n{x2:.4f}\n21\n{y2:.4f}")
        edge_str = "\n".join(edges)
        # Standard AutoCAD HONEY pattern lines scaled by `scale` (base unit 0.125)
        s = scale * 0.125
        dy = s * 1.5
        dx = s * math.sqrt(3.0) * 0.5
        dash = s
        gap = s * 2.0
        # 3 families: 0 deg, 120 deg, 60 deg
        def _pat_line(ang, ox, oy, ox_off, oy_off):
            return (
                f"53\n{ang:.1f}\n43\n{ox:.5f}\n44\n{oy:.5f}\n"
                f"45\n{ox_off:.5f}\n46\n{oy_off:.5f}\n"
                f"79\n2\n49\n{dash:.5f}\n49\n{-gap:.5f}"
            )
        # Shift perpendicular by sqrt(3)/2 * s, step along line by 1.5 * s
        pat_lines = "\n".join([
            _pat_line(0.0,   0.0, 0.0,  1.5 * s,  dx),
            _pat_line(120.0, 0.0, 0.0, -1.5 * s,  dx),
            _pat_line(60.0,  0.0, 0.0,  1.5 * s,  dx),
        ])
        return (
            f"0\nHATCH\n5\n{h}\n330\n{owner}\n100\nAcDbEntity\n"
            f"8\n{layer}\n62\n{color}\n100\nAcDbHatch\n"
            f"10\n0.0\n20\n0.0\n30\n0.0\n210\n0.0\n220\n0.0\n230\n1.0\n"
            f"2\nHONEY\n70\n0\n71\n0\n91\n1\n92\n1\n93\n{n}\n{edge_str}\n"
            f"97\n0\n75\n0\n76\n1\n52\n0.0\n41\n{scale:.4f}\n77\n0\n"
            f"78\n3\n{pat_lines}\n98\n1\n10\n0.0\n20\n0.0"
        )

    def _ent_hatch_circle(self, owner: str, cx: float, cy: float, r: float, layer: str, color: int) -> str:
        pts = [
            (cx + r * math.cos(2 * math.pi * k / 32), cy + r * math.sin(2 * math.pi * k / 32))
            for k in range(32)
        ]
        return self._ent_hatch_polygon(owner, pts, layer, color)

    def _ent_hatch_honey_circle(
        self, owner: str, cx: float, cy: float, r: float, layer: str, color: int, scale: float = 20.0
    ) -> str:
        pts = [
            (cx + r * math.cos(2 * math.pi * k / 32), cy + r * math.sin(2 * math.pi * k / 32))
            for k in range(32)
        ]
        return self._ent_hatch_honey_polygon(owner, pts, layer, color, scale=scale)

    def add_line(self, x1: float, y1: float, x2: float, y2: float, layer: str = "0", color: int = 256):
        self.entities.append(self._ent_line(self.MODEL_SPACE_OWNER, x1, y1, x2, y2, layer, color))

    def add_lwpolyline(
        self,
        points: List[Tuple[float, float]],
        layer: str = "0",
        color: int = 256,
        closed: bool = False,
        rgb: Optional[Tuple[int, int, int]] = None,
    ):
        self.entities.append(self._ent_lwpolyline(self.MODEL_SPACE_OWNER, points, layer, color, closed, rgb=rgb))

    def add_hatch_polygon(
        self,
        points: List[Tuple[float, float]],
        layer: str = "0",
        color: int = 4,
        rgb: Optional[Tuple[int, int, int]] = None,
    ):
        self.entities.append(self._ent_hatch_polygon(self.MODEL_SPACE_OWNER, points, layer, color, rgb=rgb))

    def add_insert(self, block_name: str, x: float, y: float, scale: float, layer: str = "0", color: int = 256):
        h = self._next_handle()
        self.entities.append(
            f"0\nINSERT\n5\n{h}\n330\n{self.MODEL_SPACE_OWNER}\n100\nAcDbEntity\n"
            f"8\n{layer}\n62\n{color}\n100\nAcDbBlockReference\n"
            f"2\n{block_name}\n10\n{x:.4f}\n20\n{y:.4f}\n30\n0.0\n"
            f"41\n{scale:.6f}\n42\n{scale:.6f}\n43\n{scale:.6f}\n50\n0.0"
        )

    def add_text(
        self,
        x: float,
        y: float,
        text: str,
        height: float,
        layer: str = "0",
        color: int = 3,
        halign: int = 1,
        valign: int = 2,
        rotation_deg: float = 0.0,
    ):
        h = self._next_handle()
        self.entities.append(
            f"0\nTEXT\n5\n{h}\n330\n{self.MODEL_SPACE_OWNER}\n100\nAcDbEntity\n"
            f"8\n{layer}\n62\n{color}\n100\nAcDbText\n"
            f"10\n{x:.4f}\n20\n{y:.4f}\n30\n0.0\n40\n{height:.4f}\n"
            f"1\n{text}\n50\n{rotation_deg:.4f}\n7\nSTANDARD\n"
            f"72\n{halign}\n11\n{x:.4f}\n21\n{y:.4f}\n31\n0.0\n"
            f"100\nAcDbText\n73\n{valign}"
        )

    def add_dim_horizontal(
        self,
        x1: float,
        x2: float,
        y_base: float,
        y_dim: float,
        label: str,
        color: int = 140,
        text_h: float = 5.5,
        tick_sz: float = 2.5,
    ):
        ext_dir = 1.0 if y_dim >= y_base else -1.0
        self.add_line(x1, y_base, x1, y_dim + ext_dir * tick_sz, "0", color)
        self.add_line(x2, y_base, x2, y_dim + ext_dir * tick_sz, "0", color)
        self.add_line(x1 - tick_sz, y_dim, x2 + tick_sz, y_dim, "0", color)
        for x in (x1, x2):
            self.add_line(x - tick_sz, y_dim - tick_sz, x + tick_sz, y_dim + tick_sz, "0", color)
        xm = 0.5 * (x1 + x2)
        self.add_text(xm, y_dim + text_h * 0.75, label, text_h, "0", color=color, halign=1, valign=1)

    def add_group_brace(
        self, x_left: float, x_right: float, y_base: float, height: float, layer: str = "0", color: int = 3
    ):
        """Draw a smooth green horizontal curly brace matching SECTIONS4.dxf 'arrowwxx'."""
        xm = 0.5 * (x_left + x_right)
        half_w = 0.5 * (x_right - x_left)
        if half_w <= 0.1:
            return
        y_mid = y_base + height * 0.50
        y_peak = y_base + height
        r_end = min(height * 0.30, half_w * 0.25)
        r_mid = min(height * 0.30, half_w * 0.25)
        pts: List[Tuple[float, float]] = []
        # Left vertical tick rising up into left outer curve
        pts.append((x_left, y_base))
        steps = 6
        # Left corner arc (180 -> 90 deg)
        for i in range(steps + 1):
            a = math.pi - (math.pi * 0.5) * i / steps
            pts.append((x_left + r_end + r_end * math.cos(a), (y_mid - r_end) + r_end * math.sin(a)))
        # Horizontal arm to center-left curve
        pts.append((xm - r_mid, y_mid))
        # Center-left upward cusp arc (270 -> 360 deg)
        for i in range(steps + 1):
            a = 1.5 * math.pi + (math.pi * 0.5) * i / steps
            pts.append((xm - r_mid + r_mid * math.cos(a), (y_mid + r_mid) + r_mid * math.sin(a)))
        pts.append((xm, y_peak))
        # Center-right downward cusp arc (180 -> 270 deg)
        for i in range(steps + 1):
            a = math.pi + (math.pi * 0.5) * i / steps
            pts.append((xm + r_mid + r_mid * math.cos(a), (y_mid + r_mid) + r_mid * math.sin(a)))
        # Horizontal arm to right corner curve
        pts.append((x_right - r_end, y_mid))
        # Right corner arc (90 -> 0 deg)
        for i in range(steps + 1):
            a = (math.pi * 0.5) * (1.0 - i / steps)
            pts.append((x_right - r_end + r_end * math.cos(a), (y_mid - r_end) + r_end * math.sin(a)))
        pts.append((x_right, y_base))
        self.add_lwpolyline(pts, layer=layer, color=color, closed=False)

    def add_dim_vertical(
        self,
        x_base: float,
        x_dim: float,
        y1: float,
        y2: float,
        label: str,
        color: int = 140,
        text_h: float = 5.5,
        tick_sz: float = 2.5,
    ):
        ext_dir = 1.0 if x_dim >= x_base else -1.0
        self.add_line(x_base, y1, x_dim + ext_dir * tick_sz, y1, "0", color)
        self.add_line(x_base, y2, x_dim + ext_dir * tick_sz, y2, "0", color)
        self.add_line(x_dim, y1 - tick_sz, x_dim, y2 + tick_sz, "0", color)
        for y in (y1, y2):
            self.add_line(x_dim - tick_sz, y - tick_sz, x_dim + tick_sz, y + tick_sz, "0", color)
        ym = 0.5 * (y1 + y2)
        self.add_text(x_dim - text_h * 0.75, ym, label, text_h, "0", color=color, halign=1, valign=1, rotation_deg=90.0)

    @staticmethod
    def _rounded_sector_pts(
        cx: float,
        cy: float,
        r_outer: float,
        gap_axis: float,
        fillet: float,
        quadrant: int,
        arc_steps: int = 12,
        corner_steps: int = 5,
    ) -> List[Tuple[float, float]]:
        """Build a closed rounded-corner sector polygon in quadrant 0..3 matching SAMPLE2."""
        # Start with first-quadrant (+x, +y) geometry, then mirror for quadrants 1, 2, 3
        sx = 1.0 if quadrant in (0, 3) else -1.0
        sy = 1.0 if quadrant in (0, 1) else -1.0

        def _tx(x: float, y: float) -> Tuple[float, float]:
            return (cx + sx * x, cy + sy * y)

        g = gap_axis
        f = fillet
        # Inner corner center (bottom-left of Q0 rounded triangle)
        c_in = (g + f, g + f)
        # Outer arc tangent centers along vertical edge x=g and horizontal edge y=g
        rc = max(r_outer - f, g + f + 0.1)
        y_top_center = math.sqrt(max(rc * rc - (g + f) * (g + f), 0.01))
        x_right_center = y_top_center
        ang_top = math.atan2(y_top_center, g + f)
        ang_right = math.atan2(g + f, x_right_center)

        pts: List[Tuple[float, float]] = []
        # 1. Inner bottom-left fillet (180 -> 270 deg)
        for i in range(corner_steps + 1):
            a = math.pi + (math.pi * 0.5) * i / corner_steps
            pts.append(_tx(c_in[0] + f * math.cos(a), c_in[1] + f * math.sin(a)))
        # 2. Outer bottom-right fillet (270 -> ang_right)
        c_br = (x_right_center, g + f)
        a_end_br = ang_right + 2.0 * math.pi
        for i in range(corner_steps + 1):
            a = 1.5 * math.pi + (a_end_br - 1.5 * math.pi) * i / corner_steps
            pts.append(_tx(c_br[0] + f * math.cos(a), c_br[1] + f * math.sin(a)))
        # 3. Outer curved arc (ang_right -> ang_top)
        for i in range(arc_steps + 1):
            a = ang_right + (ang_top - ang_right) * i / arc_steps
            pts.append(_tx(r_outer * math.cos(a), r_outer * math.sin(a)))
        # 4. Outer top-left fillet (ang_top -> 180 deg)
        c_tl = (g + f, y_top_center)
        for i in range(corner_steps + 1):
            a = ang_top + (math.pi - ang_top) * i / corner_steps
            pts.append(_tx(c_tl[0] + f * math.cos(a), c_tl[1] + f * math.sin(a)))
        return pts

    def _build_4core_block_entities(self) -> str:
        owner = self.BLOCK_4CORE_OWNER
        cx, cy, r_out = 0.0, 50.0, 50.0
        r_sheath = r_out * 0.87
        ents = [
            self._ent_circle(owner, cx, cy, r_out, "0", 7),
            self._ent_circle(owner, cx, cy, r_sheath, "0", 7),
        ]
        # Phase outline colors matching SAMPLE2:
        # Q0 (Top-Right): Yellow (ACI 2), Q1 (Top-Left): Red (ACI 1),
        # Q2 (Bottom-Left): Neutral Grey (ACI 253 / RGB 173,174,174), Q3 (Bottom-Right): Cyan (ACI 4)
        phase_colors = [
            (2, None),
            (1, None),
            (253, (173, 174, 174)),
            (4, None),
        ]
        for q in range(4):
            p_aci, p_rgb = phase_colors[q]
            # Outer insulation jacket contour (thick & crisp in phase color)
            jacket_pts = self._rounded_sector_pts(cx, cy, r_outer=r_out * 0.77, gap_axis=r_out * 0.055, fillet=r_out * 0.11, quadrant=q)
            # Inner copper conductor contour (inset inside insulation wall, also in phase color)
            copper_pts = self._rounded_sector_pts(cx, cy, r_outer=r_out * 0.67, gap_axis=r_out * 0.145, fillet=r_out * 0.10, quadrant=q)
            ents.append(self._ent_hatch_honey_polygon(owner, copper_pts, "0", 30, scale=28.0))
            ents.append(self._ent_lwpolyline(owner, copper_pts, "0", p_aci, closed=True, rgb=p_rgb, const_width=0.9))
            ents.append(self._ent_lwpolyline(owner, jacket_pts, "0", p_aci, closed=True, rgb=p_rgb, const_width=1.6))
        return "\n".join(ents)

    def _build_1core_block_entities(self) -> str:
        owner = self.BLOCK_1CORE_OWNER
        cx, cy, r_out = 0.0, 50.0, 50.0
        r_core = r_out * 0.50
        return "\n".join([
            self._ent_circle(owner, cx, cy, r_out, "0", 7),
            self._ent_hatch_honey_circle(owner, cx, cy, r_core, "0", 30, scale=28.0),
            self._ent_circle(owner, cx, cy, r_core, "0", 7),
        ])

    def save(self, out_path: str):
        block_4core_ents = self._build_4core_block_entities()
        block_1core_ents = self._build_1core_block_entities()
        entities_str = "\n".join(self.entities)
        handseed = f"{self.handle_counter + 16:X}"

        dxf = (
            "0\nSECTION\n2\nHEADER\n"
            "9\n$ACADVER\n1\nAC1015\n"
            "9\n$DWGCODEPAGE\n3\nANSI_1252\n"
            "9\n$INSUNITS\n70\n4\n"
            f"9\n$HANDSEED\n5\n{handseed}\n"
            "0\nENDSEC\n"
            "0\nSECTION\n2\nCLASSES\n0\nENDSEC\n"
            "0\nSECTION\n2\nTABLES\n"
            "0\nTABLE\n2\nVPORT\n5\n8\n330\n0\n100\nAcDbSymbolTable\n70\n1\n"
            "0\nVPORT\n5\n20\n330\n8\n100\nAcDbSymbolTableRecord\n100\nAcDbViewportTableRecord\n"
            "2\n*Active\n70\n0\n10\n0.0\n20\n0.0\n11\n1.0\n21\n1.0\n"
            "12\n750.0\n22\n-100.0\n13\n0.0\n23\n0.0\n14\n10.0\n24\n10.0\n"
            "15\n10.0\n25\n10.0\n16\n0.0\n26\n0.0\n36\n1.0\n"
            "17\n0.0\n27\n0.0\n37\n0.0\n40\n900.0\n41\n1.8\n42\n50.0\n43\n0.0\n44\n0.0\n"
            "50\n0.0\n51\n0.0\n71\n0\n72\n100\n73\n1\n74\n3\n75\n0\n76\n0\n77\n0\n78\n0\n"
            "0\nENDTAB\n"
            "0\nTABLE\n2\nLTYPE\n5\n5\n330\n0\n100\nAcDbSymbolTable\n70\n3\n"
            "0\nLTYPE\n5\n14\n330\n5\n100\nAcDbSymbolTableRecord\n100\nAcDbLinetypeTableRecord\n"
            "2\nByBlock\n70\n0\n3\n\n72\n65\n73\n0\n40\n0.0\n"
            "0\nLTYPE\n5\n15\n330\n5\n100\nAcDbSymbolTableRecord\n100\nAcDbLinetypeTableRecord\n"
            "2\nByLayer\n70\n0\n3\n\n72\n65\n73\n0\n40\n0.0\n"
            "0\nLTYPE\n5\n16\n330\n5\n100\nAcDbSymbolTableRecord\n100\nAcDbLinetypeTableRecord\n"
            "2\nCONTINUOUS\n70\n0\n3\nSolid line\n72\n65\n73\n0\n40\n0.0\n"
            "0\nENDTAB\n"
            "0\nTABLE\n2\nLAYER\n5\n2\n330\n0\n100\nAcDbSymbolTable\n70\n1\n"
            "0\nLAYER\n5\n10\n330\n2\n100\nAcDbSymbolTableRecord\n100\nAcDbLayerTableRecord\n"
            "2\n0\n70\n0\n62\n7\n6\nCONTINUOUS\n290\n1\n390\nF\n"
            "0\nENDTAB\n"
            "0\nTABLE\n2\nSTYLE\n5\n3\n330\n0\n100\nAcDbSymbolTable\n70\n1\n"
            "0\nSTYLE\n5\n11\n330\n3\n100\nAcDbSymbolTableRecord\n100\nAcDbTextStyleTableRecord\n"
            "2\nSTANDARD\n70\n0\n40\n0.0\n41\n1.0\n50\n0.0\n71\n0\n42\n2.5\n3\ntxt\n4\n\n"
            "0\nENDTAB\n"
            "0\nTABLE\n2\nVIEW\n5\n6\n330\n0\n100\nAcDbSymbolTable\n70\n0\n0\nENDTAB\n"
            "0\nTABLE\n2\nUCS\n5\n7\n330\n0\n100\nAcDbSymbolTable\n70\n0\n0\nENDTAB\n"
            "0\nTABLE\n2\nAPPID\n5\n9\n330\n0\n100\nAcDbSymbolTable\n70\n1\n"
            "0\nAPPID\n5\n12\n330\n9\n100\nAcDbSymbolTableRecord\n100\nAcDbRegAppTableRecord\n"
            "2\nACAD\n70\n0\n"
            "0\nENDTAB\n"
            "0\nTABLE\n2\nDIMSTYLE\n5\nA\n330\n0\n100\nAcDbSymbolTable\n70\n1\n100\nAcDbDimStyleTable\n71\n1\n"
            "0\nDIMSTYLE\n105\n27\n330\nA\n100\nAcDbSymbolTableRecord\n100\nAcDbDimStyleTableRecord\n"
            "2\nSTANDARD\n70\n0\n"
            "0\nENDTAB\n"
            "0\nTABLE\n2\nBLOCK_RECORD\n5\n1\n330\n0\n100\nAcDbSymbolTable\n70\n4\n"
            "0\nBLOCK_RECORD\n5\n1F\n330\n1\n100\nAcDbSymbolTableRecord\n100\nAcDbBlockTableRecord\n2\n*Model_Space\n"
            "0\nBLOCK_RECORD\n5\n1B\n330\n1\n100\nAcDbSymbolTableRecord\n100\nAcDbBlockTableRecord\n2\n*Paper_Space\n"
            f"0\nBLOCK_RECORD\n5\n{self.BLOCK_4CORE_OWNER}\n330\n1\n100\nAcDbSymbolTableRecord\n100\nAcDbBlockTableRecord\n2\n4core\n"
            f"0\nBLOCK_RECORD\n5\n{self.BLOCK_1CORE_OWNER}\n330\n1\n100\nAcDbSymbolTableRecord\n100\nAcDbBlockTableRecord\n2\n1core\n"
            "0\nENDTAB\n"
            "0\nENDSEC\n"
            "0\nSECTION\n2\nBLOCKS\n"
            "0\nBLOCK\n5\n21\n330\n1F\n100\nAcDbEntity\n8\n0\n100\nAcDbBlockBegin\n"
            "2\n*Model_Space\n70\n0\n10\n0.0\n20\n0.0\n30\n0.0\n3\n*Model_Space\n1\n\n"
            "0\nENDBLK\n5\n22\n330\n1F\n100\nAcDbEntity\n8\n0\n100\nAcDbBlockEnd\n"
            "0\nBLOCK\n5\n1C\n330\n1B\n100\nAcDbEntity\n8\n0\n100\nAcDbBlockBegin\n"
            "2\n*Paper_Space\n70\n0\n10\n0.0\n20\n0.0\n30\n0.0\n3\n*Paper_Space\n1\n\n"
            "0\nENDBLK\n5\n1D\n330\n1B\n100\nAcDbEntity\n8\n0\n100\nAcDbBlockEnd\n"
            f"0\nBLOCK\n5\n1E2\n330\n{self.BLOCK_4CORE_OWNER}\n100\nAcDbEntity\n8\n0\n100\nAcDbBlockBegin\n"
            "2\n4core\n70\n0\n10\n0.0\n20\n0.0\n30\n0.0\n3\n4core\n1\n\n"
            f"{block_4core_ents}\n"
            f"0\nENDBLK\n5\n1E3\n330\n{self.BLOCK_4CORE_OWNER}\n100\nAcDbEntity\n8\n0\n100\nAcDbBlockEnd\n"
            f"0\nBLOCK\n5\n1E4\n330\n{self.BLOCK_1CORE_OWNER}\n100\nAcDbEntity\n8\n0\n100\nAcDbBlockBegin\n"
            "2\n1core\n70\n0\n10\n0.0\n20\n0.0\n30\n0.0\n3\n1core\n1\n\n"
            f"{block_1core_ents}\n"
            f"0\nENDBLK\n5\n1E5\n330\n{self.BLOCK_1CORE_OWNER}\n100\nAcDbEntity\n8\n0\n100\nAcDbBlockEnd\n"
            "0\nENDSEC\n"
            "0\nSECTION\n2\nENTITIES\n"
            f"{entities_str}\n"
            "0\nENDSEC\n"
            "0\nSECTION\n2\nOBJECTS\n"
            "0\nDICTIONARY\n5\nC\n330\n0\n100\nAcDbDictionary\n281\n1\n"
            "3\nACAD_GROUP\n350\nD\n"
            "0\nDICTIONARY\n5\nD\n330\nC\n100\nAcDbDictionary\n281\n1\n"
            "0\nENDSEC\n"
            "0\nEOF\n"
        )
        Path(out_path).write_text(dxf, encoding="utf-8")


def _fmt_num(val: float) -> str:
    if abs(val - round(val)) < 1e-6:
        return str(int(round(val)))
    return f"{val:.2f}".rstrip("0").rstrip(".")


def draw_tray_section(dxf: DxfWriter, sec: TraySection, ox: float, oy: float, sc: float = 1.0):
    w = sec.tray_width * sc
    h = sec.tray_height * sc
    t = 2.7778 * sc
    flange = 11.1111 * sc
    lip = 4.8113 * sc
    r_curl_out = flange * 0.5
    r_curl_in = r_curl_out - t
    y_spring = oy + h - r_curl_out  # Top crest of both curled flanges sits at exact y = oy + h
    arc_n = 16

    tray_pts = [
        (ox, oy),
        (ox + w, oy),
    ]
    # Right outer curl (180 deg clockwise: pi -> 0)
    cx_r = ox + w + r_curl_out
    for i in range(arc_n + 1):
        a = math.pi - math.pi * i / arc_n
        tray_pts.append((cx_r + r_curl_out * math.cos(a), y_spring + r_curl_out * math.sin(a)))
    # Right downward return lip
    tray_pts.append((ox + w + flange, y_spring - lip))
    tray_pts.append((ox + w + flange - t, y_spring - lip))
    # Right inner curl (180 deg counter-clockwise: 0 -> pi)
    for i in range(arc_n + 1):
        a = math.pi * i / arc_n
        tray_pts.append((cx_r + r_curl_in * math.cos(a), y_spring + r_curl_in * math.sin(a)))
    # Outer right wall, outer floor, outer left wall
    tray_pts.extend([
        (ox + w + t, oy - t),
        (ox - t, oy - t),
    ])
    # Left inner curl (180 deg clockwise: 0 -> pi)
    cx_l = ox - r_curl_out
    for i in range(arc_n + 1):
        a = math.pi * i / arc_n
        tray_pts.append((cx_l + r_curl_in * math.cos(a), y_spring + r_curl_in * math.sin(a)))
    # Left downward return lip
    tray_pts.append((ox - flange + t, y_spring - lip))
    tray_pts.append((ox - flange, y_spring - lip))
    # Left outer curl (180 deg clockwise: pi -> 0)
    for i in range(arc_n + 1):
        a = math.pi - math.pi * i / arc_n
        tray_pts.append((cx_l + r_curl_out * math.cos(a), y_spring + r_curl_out * math.sin(a)))
    tray_rgb = (127, 127, 0)  # Olive yellow (#7F7F00) matching SAMPLE2
    dxf.add_hatch_polygon(tray_pts, layer="0", color=54, rgb=tray_rgb)
    dxf.add_lwpolyline(tray_pts, layer="0", color=54, closed=True, rgb=tray_rgb)

    text_h = 5.5 * sc
    tick_sz = 2.5 * sc
    x_curr = ox + sec.left_gap * sc
    dxf.add_dim_horizontal(ox, x_curr, oy, oy - 22.0 * sc, _fmt_num(sec.left_gap), text_h=text_h, tick_sz=tick_sz)

    for idx, cab in enumerate(sec.cables):
        d_pwr_raw = cab.overall_diam
        d_pwr = d_pwr_raw * sc
        d_earth = cab.earth_diam * sc
        n_pwr = max(1, cab.n_power)
        n_ear = max(0, cab.n_earth) if d_earth > 0 else 0
        # Inter-group spacing (to the next load) uses Excel's SPACE row, or max(d_curr, d_next)
        if cab.space_after is not None:
            gap_raw = cab.space_after
        elif idx < len(sec.cables) - 1:
            gap_raw = max(d_pwr_raw, sec.cables[idx + 1].overall_diam)
        else:
            gap_raw = d_pwr_raw
        gap = gap_raw * sc
        # Intra-group spacing between identical parallel runs of the same load: max(d, d) = d
        intra_gap_raw = d_pwr_raw
        intra_gap = intra_gap_raw * sc

        pwr_centers: List[float] = []
        for p_idx in range(n_pwr):
            cx_pwr = x_curr + d_pwr / 2.0
            pwr_centers.append(cx_pwr)
            dxf.add_insert("4core", cx_pwr, oy, d_pwr / 100.0, layer="0", color=7)
            dxf.add_dim_horizontal(x_curr, x_curr + d_pwr, oy, oy - 44.0 * sc, _fmt_num(d_pwr_raw), text_h=text_h, tick_sz=tick_sz)
            x_right_edge = x_curr + d_pwr

            # Pair 1 earth cable next to each power cable; put any extras after the last power cable
            if p_idx < n_pwr - 1:
                n_ear_here = 1 if p_idx < n_ear else 0
            else:
                n_ear_here = max(0, n_ear - (n_pwr - 1))
            for e_idx in range(n_ear_here):
                cx_earth = x_right_edge + e_idx * d_earth + d_earth / 2.0
                dxf.add_insert("1core", cx_earth, oy, d_earth / 100.0, layer="0", color=7)

            if p_idx < n_pwr - 1:
                dxf.add_dim_horizontal(x_right_edge, x_right_edge + intra_gap, oy, oy - 22.0 * sc, _fmt_num(intra_gap_raw), text_h=text_h, tick_sz=tick_sz)
                x_curr = x_right_edge + intra_gap
            else:
                x_curr = x_right_edge

        # Single vertical leader + SR. NO. (with curly brace when n_pwr >= 2)
        y_leader_top = oy + h + 45.0 * sc
        if n_pwr == 1:
            cx_lbl = pwr_centers[0]
            dxf.add_line(cx_lbl, oy + d_pwr, cx_lbl, y_leader_top, layer="0", color=3)
            dxf.add_text(cx_lbl, y_leader_top + 6.0 * sc, str(cab.sr_no), 10.0 * sc, layer="0", color=3, halign=1, valign=1)
        else:
            cx_lbl = 0.5 * (pwr_centers[0] + pwr_centers[-1])
            brace_h = 19.3 * sc
            y_brace_base = oy + d_pwr + 4.0 * sc
            dxf.add_group_brace(pwr_centers[0], pwr_centers[-1], y_brace_base, brace_h, layer="0", color=3)
            dxf.add_line(cx_lbl, y_brace_base + brace_h, cx_lbl, y_leader_top, layer="0", color=3)
            dxf.add_text(cx_lbl, y_leader_top + 6.0 * sc, str(cab.sr_no), 10.0 * sc, layer="0", color=3, halign=1, valign=1)

        if idx < len(sec.cables) - 1:
            dxf.add_dim_horizontal(x_curr, x_curr + gap, oy, oy - 22.0 * sc, _fmt_num(gap_raw), text_h=text_h, tick_sz=tick_sz)
            x_curr = x_curr + gap

    spare_px = (ox + w) - x_curr
    if spare_px > 0.1 * sc:
        dxf.add_dim_horizontal(x_curr, ox + w, oy, oy - 22.0 * sc, _fmt_num(spare_px / sc), text_h=text_h, tick_sz=tick_sz)

    dxf.add_dim_horizontal(ox, ox + w, oy, oy - 68.0 * sc, _fmt_num(sec.tray_width), text_h=text_h, tick_sz=tick_sz)
    dxf.add_dim_vertical(ox, ox - 28.0 * sc, oy, oy + h, _fmt_num(sec.tray_height), text_h=text_h, tick_sz=tick_sz)


def write_layout_lisp(
    sections_layout: List[Tuple[TraySection, float, float]],
    lisp_out_path: str,
):
    """Exports table top-mid point (tray_cx, oy - 103.0) matching SECTIONS.dxf layout."""
    slots = []
    txt_lines = []
    for sec, ox, oy in sections_layout:
        cx = ox + sec.tray_width / 2.0
        top_y = oy - 103.0
        slots.append(f"    (list {cx:.3f} {top_y:.3f})")
        txt_lines.append(f"{cx:.3f},{top_y:.3f}")

    content = "\n".join([
        ";; Auto-generated tray center coordinates for TrayViz",
        "(defun _tv_get_table_slots ()",
        "  (list",
        *slots,
        "  )",
        ")",
    ])
    Path(lisp_out_path).write_text(content, encoding="utf-8")
    slots_txt = str(Path(lisp_out_path).with_suffix(".txt"))
    Path(slots_txt).write_text("\n".join(txt_lines), encoding="utf-8")


def _read_metrics(metrics_path: Optional[str]) -> List[Tuple[float, float, float]]:
    res: List[Tuple[float, float, float]] = []
    if not metrics_path or not Path(metrics_path).exists():
        return res
    for raw in Path(metrics_path).read_text(encoding="utf-8").splitlines():
        parts = [p.strip() for p in raw.split(",")]
        if len(parts) >= 3:
            res.append((float(parts[0]), float(parts[1]), float(parts[2])))
    return res


def generate_dxf(xlsx_path: str, dxf_out_path: str, metrics_path: Optional[str] = None) -> List[TraySection]:
    sections = parse_excel_sections(xlsx_path)
    if not sections:
        raise ValueError(f"No valid Print_Area cable tray sections found in {xlsx_path}")

    dxf = DxfWriter()
    metrics = _read_metrics(metrics_path)
    cols = 2
    col_pitch = 1650.0

    sections_layout: List[Tuple[TraySection, float, float]] = []
    if metrics:
        for i, sec in enumerate(sections):
            if i < len(metrics):
                top_mid_x, top_mid_y, sc = metrics[i]
                ox = top_mid_x - (sec.tray_width * sc) / 2.0
                oy = top_mid_y + 103.0 * sc
            else:
                ox = (i % cols) * col_pitch
                oy = -(i // cols) * 550.0
                sc = metrics[0][2]
            draw_tray_section(dxf, sec, ox, oy, sc=sc)
            sections_layout.append((sec, ox, oy))
    else:
        curr_y = 0.0
        for row_start in range(0, len(sections), cols):
            row_secs = sections[row_start : row_start + cols]
            max_rows = max(s.num_table_rows for s in row_secs)
            for c_idx, sec in enumerate(row_secs):
                ox = c_idx * col_pitch
                oy = curr_y
                draw_tray_section(dxf, sec, ox, oy, sc=1.0)
                sections_layout.append((sec, ox, oy))
            curr_y -= max(550.0, max_rows * 12.0 + 340.0)

    dxf.save(dxf_out_path)

    print(f"Generated {dxf_out_path} with {len(sections)} section(s):")
    for sec in sections:
        print(f"  - {sec.name} ({sec.section_id}): width={sec.tray_width}mm, cables={len(sec.cables)}")
    return sections




def export_per_section(
    xlsx_path: str, out_dir: str, areas_filter: Optional[List[str]] = None
) -> List[TraySection]:
    sections = parse_excel_sections(xlsx_path)
    if not sections:
        raise ValueError(f"No valid Print_Area cable tray sections found in {xlsx_path}")

    if areas_filter:
        selected: List[TraySection] = []
        missing: List[str] = []
        for req in areas_filter:
            key = req.strip().lower()
            if not key:
                continue
            matches = [
                s for s in sections
                if s.name.strip().lower() == key or s.section_id.strip().lower() == key
            ]
            if not matches:
                missing.append(req.strip())
            else:
                for m in matches:
                    if m not in selected:
                        selected.append(m)
        if missing:
            available = ", ".join(s.name for s in sections)
            raise ValueError(
                f"Requested Print_Area(s) not found: {', '.join(missing)}\n"
                f"Available Print_Areas: {available}"
            )
        if not selected:
            raise ValueError("No matching Print_Area sections selected.")
        sections = selected

    import time
    out_path = Path(out_dir)
    out_path.mkdir(parents=True, exist_ok=True)
    manifest_lines = []
    run_stamp = time.strftime("%H%M%S") + f"{int((time.time() % 1) * 1000):03d}"

    for idx, sec in enumerate(sections):
        dxf = DxfWriter()
        # Center tray horizontally at x = 0.0, floor at y = 0.0
        draw_tray_section(dxf, sec, -sec.tray_width / 2.0, 0.0, sc=1.0)
        safe_name = re.sub(r"[^A-Za-z0-9_]+", "_", sec.name).strip("_") or "area"
        # Unique filename per run so AutoCAD never reuses a cached block definition
        dxf_file = out_path / f"sec_{safe_name}_{run_stamp}_{idx:03d}.dxf"
        dxf.save(str(dxf_file))
        manifest_lines.append(
            f"{dxf_file}|{sec.sheet_range}|{sec.tray_width:.2f}|{sec.tray_height:.2f}|{sec.name}"
        )

    (out_path / "manifest.txt").write_text("\n".join(manifest_lines), encoding="utf-8")
    print(f"Exported {len(sections)} individual section DXF(s) to {out_dir}")
    return sections

def run_gui():
    import tkinter as tk
    from tkinter import filedialog, messagebox

    root = tk.Tk()
    root.withdraw()

    xlsx_path = filedialog.askopenfilename(
        title="Select Cable Tray Excel File",
        filetypes=[("Excel Files", "*.xlsx *.xlsm"), ("All Files", "*.*")],
    )
    if not xlsx_path:
        return

    default_out = str(Path(xlsx_path).with_suffix(".dxf"))
    dxf_path = filedialog.asksaveasfilename(
        title="Save DXF Output As",
        initialdir=str(Path(xlsx_path).parent),
        initialfile=Path(default_out).name,
        defaultextension=".dxf",
        filetypes=[("AutoCAD DXF", "*.dxf")],
    )
    if not dxf_path:
        return

    try:
        sections = generate_dxf(xlsx_path, dxf_path)
        summary = "\n".join(f"• {s.section_id}: {s.tray_width:.0f}mm ({len(s.cables)} cables)" for s in sections)
        messagebox.showinfo("Done", f"Saved DXF:\n{dxf_path}\n\nSections ({len(sections)}):\n{summary}")
    except Exception as exc:
        messagebox.showerror("Error", str(exc))


def main():
    if len(sys.argv) == 1:
        run_gui()
        return

    parser = argparse.ArgumentParser(description="Generate cable tray cross-section DXF from Excel Print_Areas.")
    parser.add_argument("xlsx", help="Path to input Excel (.xlsx) file")
    parser.add_argument("-o", "--output", default=None, help="Output DXF file path")
    parser.add_argument("--metrics", default=None, help="Optional table metrics file from SecVizTables.dll")
    parser.add_argument("--per-section-dir", default=None, help="Export one DXF per section + manifest.txt into this directory")
    parser.add_argument("--areas", default=None, help="Optional comma-separated list of Print_Area names (or Section IDs) to export")
    args = parser.parse_args()

    if args.per_section_dir:
        areas_list = [a.strip() for a in args.areas.split(",") if a.strip()] if args.areas else None
        export_per_section(args.xlsx, args.per_section_dir, areas_filter=areas_list)
    else:
        out = args.output or str(Path(args.xlsx).with_suffix(".dxf"))
        generate_dxf(args.xlsx, out, metrics_path=args.metrics)


if __name__ == "__main__":
    main()