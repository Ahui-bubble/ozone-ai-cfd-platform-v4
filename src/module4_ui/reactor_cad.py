# -*- coding: utf-8 -*-
"""臭氧氧化塔 DXF 方案图：典型塔主视图、全部并列塔布置图、管口表。"""

from __future__ import annotations

import math
from typing import List


def _pair(code: int, value) -> str:
    return f"{code}\n{value}\n"


def _u(text: str) -> str:
    out = []
    for ch in str(text):
        if ord(ch) < 128 and ch not in "\n\r":
            out.append(ch)
        else:
            out.append(f"\\U+{ord(ch):04X}")
    return "".join(out)


def _dn(flow_m3h: float, velocity_ms: float) -> int:
    if flow_m3h <= 0:
        return 50
    diam_mm = math.sqrt(4.0 * (flow_m3h / 3600.0) / velocity_ms / math.pi) * 1000.0
    for std in (25, 32, 40, 50, 65, 80, 100, 125, 150, 200, 250, 300, 350, 400, 500, 600):
        if std >= diam_mm:
            return std
    return 600


def _conn(dn: int) -> str:
    """DN50 及以下按外螺纹（外丝），更大按法兰。方案假定，不是制造丝扣。"""
    return "外螺纹" if int(dn) <= 50 else "法兰"


def dxf_bytes(diameter_m: float, height_m: float, bed_frac: float = 0.0,
              liquid_m3h: float = 0.0, gas_m3h: float = 0.0,
              n_units: int = 1) -> bytes:
    """A3 横版方案图，单位 mm。液气量按单座计，总管按并列座数合计。"""
    d_mm = max(float(diameter_m), 0.2) * 1000.0
    h_mm = max(float(height_m), 0.5) * 1000.0
    bed_frac = min(max(float(bed_frac or 0.0), 0.0), 0.9)
    n_units = max(int(n_units or 1), 1)
    dn_liq = _dn(liquid_m3h, 1.0)
    dn_gas = _dn(gas_m3h, 15.0)
    dn_head = _dn(float(liquid_m3h) * n_units, 1.0)
    conn_liq = _conn(dn_liq)
    conn_gas = _conn(dn_gas)
    conn_head = _conn(dn_head)

    pw, ph = 420.0, 297.0
    ents: List[str] = []

    def line(x1, y1, x2, y2, layer="VIEW"):
        ents.append(
            _pair(0, "LINE") + _pair(8, layer)
            + _pair(10, f"{x1:.3f}") + _pair(20, f"{y1:.3f}") + _pair(30, "0")
            + _pair(11, f"{x2:.3f}") + _pair(21, f"{y2:.3f}") + _pair(31, "0")
        )

    def circle(cx, cy, r, layer="VIEW"):
        ents.append(
            _pair(0, "CIRCLE") + _pair(8, layer)
            + _pair(10, f"{cx:.3f}") + _pair(20, f"{cy:.3f}") + _pair(30, "0")
            + _pair(40, f"{r:.3f}")
        )

    def text(x, y, content, h=3.5, layer="TEXT"):
        ents.append(
            _pair(0, "TEXT") + _pair(8, layer)
            + _pair(10, f"{x:.3f}") + _pair(20, f"{y:.3f}") + _pair(30, "0")
            + _pair(40, f"{h:.2f}") + _pair(1, _u(content))
        )

    def rect(x, y, w, h, layer="FRAME"):
        line(x, y, x + w, y, layer)
        line(x + w, y, x + w, y + h, layer)
        line(x + w, y + h, x, y + h, layer)
        line(x, y + h, x, y, layer)

    def dim_h(x1, x2, y, label, tick=8.0):
        line(x1, y, x2, y, "DIM")
        line(x1, y - tick / 2, x1, y + tick / 2, "DIM")
        line(x2, y - tick / 2, x2, y + tick / 2, "DIM")
        text((x1 + x2) / 2 - 8, y + 1.5, label, 3.2, "DIM")

    def dim_v(x, y1, y2, label):
        line(x, y1, x, y2, "DIM")
        line(x - 1.5, y1, x + 1.5, y1, "DIM")
        line(x - 1.5, y2, x + 1.5, y2, "DIM")
        text(x + 2.0, (y1 + y2) / 2, label, 3.2, "DIM")

    rect(5, 5, pw - 10, ph - 10, "FRAME")
    rect(10, 10, pw - 20, ph - 20, "FRAME")

    title_x, title_y, title_w, title_h = 230.0, 12.0, 178.0, 46.0
    rect(title_x, title_y, title_w, title_h, "TITLE")
    line(title_x, title_y + 16, title_x + title_w, title_y + 16, "TITLE")
    line(title_x, title_y + 31, title_x + title_w, title_y + 31, "TITLE")
    line(title_x + 90, title_y, title_x + 90, title_y + 31, "TITLE")
    text(title_x + 8, title_y + 34, "臭氧催化氧化塔", 5.0, "TITLE")
    text(title_x + 118, title_y + 34, "方案图", 4.0, "TITLE")
    text(title_x + 4, title_y + 20, f"塔径 {d_mm:.0f} mm  并列 {n_units} 座", 3.2, "TITLE")
    text(title_x + 4, title_y + 4, f"塔高 {h_mm:.0f} mm", 3.2, "TITLE")
    text(title_x + 96, title_y + 20, "单位 mm", 3.2, "TITLE")
    text(title_x + 96, title_y + 4, "图号 OX-COL-01", 3.2, "TITLE")

    draw_h = 165.0
    scale = draw_h / h_mm
    draw_d = d_mm * scale
    if draw_d > 78:
        scale *= 78 / draw_d
        draw_h = h_mm * scale
        draw_d = d_mm * scale
    vx, vy = 36.0, 78.0
    bed_h = draw_h * bed_frac

    rect(vx, vy, draw_d, draw_h, "VIEW")
    if bed_h > 2:
        line(vx, vy + bed_h, vx + draw_d, vy + bed_h, "BED")
        step = 3.5
        y = vy + 2
        while y < vy + bed_h - 1:
            line(vx + 1.5, y, vx + draw_d - 1.5, min(y + 6, vy + bed_h - 1), "HATCH")
            y += step
    cx = vx + draw_d / 2
    line(cx, vy - 8, cx, vy + draw_h + 8, "CENTER")
    nozzle_w = max(draw_d * 0.16, 6)
    line(cx - nozzle_w / 2, vy, cx - nozzle_w / 2, vy - 8, "VIEW")
    line(cx + nozzle_w / 2, vy, cx + nozzle_w / 2, vy - 8, "VIEW")
    line(cx - nozzle_w / 2, vy - 8, cx + nozzle_w / 2, vy - 8, "VIEW")
    line(cx - nozzle_w / 2, vy + draw_h, cx - nozzle_w / 2, vy + draw_h + 8, "VIEW")
    line(cx + nozzle_w / 2, vy + draw_h, cx + nozzle_w / 2, vy + draw_h + 8, "VIEW")
    line(cx - nozzle_w / 2, vy + draw_h + 8, cx + nozzle_w / 2, vy + draw_h + 8, "VIEW")
    gas_y = vy + max(bed_h * 0.35, 8)
    line(vx, gas_y, vx - 10, gas_y, "VIEW")
    line(vx - 10, gas_y - nozzle_w / 3, vx - 10, gas_y + nozzle_w / 3, "VIEW")
    line(vx + draw_d, vy + draw_h - 8, vx + draw_d + 10, vy + draw_h - 8, "VIEW")
    text(cx - 6, vy - 16, "N1", 3.0)
    text(cx - 6, vy + draw_h + 10, "N2", 3.0)
    text(vx - 18, gas_y + 1, "N3", 3.0)
    text(vx + draw_d + 11, vy + draw_h - 10, "N4", 3.0)
    text(vx, vy + draw_h + 22, "主视图（典型塔）", 4.0)

    dim_h(vx, vx + draw_d, vy - 24, f"D {d_mm:.0f}")
    dim_v(vx + draw_d + 16, vy, vy + draw_h, f"H {h_mm:.0f}")
    if bed_h > 4:
        dim_v(vx - 14, vy, vy + bed_h, f"填料 {h_mm * bed_frac:.0f}")

    band_x, band_y, band_w, band_h = 150.0, 198.0, 250.0, 74.0
    text(band_x, band_y + band_h + 2, "布置图（全部并列塔）", 3.6)
    inlet_y = band_y + 16.0
    outlet_y = band_y + band_h - 14.0
    cy = (inlet_y + outlet_y) / 2.0
    pitch = band_w / n_units
    radius = min(13.0, pitch * 0.34, (outlet_y - inlet_y) * 0.28)
    radius = max(radius, 3.5)
    x0 = band_x + pitch / 2.0
    x_left = x0 - radius
    x_right = x0 + (n_units - 1) * pitch + radius
    line(x_left, inlet_y, x_right, inlet_y, "VIEW")
    line(x_left, outlet_y, x_right, outlet_y, "VIEW")
    text(band_x, inlet_y - 7.0, f"进液总管 H1  DN{dn_head}  {conn_head}", 2.5)
    text(band_x, outlet_y + 2.0, f"出液总管 H2  DN{dn_head}  {conn_head}", 2.5)
    label_pitch = pitch >= 22.0
    for i in range(n_units):
        tcx = x0 + i * pitch
        circle(tcx, cy, radius, "VIEW")
        line(tcx, cy - radius, tcx, inlet_y, "VIEW")
        line(tcx, cy + radius, tcx, outlet_y, "VIEW")
        text(tcx - 3.2, cy - 1.2, f"{i + 1}#", 2.4)
        if label_pitch:
            text(tcx + 1.5, inlet_y + 1.2, "N1", 2.2)
            text(tcx + 1.5, outlet_y - 4.5, "N2", 2.2)
    if n_units >= 2:
        text(band_x, band_y + 2.0, f"塔中心距按 {1.5 * d_mm:.0f} mm 示意（1.5倍塔径），布置不按比例", 2.3)
    else:
        text(band_x, band_y + 2.0, "单座布置。总管与塔管口同径。", 2.3)

    table_x, table_y = 150.0, 176.0
    rows = [
        ("代号", "名称", "公称直径", "连接"),
        ("N1", "单座进水", f"DN{dn_liq}", conn_liq),
        ("N2", "单座出水", f"DN{dn_liq}", conn_liq),
        ("N3", "单座进气", f"DN{dn_gas}", conn_gas),
        ("N4", "单座排气", f"DN{dn_gas}", conn_gas),
        ("H1", "进液总管", f"DN{dn_head}", conn_head),
        ("H2", "出液总管", f"DN{dn_head}", conn_head),
    ]
    row_h, col_w = 7.2, (16.0, 28.0, 24.0, 22.0)
    total_w = sum(col_w)
    for i, row in enumerate(rows):
        y = table_y - i * row_h
        line(table_x, y, table_x + total_w, y, "TABLE")
        x = table_x
        for val, w in zip(row, col_w):
            line(x, y, x, y - row_h, "TABLE")
            text(x + 1.2, y - row_h + 2.0, val, 2.5, "TABLE")
            x += w
        line(table_x + total_w, y, table_x + total_w, y - row_h, "TABLE")
    line(table_x, table_y - len(rows) * row_h, table_x + total_w, table_y - len(rows) * row_h, "TABLE")
    text(table_x, table_y + 3.5, "管口表", 3.6)

    notes = [
        "说明",
        "1. 主视图是单座典型塔，各座尺寸相同。布置图画全部并列塔。",
        "2. 每座下部 N1 接进液总管，上部 N2 接出液总管。N3、N4 见主视图。",
        "3. 管径按流速估算：水约 1 m/s，气约 15 m/s。尺寸单位 mm。",
        "4. DN50 及以下为外螺纹（外丝），更大为法兰。方案假定，不标内丝，不是制造丝扣。",
        "5. 未表示壁厚、法兰螺栓和设备重量。",
    ]
    ny = 40.0
    for i, note in enumerate(notes):
        text(16, ny - i * 5.4, note, 2.4)

    body = "".join(ents)
    dxf = (
        _pair(0, "SECTION") + _pair(2, "HEADER")
        + _pair(9, "$ACADVER") + _pair(1, "AC1009")
        + _pair(9, "$INSUNITS") + _pair(70, 4)
        + _pair(0, "ENDSEC")
        + _pair(0, "SECTION") + _pair(2, "ENTITIES")
        + body
        + _pair(0, "ENDSEC")
        + _pair(0, "EOF")
    )
    return dxf.encode("ascii")
