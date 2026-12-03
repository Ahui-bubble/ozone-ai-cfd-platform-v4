# -*- coding: utf-8 -*-
"""报告用：一张降解路径图、沿塔高浓度曲线，以及对应的白话说明。"""

from __future__ import annotations

import sys
from io import BytesIO
from pathlib import Path
from typing import Dict, List, Optional, Tuple

_SRC_DIR = str(Path(__file__).resolve().parents[1])
if _SRC_DIR not in sys.path:
    sys.path.insert(0, _SRC_DIR)

from module2_knowledge.pathway_db import fetch_network
from module3_ml.crn_ode_solver import solve_n_cstr
from module4_ui.water_quality import POLLUTANT_ZH

# 能画成结构式的常见物质。其余名称用文字框。
_SMILES = {
    "苯酚": "Oc1ccccc1",
    "phenol": "Oc1ccccc1",
    "甲酚": "Cc1ccc(O)cc1",
    "cresol": "Cc1ccc(O)cc1",
    "邻苯二酚": "Oc1ccccc1O",
    "catechol": "Oc1ccccc1O",
    "对苯二酚": "Oc1ccc(O)cc1",
    "间苯二酚": "Oc1cccc(O)c1",
    "resorcinol": "Oc1cccc(O)c1",
    "对苯醌": "O=C1C=CC(=O)C=C1",
    "苯醌": "O=C1C=CC(=O)C=C1",
    "顺丁烯二酸": "O=C(O)/C=C\\C(=O)O",
    "乙二酸": "O=C(O)C(=O)O",
    "草酸": "O=C(O)C(=O)O",
    "丙二酸": "O=C(O)CC(=O)O",
    "甲酸": "O=CO",
    "乙酸": "CC(=O)O",
    "苯甲酸": "O=C(O)c1ccccc1",
    "邻苯二甲酸": "O=C(O)c1ccccc1C(=O)O",
    "对氨基酚": "Nc1ccc(O)cc1",
    "硝基苯": "O=[N+]([O-])c1ccccc1",
    "nitrobenzene": "O=[N+]([O-])c1ccccc1",
    "苯胺": "Nc1ccccc1",
    "aniline": "Nc1ccccc1",
    "羟基芳烃": "Oc1ccccc1",
    "氰酸根": "N#C[O-]",
    "氮气": "N#N",
    "碳酸氢根": "OC(=O)[O-]",
}


def _zh(name: str) -> str:
    return POLLUTANT_ZH.get(name, name)


def _font(size: int):
    from PIL import ImageFont
    for path in (r"C:\Windows\Fonts\msyh.ttc", r"C:\Windows\Fonts\simhei.ttf"):
        if Path(path).exists():
            return ImageFont.truetype(path, size)
    return ImageFont.load_default()


def _mol_image(name: str, size: Tuple[int, int]):
    smi = _SMILES.get(name) or _SMILES.get(_zh(name))
    if not smi:
        return None
    try:
        from rdkit import Chem
        from rdkit.Chem import Draw
        mol = Chem.MolFromSmiles(smi)
        if mol is None:
            return None
        return Draw.MolToImage(mol, size=size)
    except Exception:
        return None


def _profile(conc: float, k1: float, k2: float, hrt: float,
             n_cstr: float, height_m: float, k_scale: float) -> Tuple[List[float], List[float]]:
    sol = solve_n_cstr(
        hrt_min=hrt, k1=k1, k2=k2, initial_cod=max(conc, 1e-9),
        n_cstr=n_cstr, k_scale=k_scale)
    n = max(int(sol["n_cstr"]), 1)
    zs = [0.0]
    cs = [float(conc)]
    for stage in sol["stage_profile"]:
        zs.append(float(stage["stage"]) / n * float(height_m))
        cs.append(float(stage["c_a"]))
    return zs, cs


def _fmt_pct(pct: float) -> str:
    if pct >= 99.95 and pct < 100:
        return f"{pct:.2f}%"
    return f"{pct:.1f}%"


def _edges_for(pollutants: List[Dict], k1_fallback: float, k2_fallback: float) -> List[Dict]:
    edges = []
    for pol in pollutants:
        en = str(pol.get("en") or pol.get("name") or "")
        zh = str(pol.get("name") or _zh(en))
        net = fetch_network(en)
        if net is None or not net.get("k1"):
            edges.append({
                "src": zh, "dst": "中间产物",
                "k_oh": float(k1_fallback), "k_o3": None, "k_note": "k1",
            })
            edges.append({
                "src": "中间产物", "dst": "二氧化碳和水",
                "k_oh": float(k2_fallback), "k_o3": None, "k_note": "k2",
            })
            continue
        for step in net["steps"]:
            if step["step_type"] == "parent":
                continue
            src = _zh(str(step["reactant"]))
            dst = _zh(str(step["product"]))
            edges.append({
                "src": src,
                "dst": dst,
                "k_oh": float(step["k_oh"]) if step.get("k_oh") is not None else None,
                "k_o3": float(step["k_o3"]) if step.get("k_o3") is not None else None,
                "k_note": "both",
            })
    return edges


def _merge_edges(edges: List[Dict]) -> List[Dict]:
    """相同起终点并成一条箭头。k 不同时标出范围。"""
    grouped: Dict[Tuple[str, str], List[Dict]] = {}
    for edge in edges:
        grouped.setdefault((edge["src"], edge["dst"]), []).append(edge)
    out = []
    for (src, dst), items in grouped.items():
        ohs = [e["k_oh"] for e in items if e.get("k_oh") is not None]
        o3s = [e["k_o3"] for e in items if e.get("k_o3") is not None]
        out.append({
            "src": src,
            "dst": dst,
            "k_oh": ohs,
            "k_o3": o3s,
            "k_note": items[0]["k_note"],
        })
    return out


def _k_label(edge: Dict) -> str:
    def rng(vals: List[float]) -> str:
        if not vals:
            return ""
        lo, hi = min(vals), max(vals)
        if abs(hi - lo) < 1e-4:
            return f"{lo:.3f}"
        return f"{lo:.3f}–{hi:.3f}"

    if edge["k_note"] == "k1":
        return "k1 " + rng(edge["k_oh"])
    if edge["k_note"] == "k2":
        return "k2 " + rng(edge["k_oh"])
    parts = []
    oh = rng(edge["k_oh"])
    o3 = rng(edge["k_o3"])
    if oh:
        parts.append("kOH " + oh)
    if o3:
        parts.append("kO3 " + o3)
    return "\n".join(parts)


def _columns(names: List[str], edges: List[Dict]) -> Dict[str, int]:
    edges = [e for e in edges if e["src"] != e["dst"]]
    col = {name: 0 for name in names}
    for edge in edges:
        col.setdefault(edge["src"], 0)
        col.setdefault(edge["dst"], 0)
    for _ in range(6):
        changed = False
        for edge in edges:
            want = min(col[edge["src"]] + 1, 6)
            if col[edge["dst"]] < want:
                col[edge["dst"]] = want
                changed = True
        if not changed:
            break
    used = sorted(set(col.values()))
    remap = {old: i for i, old in enumerate(used)}
    return {name: remap[c] for name, c in col.items()}


def _draw_network(edges: List[Dict], inlets: List[str]) -> bytes:
    from PIL import Image, ImageDraw

    edges = _merge_edges(edges)
    if not edges:
        img = Image.new("RGB", (640, 120), "white")
        draw = ImageDraw.Draw(img)
        draw.text((16, 40), "本次没有可绘制的降解步骤。", fill="black", font=_font(18))
        buf = BytesIO()
        img.save(buf, format="PNG")
        return buf.getvalue()

    col = _columns(inlets, edges)
    buckets: Dict[int, List[str]] = {}
    for name, c in col.items():
        buckets.setdefault(c, [])
        if name not in buckets[c]:
            buckets[c].append(name)
    for c in buckets:
        buckets[c].sort()

    nw, nh = 168, 118
    gap_x, gap_y = 108, 36
    margin = 24
    max_c = max(buckets)
    max_n = max(len(v) for v in buckets.values())
    width = margin * 2 + (max_c + 1) * nw + max_c * gap_x
    height = margin * 2 + max_n * nh + max(max_n - 1, 0) * gap_y
    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)
    pos = {}
    for c, names in buckets.items():
        block_h = len(names) * nh + max(len(names) - 1, 0) * gap_y
        y0 = (height - block_h) / 2
        for i, name in enumerate(names):
            x = margin + c * (nw + gap_x)
            y = y0 + i * (nh + gap_y)
            pos[name] = (x, y, x + nw, y + nh)
            mol = _mol_image(name, (nw - 8, nh - 28))
            draw.rounded_rectangle((x, y, x + nw, y + nh), radius=8, outline="#334155", width=2, fill="white")
            if mol is not None:
                img.paste(mol, (int(x + 4), int(y + 4)))
            else:
                font = _font(16)
                bbox = draw.textbbox((0, 0), name, font=font)
                tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
                draw.text((x + (nw - tw) / 2, y + (nh - th) / 2 - 8), name, fill="#0f172a", font=font)
            cap = _font(13)
            cb = draw.textbbox((0, 0), name, font=cap)
            cw = cb[2] - cb[0]
            draw.text((x + (nw - cw) / 2, y + nh - 20), name, fill="#1e293b", font=cap)

    label_font = _font(12)
    draw_edges = [e for e in edges if e["src"] != e["dst"] and e["src"] in pos and e["dst"] in pos]
    for i, edge in enumerate(draw_edges):
        x1, y1, x2, y2 = pos[edge["src"]]
        x3, y3, x4, y4 = pos[edge["dst"]]
        start = (x2, (y1 + y2) / 2)
        end = (x3 - 2, (y3 + y4) / 2)
        draw.line((start, end), fill="#0f766e", width=2)
        sign = -1 if end[0] >= start[0] else 1
        ang_x = end[0] + sign * 10
        draw.polygon(
            [(end[0], end[1]), (ang_x, end[1] - 5), (ang_x, end[1] + 5)],
            fill="#0f766e",
        )
        label = _k_label(edge)
        if not label:
            continue
        shift = ((i % 3) - 1) * 16
        mx = start[0] + (end[0] - start[0]) * 0.55
        my = (start[1] + end[1]) / 2 + shift
        bb = draw.multiline_textbbox((0, 0), label, font=label_font, spacing=2)
        tw, th = bb[2] - bb[0], bb[3] - bb[1]
        pad = 2
        draw.rectangle(
            (mx - tw / 2 - pad, my - th - pad, mx + tw / 2 + pad, my + pad),
            fill="white",
        )
        draw.multiline_text(
            (mx - tw / 2, my - th), label, fill="#9a3412", font=label_font, spacing=2, align="center")

    buf = BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def _plot_png(series: List[Tuple[str, List[float], List[float]]]) -> bytes:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib import font_manager

    for font_path in (r"C:\Windows\Fonts\msyh.ttc", r"C:\Windows\Fonts\simhei.ttf"):
        if Path(font_path).exists():
            font_manager.fontManager.addfont(font_path)
            plt.rcParams["font.sans-serif"] = [font_manager.FontProperties(fname=font_path).get_name()]
            break
    plt.rcParams["axes.unicode_minus"] = False
    fig, ax = plt.subplots(figsize=(8.2, 4.6), dpi=120)
    for name, zs, cs in series:
        ax.plot(zs, cs, marker="o", linewidth=1.6, label=name)
    ax.set_xlabel("塔高 (m)")
    ax.set_ylabel("浓度 (mg/L)")
    ax.grid(True, alpha=0.3)
    ax.legend(fontsize=8)
    fig.tight_layout()
    buf = BytesIO()
    fig.savefig(buf, format="png")
    plt.close(fig)
    return buf.getvalue()


def build_pathway_block(pollutants: List[Dict], rec: Dict, kinfo: Dict) -> Dict:
    """第 3、4 节：一张路径图和沿塔高浓度。"""
    height = float(rec.get("H_m") or 0.0)
    hrt = float(rec.get("hrt_min") or 0.0)
    n_cstr = float(rec.get("n_cstr") or 1.0)
    k_scale = float(kinfo.get("k_scale") or 1.0)
    k1_fallback = float(kinfo.get("k1_base") or kinfo.get("k1_eff") or 0.05)
    k2_fallback = float(kinfo.get("k2_base") or kinfo.get("k2_eff") or 0.02)
    usable = []
    for pol in pollutants:
        conc = float(pol.get("concentration") or 0.0)
        if conc > 0 and height > 0 and hrt > 0:
            usable.append(pol)
    if not usable:
        return {
            "md": "## 3. 污染物怎样被降解\n\n本次没有可计算的污染物浓度。\n",
            "png": b"",
            "network": b"",
            "conc_rows": [],
            "edge_rows": [],
        }

    inlets = [str(p.get("name") or _zh(str(p.get("en") or ""))) for p in usable]
    edges = _edges_for(usable, k1_fallback, k2_fallback)
    network = _draw_network(edges, inlets)
    lines = [
        "## 3. 污染物怎样被降解",
        "",
        "下图把本次这几种污染物的降解步骤画在一起。能对应到具体分子的，画出结构式；"
        "只有类别名称的，用文字框表示。",
        "箭头上的数字是这一步的反应快慢，单位是 1/min。kOH 表示靠羟基自由基，kO3 表示靠臭氧。",
        "几条箭头指向同一种物质，表示不同污染物会生成相同的中间产物，后面的降解会叠在一起。",
        "",
        "[[IMG:network]]",
        "",
        "## 4. 浓度沿塔高怎么变",
        "",
        "水从塔底进入，一边上升一边被氧化，污染物浓度逐渐下降。"
        f"下面横轴是塔高（这台塔高 {height:.1f} m），纵轴是每种污染物还剩下多少。",
        "",
        "[[IMG:height]]",
        "",
        "下表是每种污染物本身的预测结果，不是整股废水的 COD 去除率。",
        "曲线后段变缓，只说明这种污染物本身下降变慢。",
        "",
        "| 污染物 | 进水 (mg/L) | 预测出水 (mg/L) | 母体去除率 |",
        "| --- | --- | --- | --- |",
    ]
    series = []
    conc_rows = []
    for pol in usable:
        en = str(pol.get("en") or pol.get("name") or "")
        zh = str(pol.get("name") or _zh(en))
        conc = float(pol["concentration"])
        net = fetch_network(en)
        if net and net.get("k1"):
            k1 = float(net["k1"])
            k2 = float(net["k2"] or (0.375 * k1))
        else:
            k1, k2 = k1_fallback, k2_fallback
        zs, cs = _profile(conc, k1, k2, hrt, n_cstr, height, k_scale)
        series.append((zh, zs, cs))
        pct = ((cs[0] - cs[-1]) / cs[0] * 100.0) if cs[0] else 0.0
        conc_rows.append({
            "污染物": zh,
            "进水 (mg/L)": round(cs[0], 2),
            "预测出水 (mg/L)": round(cs[-1], 2),
            "母体去除率": _fmt_pct(pct),
        })
        lines.append(
            f"| {zh} | {cs[0]:.2f} | {cs[-1]:.2f} | {_fmt_pct(pct)} |"
        )
    lines.append("")
    edge_rows = []
    for edge in _merge_edges(edges):
        if edge["src"] == edge["dst"]:
            continue
        def _one(vals):
            if not vals:
                return "—"
            lo, hi = min(vals), max(vals)
            if abs(hi - lo) < 1e-4:
                return f"{lo:.3f}"
            return f"{lo:.3f}–{hi:.3f}"
        edge_rows.append({
            "从": edge["src"],
            "到": edge["dst"],
            "kOH (1/min)": _one(edge["k_oh"]),
            "kO3 (1/min)": _one(edge["k_o3"]) if edge["k_note"] == "both" else "—",
        })
    return {
        "md": "\n".join(lines),
        "png": _plot_png(series),
        "network": network,
        "conc_rows": conc_rows,
        "edge_rows": edge_rows,
    }
