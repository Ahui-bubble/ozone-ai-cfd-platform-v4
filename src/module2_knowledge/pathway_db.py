# -*- coding: utf-8 -*-
"""把各污染物降解网络写入 SQLite，报告只读这张表。"""

from __future__ import annotations

import sqlite3
import sys
from pathlib import Path
from typing import Dict, List, Optional

_SRC_DIR = str(Path(__file__).resolve().parents[1])
if _SRC_DIR not in sys.path:
    sys.path.insert(0, _SRC_DIR)

from common.paths import KINETICS_DB, ensure_dir, get_logger

logger = get_logger("pathway_db")

PATHWAY_VERSION = "path-v1"
TABLE = "PollutantPathway"


def _connect() -> sqlite3.Connection:
    ensure_dir(KINETICS_DB)
    conn = sqlite3.connect(KINETICS_DB)
    conn.row_factory = sqlite3.Row
    return conn


def _init(conn: sqlite3.Connection) -> None:
    conn.execute("""
        CREATE TABLE IF NOT EXISTS PathwayMeta (
            key TEXT PRIMARY KEY,
            value TEXT
        )
    """)
    conn.execute(f"""
        CREATE TABLE IF NOT EXISTS {TABLE} (
            pollutant_en TEXT NOT NULL,
            cas TEXT,
            step_no INTEGER NOT NULL,
            reactant TEXT,
            product TEXT,
            step_type TEXT,
            k1 REAL,
            k2 REAL,
            k_o3 REAL,
            k_oh REAL,
            note TEXT,
            source_doi TEXT,
            source_title TEXT,
            source_year INTEGER,
            basis TEXT,
            PRIMARY KEY (pollutant_en, step_no, reactant, product)
        )
    """)
    conn.commit()


def _best_papers(conn: sqlite3.Connection) -> Dict[str, tuple]:
    try:
        rows = conn.execute("""
            SELECT pollutant_en, doi, title, year
            FROM LiteratureMeta
            WHERE pollutant_en IS NOT NULL AND doi IS NOT NULL AND doi != ''
        """).fetchall()
    except sqlite3.OperationalError:
        return {}
    best: Dict[str, tuple] = {}
    for row in rows:
        key = str(row["pollutant_en"]).strip().lower()
        title = str(row["title"] or "")
        year = int(row["year"] or 0)
        score = 10 if key and key in title.lower() else 1
        cand = (score, year, str(row["doi"]), title)
        prev = best.get(key)
        if prev is None or cand[0] > prev[0] or (cand[0] == prev[0] and cand[1] > prev[1]):
            best[key] = cand
    return best


def rebuild_pathways() -> int:
    """用已建降解网络和已爬文献来源重写路径表。"""
    from module2_knowledge.build_k_and_pathways import build_networks, fill_parents

    parents = fill_parents()
    net = build_networks(parents)
    parent_k = {
        str(r["pollutant"]): (float(r["k1"]), float(r["k2"]))
        for _, r in parents.iterrows()
    }
    conn = _connect()
    try:
        _init(conn)
        papers = _best_papers(conn)
        conn.execute(f"DELETE FROM {TABLE}")
        n = 0
        for _, row in net.iterrows():
            name = str(row["pollutant"])
            k1, k2 = parent_k.get(name, (None, None))
            paper = papers.get(name.lower())
            if paper:
                _, year, doi, title = paper
                basis = "literature_linked"
            else:
                year, doi, title = None, "", ""
                basis = "network_only"
            conn.execute(f"""
                INSERT OR REPLACE INTO {TABLE}
                (pollutant_en, cas, step_no, reactant, product, step_type,
                 k1, k2, k_o3, k_oh, note, source_doi, source_title,
                 source_year, basis)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
            """, (
                name, str(row["cas"]), int(row["round"]),
                str(row["reactant"]), str(row["product"]), str(row["step_type"]),
                k1, k2, float(row["k_O3"]), float(row["k_OH"]), str(row["note"]),
                doi, title, year, basis,
            ))
            n += 1
        conn.execute(
            "INSERT OR REPLACE INTO PathwayMeta (key, value) VALUES ('version', ?)",
            (PATHWAY_VERSION,))
        conn.commit()
        logger.info("降解网络入库 %d 步", n)
        return n
    finally:
        conn.close()


def ensure_pathway_db() -> None:
    conn = _connect()
    try:
        _init(conn)
        row = conn.execute(
            "SELECT value FROM PathwayMeta WHERE key='version'").fetchone()
        count = conn.execute(f"SELECT COUNT(*) AS n FROM {TABLE}").fetchone()["n"]
        ready = row is not None and row["value"] == PATHWAY_VERSION and count > 0
    finally:
        conn.close()
    if not ready:
        rebuild_pathways()


def fetch_network(pollutant_en: str) -> Optional[Dict]:
    """返回该物种路径。库中没有则返回 None。"""
    ensure_pathway_db()
    conn = _connect()
    try:
        rows = conn.execute(f"""
            SELECT * FROM {TABLE}
            WHERE lower(pollutant_en)=lower(?)
            ORDER BY step_no, reactant, product
        """, (pollutant_en,)).fetchall()
    finally:
        conn.close()
    if not rows:
        return None
    steps = [dict(r) for r in rows]
    head = steps[0]
    return {
        "pollutant_en": head["pollutant_en"],
        "cas": head["cas"],
        "k1": head["k1"],
        "k2": head["k2"],
        "source_doi": head["source_doi"] or "",
        "source_title": head["source_title"] or "",
        "source_year": head["source_year"],
        "basis": head["basis"],
        "steps": steps,
    }


def list_pollutants() -> List[str]:
    ensure_pathway_db()
    conn = _connect()
    try:
        rows = conn.execute(
            f"SELECT DISTINCT pollutant_en FROM {TABLE} ORDER BY pollutant_en"
        ).fetchall()
    finally:
        conn.close()
    return [r["pollutant_en"] for r in rows]
