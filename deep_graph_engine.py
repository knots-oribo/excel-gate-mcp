import re
from collections import deque

# =====================================================================
# Zero-Trust State Escrow: Deep Dependency Graph Engine (v0.3)
# 追加対応:
#   1. VLOOKUP_COL_INDEX_DRIFT (VLOOKUP第3引数=参照列番号のズレ)
#   2. MERGED_CELL_SKELETON_COLLAPSE (結合セル骨格の消失・変質)
#   3. CROSS_SHEET_REF_SEVERED (別シート参照の切断・改変)
# =====================================================================

CELL_RE = re.compile(r"^(?:'[^']+'!|[A-Za-z0-9_]+!)?\$?([A-Z]+)\$?([0-9]+)$")
RANGE_TOKEN_RE = re.compile(r"((?:'[^']+'!|[A-Za-z0-9_]+!)?\$?[A-Z]+\$?[0-9]+)(?::(\$?[A-Z]+\$?[0-9]+))?")
SHEET_CELL_RE = re.compile(r"(?:'([^']+)'|([A-Za-z0-9_]+))!\$?([A-Z]+)\$?([0-9]+)")
VLOOKUP_RE = re.compile(r"=\s*VLOOKUP\s*\(\s*([^,]+)\s*,\s*([^,]+)\s*,\s*([0-9]+)\s*(?:,|\))", re.IGNORECASE)

def col_to_idx(col: str) -> int:
    idx = 0
    for ch in col:
        idx = idx * 26 + (ord(ch) - 64)
    return idx

def idx_to_col(idx: int) -> str:
    chars = []
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        chars.append(chr(65 + rem))
    return "".join(reversed(chars))

def extract_vlookup_col_index(formula: str) -> int | None:
    """VLOOKUP数式の第3引数（参照列インデックス）を抽出"""
    m = VLOOKUP_RE.search(formula)
    if not m:
        return None
    try:
        return int(m.group(3))
    except ValueError:
        return None

def extract_sheet_refs(formula: str) -> list[str]:
    """数式に含まれる別シート参照（例: Sheet2!B10）を正規化して抽出"""
    refs = []
    for q_sheet, u_sheet, col, row in SHEET_CELL_RE.findall(formula):
        sheet_name = q_sheet or u_sheet
        refs.append(f"{sheet_name}!{col}{row}")
    return refs

def expand_refs(formula: str) -> tuple[list[str], list[tuple[str, str]]]:
    """数式内の単一セルと範囲を展開し、全依存セルと範囲ペアを返す"""
    deps = []
    ranges = []
    for start_cell, end_cell in RANGE_TOKEN_RE.findall(formula):
        if not end_cell:
            deps.append(start_cell)
        else:
            ranges.append((start_cell, end_cell))
            m1, m2 = CELL_RE.match(start_cell), CELL_RE.match(end_cell)
            if m1 and m2:
                c1, r1 = col_to_idx(m1.group(1)), int(m1.group(2))
                c2, r2 = col_to_idx(m2.group(1)), int(m2.group(2))
                for c in range(min(c1, c2), max(c1, c2) + 1):
                    col_s = idx_to_col(c)
                    for r in range(min(r1, r2), max(r1, r2) + 1):
                        deps.append(f"{col_s}{r}")
    return deps, ranges

def extract_graph_skeleton(sheet: dict, merged_spans: list[str] | None = None) -> dict:
    """
    機密値を完全消去し、骨格グラフ（ノード＋結合スパンメタデータ）を抽出。
    merged_spans: 例 ["A1:C1", "F2:F5"] のように結合されている骨格範囲のリスト
    """
    nodes = {}
    for cell, val in sheet.items():
        if isinstance(val, str) and val.startswith("="):
            m = re.match(r"^=([A-Z0-9_]+)\(", val.strip(), re.IGNORECASE)
            func = m.group(1).upper() if m else "ARITH"
            strict_math = (func in {"ARITH", "VLOOKUP", "INDEX", "MATCH"}) or any(
                op in val for op in ["+", "-", "*", "/"]
            )
            deps, ranges = expand_refs(val)
            vlookup_col = extract_vlookup_col_index(val) if func == "VLOOKUP" else None
            sheet_refs = extract_sheet_refs(val)
            nodes[cell] = {
                "kind": "FORMULA",
                "func": func,
                "strict_math": strict_math,
                "deps": deps,
                "ranges": ranges,
                "vlookup_col": vlookup_col,
                "sheet_refs": sheet_refs,
            }
        elif isinstance(val, (int, float)):
            nodes[cell] = {"kind": "NUMBER", "deps": [], "ranges": [], "vlookup_col": None, "sheet_refs": []}
        elif isinstance(val, str):
            nodes[cell] = {"kind": "TEXT", "deps": [], "ranges": [], "vlookup_col": None, "sheet_refs": []}
        else:
            nodes[cell] = {"kind": "EMPTY", "deps": [], "ranges": [], "vlookup_col": None, "sheet_refs": []}

    if merged_spans is not None:
        nodes["__SKELETON_META__"] = {
            "kind": "META",
            "merged_spans": sorted(set(merged_spans)),
            "deps": [],
            "ranges": [],
            "vlookup_col": None,
            "sheet_refs": [],
        }
    return nodes

