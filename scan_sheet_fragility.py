#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import json
import re
from pathlib import Path
import openpyxl
from openpyxl.utils import range_boundaries, get_column_letter

CODE_LIKE_RE = re.compile(r"^0\d{1,}$")
BOUNDED_RANGE_RE = re.compile(
    r"(?:(?:'([^']+)'|([A-Za-z0-9_一-龥ぁ-んァ-ヶー・]+))!)?\$([A-Z]{1,3})\$([0-9]+):\$([A-Z]{1,3})\$([0-9]+)"
)

def scan_sheet_fragility(xlsx_path: str, max_sample_rows: int = 200, max_sample_cols: int = 200) -> dict:
    path = Path(xlsx_path)
    wb = openpyxl.load_workbook(path, data_only=False)
    bounded_walls = {}
    sheets_report = []
    read_only_sheets = []

    for sname in wb.sheetnames:
        ws = wb[sname]
        for row in ws.iter_rows():
            for cell in row:
                val = cell.value
                if isinstance(val, str) and val.startswith("="):
                    for m in BOUNDED_RANGE_RE.finditer(val):
                        ref_sh = m.group(1) or m.group(2) or sname
                        c1, r1, c2, r2 = m.group(3), int(m.group(4)), m.group(5), int(m.group(6))
                        if r2 > r1:
                            min_c, _, max_c, _ = range_boundaries(f"{c1}{r1}:{c2}{r2}")
                            for ci in range(min_c, max_c + 1):
                                key = (ref_sh, get_column_letter(ci))
                                bounded_walls[key] = max(bounded_walls.get(key, 0), r2)

    for sname in wb.sheetnames:
        ws = wb[sname]
        merged_ranges = [str(r) for r in ws.merged_cells.ranges]
        freeze_cell = ws.freeze_panes
        validations = [{"type": dv.type, "sqref": str(dv.sqref), "formula1": dv.formula1} for dv in ws.data_validations.dataValidation]

        autofilter_warning = None
        if ws.auto_filter and ws.auto_filter.ref:
            _, _, _, af_max_r = range_boundaries(ws.auto_filter.ref)
            if af_max_r < ws.max_row:
                autofilter_warning = {"ref": ws.auto_filter.ref, "data_max_row": ws.max_row, "orphaned_rows": ws.max_row - af_max_r}

        leading_zero_hits = []
        formula_count = 0
        non_empty_sampled = 0
        for r in range(1, min(ws.max_row, max_sample_rows) + 1):
            for c in range(1, min(ws.max_column, max_sample_cols) + 1):
                cell = ws.cell(r, c)
                val = cell.value
                if val is None:
                    continue
                non_empty_sampled += 1
                if isinstance(val, str):
                    if val.startswith("="):
                        formula_count += 1
                    elif CODE_LIKE_RE.match(val) and cell.number_format in ("General", "0", "0.00", "#,##0", "@"):
                        leading_zero_hits.append(cell.coordinate)

        formula_ratio = (formula_count / non_empty_sampled) if non_empty_sampled else 0.0
        if formula_ratio >= 0.4 and formula_count >= 10:
            read_only_sheets.append(sname)

        freeze_conflicts = []
        if freeze_cell:
            fz_col = openpyxl.utils.column_index_from_string(re.sub(r"\d+", "", str(freeze_cell)))
            fz_row = int(re.sub(r"\D+", "", str(freeze_cell)))
            for rng in ws.merged_cells.ranges:
                min_c, min_r, max_c, max_r = rng.bounds
                if (min_r < fz_row <= max_r) or (min_c < fz_col <= max_c):
                    freeze_conflicts.append(str(rng))

        # --- 追加：構造オブジェクト検知 ---
        table_count = len(ws.tables)
        chart_count = len(getattr(ws, "_charts", []))
        pivot_count = len(getattr(ws, "_pivots", []))

        sheets_report.append({
            "sheet": sname,
            "rows": ws.max_row,
            "cols": ws.max_column,
            "formula_count_sampled": formula_count,
            "formula_ratio_sampled": round(formula_ratio, 3),
            "read_only_formula_sheet": sname in read_only_sheets,
            "table_count": table_count,
            "chart_count": chart_count,
            "pivot_count": pivot_count,
            "fixed_capacity_walls": {col: max_r for (sh, col), max_r in bounded_walls.items() if sh == sname},
            "orphaned_autofilter": autofilter_warning,
            "data_validations": validations[:20],
            "leading_zero_risk_cells": leading_zero_hits[:30],
            "merged_count": len(merged_ranges),
            "freeze_panes": freeze_cell,
            "freeze_merge_conflicts": freeze_conflicts[:20],
        })

    return {"file": path.name, "read_only_formula_sheets": read_only_sheets, "sheets": sheets_report}

if __name__ == "__main__":
    import sys
    target = sys.argv[1] if len(sys.argv) > 1 else "mitsumori-seikyu-template-sample.xlsx"
    print(json.dumps(scan_sheet_fragility(target), ensure_ascii=False, indent=2))
