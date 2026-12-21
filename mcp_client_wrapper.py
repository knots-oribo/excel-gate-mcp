import datetime
import json
import re
import urllib.error
import urllib.request
from copy import deepcopy
from typing import Any, Dict, List, Optional, Set, Tuple

from deep_graph_engine import col_to_idx, extract_graph_skeleton, idx_to_col
try:
    from gate_server import GateServer
except ImportError:
    GateServer = Any  # リモート(Cloudflare Workers)専用環境では wasmtime 不要

_COORD_RE = re.compile(r"^(?:'[^']+'!|[A-Za-z0-9_]+!)?\$?([A-Z]+)\$?([0-9]+)$")
_DATE_STR_RE = re.compile(r"^\d{4}[-/]\d{1,2}[-/]\d{1,2}$")
_LEADING_ZERO_CODE_RE = re.compile(r"^0[0-9\-]+$")


def _split_coord(cell_ref: str) -> Optional[Tuple[str, int]]:
    m = _COORD_RE.match(cell_ref.strip())
    if not m:
        return None
    return m.group(1), int(m.group(2))


def expand_sqref(sqref: str) -> Set[str]:
    """Excelのsqref文字列（例: 'F6 F7:F25 AY41:BF44'）を個別セル座標集合へ展開する"""
    cells: Set[str] = set()
    if not sqref:
        return cells
    for token in sqref.replace(",", " ").split():
        if ":" not in token:
            parsed = _split_coord(token)
            if parsed:
                cells.add(f"{parsed[0]}{parsed[1]}")
        else:
            left, right = token.split(":", 1)
            p1, p2 = _split_coord(left), _split_coord(right)
            if p1 and p2:
                c1, r1 = col_to_idx(p1[0]), p1[1]
                c2, r2 = col_to_idx(p2[0]), p2[1]
                for c in range(min(c1, c2), max(c1, c2) + 1):
                    col_s = idx_to_col(c)
                    for r in range(min(r1, r2), max(r1, r2) + 1):
                        cells.add(f"{col_s}{r}")
    return cells


def _resolve_sheet_meta(
    tier1_report: Optional[Dict[str, Any]],
    sheet_name: Optional[str] = None,
) -> Tuple[Dict[str, Any], bool]:
    """tier1_report全体または単一シート辞書から対象シートの診断メタデータを取得する"""
    if not tier1_report:
        return {}, False

    read_only_names = set(tier1_report.get("read_only_formula_sheets") or [])
    if "sheets" in tier1_report and isinstance(tier1_report["sheets"], list):
        sheets = tier1_report["sheets"]
        if sheet_name:
            for s in sheets:
                if s.get("sheet") == sheet_name:
                    is_ro = bool(s.get("read_only_formula_sheet")) or (sheet_name in read_only_names)
                    return s, is_ro
            return {}, (sheet_name in read_only_names)
        if len(sheets) == 1:
            s = sheets[0]
            is_ro = bool(s.get("read_only_formula_sheet")) or (s.get("sheet") in read_only_names)
            return s, is_ro
        return {}, False

    # 単一シート辞書が直接渡された場合
    is_ro = bool(tier1_report.get("read_only_formula_sheet")) or (
        bool(sheet_name) and sheet_name in read_only_names
    )
    return tier1_report, is_ro


import os


def _is_en_lang(lang: Optional[str] = None) -> bool:
    target = (lang or os.environ.get("ZTSE_LANG", "ja")).strip().lower()
    return target.startswith("en")


def inspect_local_v04_traps(
    current_sheet: Dict[str, Any],
    proposed_sheet: Dict[str, Any],
    tier1_report: Optional[Dict[str, Any]] = None,
    sheet_name: Optional[str] = None,
    lang: Optional[str] = None,
) -> List[Dict[str, Any]]:
    """
    ローカル第1関門（生データを外部へ出さずに実務トラップ＋数式専用シート保護を検査）
    1. READ_ONLY_FORMULA_SHEET_EDIT : 数式専用シート（見積書・請求書・集計表など）の直接改変
    2. FIXED_CAPACITY_WALL_EXCEEDED : 固定枠上限（例: 25行目の壁）を超える行への書き込み
    3. DATA_VALIDATION_VIOLATION    : プルダウン選択肢・整数・小数・日付などの入力規則違反
    4. LEADING_ZERO_LOST            : 先頭ゼロを持つコード・番号の数値化によるゼロ消失
    5. ORPHANED_AUTOFILTER_RISK     : 既存のオートフィルタ終端を超える追記
    """
    is_en = _is_en_lang(lang)
    violations: List[Dict[str, Any]] = []
    all_keys = sorted(set(current_sheet.keys()) | set(proposed_sheet.keys()))
    changed_cells = [k for k in all_keys if current_sheet.get(k) != proposed_sheet.get(k)]
    if not changed_cells:
        return violations

    sheet_meta, is_read_only_sheet = _resolve_sheet_meta(tier1_report, sheet_name)

    # 0. 数式専用シートの保護
    if is_read_only_sheet:
        for cell in changed_cells:
            target_label = f"{sheet_name}!{cell}" if sheet_name else cell
            violations.append({
                "code": "READ_ONLY_FORMULA_SHEET_EDIT",
                "target": target_label,
                "actual": proposed_sheet.get(cell),
                "suggested_action": "EDIT_INPUT_SHEET_INSTEAD",
                "requires_human_confirmation": False,
                "detail": (
                    f"Sheet '{sheet_name or target_label}' is a read-only formula sheet."
                    if is_en
                    else f"シート '{sheet_name or target_label}' は数式専用シートのため直接編集できません"
                ),
            })
        return violations

    walls: Dict[str, int] = {
        str(k): int(v) for k, v in (sheet_meta.get("fixed_capacity_walls") or {}).items()
    }
    risk_zero_cells: Set[str] = set(sheet_meta.get("leading_zero_risk_cells") or [])

    # 入力規則のセルマップ展開
    dv_rules: List[Tuple[Set[str], Dict[str, Any]]] = []
    for dv in sheet_meta.get("data_validations") or []:
        sqref_cells = expand_sqref(str(dv.get("sqref") or ""))
        if sqref_cells:
            dv_rules.append((sqref_cells, dv))

    # オートフィルタ終端行の取得（設定されている場合）
    autofilter_max_row: Optional[int] = None
    orphaned_af = sheet_meta.get("orphaned_autofilter")
    if isinstance(orphaned_af, dict) and "filter_end_row" in orphaned_af:
        autofilter_max_row = int(orphaned_af["filter_end_row"])
    elif isinstance(orphaned_af, str) and ":" in orphaned_af:
        end_part = _split_coord(orphaned_af.split(":", 1)[1])
        if end_part:
            autofilter_max_row = end_part[1]

    autofilter_flagged = False

    for cell in changed_cells:
        old_val = current_sheet.get(cell)
        new_val = proposed_sheet.get(cell)
        parsed = _split_coord(cell)
        norm_cell = f"{parsed[0]}{parsed[1]}" if parsed else cell

        # 値クリア（None / 空文字）の場合は追加書き込みトラップの対象外
        if new_val is None or new_val == "":
            continue

        # 1. 固定枠はみ出し検知（FIXED_CAPACITY_WALL_EXCEEDED）
        if parsed:
            col_s, row_i = parsed
            if col_s in walls and row_i > walls[col_s]:
                violations.append({
                    "code": "FIXED_CAPACITY_WALL_EXCEEDED",
                    "target": norm_cell,
                    "actual_row": row_i,
                    "wall_row": walls[col_s],
                    "suggested_action": "STAY_WITHIN_ROW_LIMIT_OR_EXPAND_FORMULA",
                    "requires_human_confirmation": True,
                    "detail": (
                        f"Row {row_i} exceeds fixed formula capacity wall (max row {walls[col_s]}) in column {col_s}."
                        if is_en
                        else f"列 {col_s} の固定参照上限（{walls[col_s]}行目）を超える {row_i}行目への書き込みです"
                    ),
                })

            if autofilter_max_row is not None and row_i > autofilter_max_row and not autofilter_flagged:
                af_target = sheet_name or sheet_meta.get("sheet") or norm_cell
                violations.append({
                    "code": "ORPHANED_AUTOFILTER_RISK",
                    "target": af_target,
                    "actual_row": row_i,
                    "autofilter_max_row": autofilter_max_row,
                    "suggested_action": "EXPAND_AUTOFILTER_RANGE",
                    "requires_human_confirmation": False,
                    "detail": (
                        f"Row {row_i} exceeds AutoFilter end row ({autofilter_max_row})."
                        if is_en
                        else f"オートフィルタ終端（{autofilter_max_row}行目）を超える {row_i}行目への追記です"
                    ),
                })
                autofilter_flagged = True

        # 2. 先頭ゼロ消失検知（LEADING_ZERO_LOST）
        is_numeric_new = isinstance(new_val, (int, float)) and not isinstance(new_val, bool)
        old_had_leading_zero = (
            isinstance(old_val, str)
            and len(old_val) >= 2
            and bool(_LEADING_ZERO_CODE_RE.match(old_val))
        )
        leading_zero_lost = False
        if norm_cell in risk_zero_cells and is_numeric_new:
            leading_zero_lost = True
        elif old_had_leading_zero:
            if is_numeric_new:
                leading_zero_lost = True
            elif (
                isinstance(new_val, str)
                and new_val.isdigit()
                and not new_val.startswith("0")
                and old_val.lstrip("0") == new_val
            ):
                leading_zero_lost = True

        if leading_zero_lost:
            violations.append({
                "code": "LEADING_ZERO_LOST",
                "target": norm_cell,
                "actual": new_val,
                "expected_type": "zero_padded_string",
                "suggested_action": "PASS_AS_ZERO_PADDED_STRING",
                "requires_human_confirmation": False,
                "detail": (
                    f"Leading zero in {norm_cell} would be lost by value '{new_val}'. Pass as a zero-padded string."
                    if is_en
                    else f"セル {norm_cell} で '{new_val}' の指定により先頭ゼロが消失します"
                ),
            })

        # 数式文字列（=始まり）の場合は入力規則の静的値チェックをスキップ
        if isinstance(new_val, str) and new_val.startswith("="):
            continue

        # 3. 入力規則ズレ検知（DATA_VALIDATION_VIOLATION）
        for sqref_cells, dv in dv_rules:
            if norm_cell not in sqref_cells:
                continue
            dv_type = str(dv.get("type") or "").strip()
            f1 = str(dv.get("formula1") or "").strip()

            if dv_type == "list":
                if len(f1) >= 2 and f1.startswith('"') and f1.endswith('"'):
                    allowed_items = [item.strip() for item in f1[1:-1].split(",")]
                    if str(new_val) not in allowed_items:
                        violations.append({
                            "code": "DATA_VALIDATION_VIOLATION",
                            "validation_type": "list",
                            "target": norm_cell,
                            "actual": new_val,
                            "allowed": allowed_items,
                            "suggested_action": "SELECT_FROM_ALLOWED",
                            "requires_human_confirmation": True,
                            "detail": (
                                f"Value '{new_val}' is not in allowed dropdown values {allowed_items}."
                                if is_en
                                else f"許容値 {allowed_items} に対し '{new_val}' が指定されました"
                            ),
                        })

            elif dv_type == "whole":
                is_int = isinstance(new_val, int) and not isinstance(new_val, bool)
                if not is_int:
                    violations.append({
                        "code": "DATA_VALIDATION_VIOLATION",
                        "validation_type": "whole",
                        "target": norm_cell,
                        "actual": new_val,
                        "expected_type": "integer",
                        "suggested_action": "CAST_TO_INTEGER",
                        "requires_human_confirmation": False,
                        "detail": (
                            f"Cell {norm_cell} requires an integer (whole), got '{new_val}' ({type(new_val).__name__})."
                            if is_en
                            else f"整数（whole）制約セルに '{new_val}' ({type(new_val).__name__}) が指定されました"
                        ),
                    })
                elif f1 in ("0", "1") and new_val < int(f1):
                    violations.append({
                        "code": "DATA_VALIDATION_VIOLATION",
                        "validation_type": "whole",
                        "target": norm_cell,
                        "actual": new_val,
                        "expected_type": "integer",
                        "min_value": int(f1),
                        "suggested_action": "INCREASE_TO_MIN_VALUE",
                        "requires_human_confirmation": False,
                        "detail": (
                            f"Cell {norm_cell} requires an integer >= {f1}, got {new_val}."
                            if is_en
                            else f"最小値 {f1} 以上の整数制約に対し {new_val} が指定されました"
                        ),
                    })

            elif dv_type == "decimal":
                if not is_numeric_new:
                    violations.append({
                        "code": "DATA_VALIDATION_VIOLATION",
                        "validation_type": "decimal",
                        "target": norm_cell,
                        "actual": new_val,
                        "expected_type": "number",
                        "suggested_action": "CAST_TO_NUMBER",
                        "requires_human_confirmation": False,
                        "detail": (
                            f"Cell {norm_cell} requires a numeric (decimal) value, got '{new_val}'."
                            if is_en
                            else f"数値（decimal）制約セルに '{new_val}' が指定されました"
                        ),
                    })
                elif f1 in ("0", "1") and float(new_val) < float(f1):
                    violations.append({
                        "code": "DATA_VALIDATION_VIOLATION",
                        "validation_type": "decimal",
                        "target": norm_cell,
                        "actual": new_val,
                        "expected_type": "number",
                        "min_value": float(f1),
                        "suggested_action": "INCREASE_TO_MIN_VALUE",
                        "requires_human_confirmation": False,
                        "detail": (
                            f"Cell {norm_cell} requires a number >= {f1}, got {new_val}."
                            if is_en
                            else f"最小値 {f1} 以上の数値制約に対し {new_val} が指定されました"
                        ),
                    })

            elif dv_type == "date":
                is_valid_date = isinstance(new_val, (datetime.date, datetime.datetime)) or (
                    isinstance(new_val, str) and bool(_DATE_STR_RE.match(new_val.strip()))
                )
                if not is_valid_date:
                    violations.append({
                        "code": "DATA_VALIDATION_VIOLATION",
                        "validation_type": "date",
                        "target": norm_cell,
                        "actual": new_val,
                        "expected_type": "YYYY-MM-DD",
                        "suggested_action": "FORMAT_AS_ISO_DATE",
                        "requires_human_confirmation": False,
                        "detail": (
                            f"Cell {norm_cell} requires a valid date (YYYY-MM-DD), got '{new_val}'."
                            if is_en
                            else f"日付（YYYY-MM-DD等）制約セルに '{new_val}' が指定されました"
                        ),
                    })

            elif dv_type == "textLength":
                if f1 == "1" and len(str(new_val)) < 1:
                    violations.append({
                        "code": "DATA_VALIDATION_VIOLATION",
                        "validation_type": "textLength",
                        "target": norm_cell,
                        "actual": new_val,
                        "min_length": 1,
                        "suggested_action": "PROVIDE_NON_EMPTY_TEXT",
                        "requires_human_confirmation": False,
                        "detail": (
                            f"Cell {norm_cell} requires a non-empty string (length >= 1)."
                            if is_en
                            else "1文字以上の文字列制約に違反しています"
                        ),
                    })

    return violations


def build_fix_instructions(
    violations: List[Dict[str, Any]],
    lang: Optional[str] = None,
) -> List[Dict[str, Any]]:
    is_en = _is_en_lang(lang)
    hints: List[Dict[str, Any]] = []
    passthrough_keys = (
        "actual",
        "allowed",
        "validation_type",
        "expected_type",
        "min_value",
        "wall_row",
        "actual_row",
        "suggested_action",
        "requires_human_confirmation",
    )

    for v in violations:
        code = v.get("code", "")
        target = v.get("target", "")
        detail = v.get("detail", "")

        if code == "SILENT_FORMULA_OVERWRITE":
            action = (
                f"Formula in cell {target} was overwritten with a literal value. Restore the original formula."
                if is_en
                else f"セル {target} の数式が値で上書きされています。元の数式を復元してください。"
            )
        elif code == "CASCADING_DOWNSTREAM_POISONING":
            radius = ", ".join(v.get("blast_radius", []))
            action = (
                f"Type change in cell {target} breaks downstream formula cells [{radius}]. Keep numeric type."
                if is_en
                else f"セル {target} の型変化により下流 [{radius}] へ影響します。数値型を維持してください。"
            )
        elif code == "ORPHANED_ROW_OUTSIDE_SUM_RANGE":
            action = (
                f"New row falls outside the aggregation formula range at {target}. Expand the formula range."
                if is_en
                else f"新規行が {target} の集計範囲外になっています。数式の参照範囲を拡張してください。"
            )
        elif code == "VLOOKUP_COL_INDEX_DRIFT":
            action = (
                f"VLOOKUP column index in cell {target} drifted. Restore the original column index."
                if is_en
                else f"セル {target} の VLOOKUP 列番号が変わっています。元の列インデックスに戻してください。"
            )
        elif code == "CROSS_SHEET_REF_SEVERED":
            action = (
                f"Cross-sheet reference in cell {target} was severed. Restore the sheet reference."
                if is_en
                else f"セル {target} の別シート参照が外れています。シート参照を復元してください。"
            )
        elif code == "MERGED_CELL_SKELETON_COLLAPSE":
            action = (
                "Merged cell structure was altered. Preserve the original merged cell spans."
                if is_en
                else "結合セル構造が変化しています。元の結合範囲を維持してください。"
            )
        elif code == "DAG_CYCLE_INJECTION":
            action = (
                f"Circular formula dependency detected near cell {target}. Remove the dependency cycle."
                if is_en
                else f"セル {target} 付近で循環参照が発生しています。依存関係のループを解消してください。"
            )
        elif code == "OUT_OF_SCOPE_GRAPH_MUTATION":
            action = (
                f"Cell {target} outside allowed edit scope was modified. Edit only target cells."
                if is_en
                else f"許可範囲外のセル {target} が変更されています。許可セルのみ編集してください。"
            )
        elif code == "READ_ONLY_FORMULA_SHEET_EDIT":
            action = (
                f"{target} is on a read-only formula/report sheet. Do not edit it directly; edit the designated input sheet instead."
                if is_en
                else f"{target} は自動集計・帳票用の数式専用シートです。直接書き換えず、入力用シート（例: 明細入力）側を編集してください。"
            )
        elif code == "FIXED_CAPACITY_WALL_EXCEEDED":
            wall = v.get("wall_row")
            if is_en:
                wall_msg = f" (max row: {wall})" if wall else ""
                action = f"Cell {target} exceeds the fixed formula reference boundary{wall_msg}. Edit within the row limit or expand the summary formula range."
            else:
                wall_msg = f"（上限: {wall}行目）" if wall else "（例: 25行目上限）"
                action = f"セル {target} が数式の固定参照範囲{wall_msg}を超えています。上限行内で編集するか、参照側の集計範囲を拡張してください。"
        elif code == "DATA_VALIDATION_VIOLATION":
            if is_en:
                extra = f" ({detail})" if detail else ""
                action = f"Value for cell {target} violates Excel data validation{extra}. Choose an exact match from 'allowed' or satisfy the type constraint."
            else:
                extra = f"（詳細: {detail}）" if detail else ""
                action = f"セル {target} の値がExcelの入力規則（プルダウン選択肢や数値・日付型制約）に違反しています{extra}。scan_sheet_fragility の data_validations に完全一致する値を指定してください。"
        elif code == "LEADING_ZERO_LOST":
            action = (
                f"Leading zero in cell {target} would be stripped by numeric conversion. Pass the value as a string (e.g., '00123')."
                if is_en
                else f"セル {target} のコード・番号の先頭ゼロが数値化により消失しています。数値ではなく文字列型（例: '00123'）として渡してください。"
            )
        elif code == "ORPHANED_AUTOFILTER_RISK":
            action = (
                f"AutoFilter range on sheet {target} stops before the newly added row. Expand the AutoFilter range."
                if is_en
                else f"シート {target} のオートフィルタ範囲がデータ最終行より手前で切れています。フィルタ範囲を拡張してください。"
            )
        else:
            action = (
                f"Integrity violation ({code}) detected at {target}. Review and revise your edit."
                if is_en
                else f"セル {target} で整合性違反（{code}）が検出されました。変更を見直してください。"
            )

        item: Dict[str, Any] = {
            "target": target,
            "code": code,
            "action": action,
        }
        for k in passthrough_keys:
            if k in v:
                item[k] = v[k]
        hints.append(item)

    return hints


def call_remote_worker(worker_url: str, api_key: str, payload: Dict[str, Any], timeout: int = 15) -> Dict[str, Any]:
    """Cloudflare Workers (/v1/verify) へ骨格JSONのみを送信する（生データは一切送らない）"""
    endpoint = worker_url.rstrip("/") + "/v1/verify"
    data = json.dumps(payload).encode("utf-8")
    req = urllib.request.Request(
        endpoint,
        data=data,
        headers={
            "Content-Type": "application/json",
            "X-API-Key": api_key,
            "User-Agent": "ZTSE-Client/0.4",
        },
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        raw = e.read().decode("utf-8", errors="replace")
        try:
            return json.loads(raw)
        except json.JSONDecodeError:
            return {"ok": False, "error": f"HTTP_{e.code}", "detail": raw}
    except Exception as e:
        return {"ok": False, "error": "NETWORK_ERROR", "detail": str(e)}


class McpSheetEscrowClient:
    def __init__(
        self,
        api_key: str,
        gate: Optional[GateServer] = None,
        worker_url: Optional[str] = None,
    ):
        self.api_key = api_key
        self.gate = gate
        self.worker_url = worker_url

    def _verify(self, payload: Dict[str, Any]) -> Dict[str, Any]:
        # worker_url が指定されていれば本番Cloudflare Workersへ送信
        if self.worker_url:
            return call_remote_worker(self.worker_url, self.api_key, payload)
        # 未指定ならローカルの GateServer で検証
        if self.gate is not None:
            return self.gate.handle_verify(self.api_key, payload)
        return {"ok": False, "error": "NO_GATE_CONFIGURED"}

    def validate_and_apply_sheet_edit(
        self,
        current_sheet: Dict[str, Any],
        proposed_sheet: Dict[str, Any],
        allowed_cells: Set[str],
        merged_spans_before: Optional[List[str]] = None,
        merged_spans_after: Optional[List[str]] = None,
        tier1_report: Optional[Dict[str, Any]] = None,
        sheet_name: Optional[str] = None,
    ) -> Dict[str, Any]:
        # 【第1関門】生データを外部へ出す前に、実務3大トラップ＋数式専用シート保護をローカル検品
        local_violations = inspect_local_v04_traps(
            current_sheet=current_sheet,
            proposed_sheet=proposed_sheet,
            tier1_report=tier1_report,
            sheet_name=sheet_name,
        )
        if local_violations:
            return {
                "applied": False,
                "rolled_back": True,
                "stage": "LOCAL_V04_TRAP_GUARD",
                "credit_consumed": False,
                "sheet": deepcopy(current_sheet),
                "receipt": None,
                "usage": None,
                "violations": local_violations,
                "fix_instructions": build_fix_instructions(local_violations),
            }

        # 【第2関門】生のセル値（社名・金額など）を骨格抽出時に完全消去し、構造情報のみWASM検品へ送る
        before_skel = extract_graph_skeleton(current_sheet, merged_spans=merged_spans_before or [])
        after_skel = extract_graph_skeleton(proposed_sheet, merged_spans=merged_spans_after or [])

        payload: Dict[str, Any] = {
            "before_skel": before_skel,
            "after_skel": after_skel,
            "allowed_cells": list(allowed_cells),
        }

        gate_resp = self._verify(payload)

        if not gate_resp.get("ok"):
            return {
                "applied": False,
                "rolled_back": True,
                "sheet": deepcopy(current_sheet),
                "gate_error": gate_resp.get("error"),
                "detail": gate_resp.get("detail"),
            }

        if gate_resp.get("passed"):
            return {
                "applied": True,
                "rolled_back": False,
                "stage": "WASM_CORE_VERIFIED",
                "sheet": deepcopy(proposed_sheet),
                "receipt": gate_resp.get("receipt"),
                "usage": gate_resp.get("usage"),
                "fix_instructions": [],
            }

        violations = gate_resp.get("violations", [])
        return {
            "applied": False,
            "rolled_back": True,
            "stage": "WASM_CORE_BLOCKED",
            "sheet": deepcopy(current_sheet),
            "receipt": gate_resp.get("receipt"),
            "usage": gate_resp.get("usage"),
            "violations": violations,
            "fix_instructions": build_fix_instructions(violations),
        }
