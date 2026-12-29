#!/usr/bin/env python3
"""
Zero-Trust Excel Escrow MCP Server (v0.4)
外部MCP SDK不要（標準ライブラリのみで MCP JSON-RPC 2.0 over stdio 完全準拠）
Claude Desktop / Cursor / Cline 等から直接呼び出し可能。
"""
import os
import re
import subprocess
import sys
import json
from copy import deepcopy
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

WORKSPACE_DIR = Path(__file__).resolve().parent
if str(WORKSPACE_DIR) not in sys.path:
    sys.path.insert(0, str(WORKSPACE_DIR))

# wasm_venv から起動した場合でも Ubuntu システム側の openpyxl を参照できるようにフォールバック追加
def _ensure_openpyxl():
    try:
        import openpyxl  # noqa: F401
        return openpyxl
    except ImportError:
        for extra in (
            "/usr/lib/python3/dist-packages",
            "/usr/local/lib/python3.12/dist-packages",
            os.path.expanduser("~/.local/lib/python3.12/site-packages"),
        ):
            if os.path.isdir(extra) and extra not in sys.path:
                sys.path.append(extra)
        import openpyxl  # noqa: F401
        return openpyxl


from mcp_client_wrapper import McpSheetEscrowClient

_WIN_DRIVE_RE = re.compile(r"^([A-Za-z]):[\\/](.*)$")


def resolve_excel_path(raw_path: str) -> Path:
    """Windowsパス（E:/...）とWSLパス（/mnt/e/...）・相対パスのすべてを自動解決する"""
    s = raw_path.strip().strip('"').strip("'")
    m = _WIN_DRIVE_RE.match(s)
    if m and os.name != "nt":
        drive = m.group(1).lower()
        rest = m.group(2).replace("\\", "/")
        candidate = Path(f"/mnt/{drive}/{rest}")
        if candidate.exists() or candidate.parent.exists():
            return candidate
    p = Path(s)
    if not p.is_absolute():
        p = WORKSPACE_DIR / p
    return p


def run_tier1_scan(excel_path: Path) -> Dict[str, Any]:
    """scan_sheet_fragility.py を呼び出して Tier 1 無料診断レポート（JSON）を取得する"""
    scanner = WORKSPACE_DIR / "scan_sheet_fragility.py"
    if not scanner.exists():
        raise FileNotFoundError(f"scan_sheet_fragility.py が見つかりません: {scanner}")

    env = os.environ.copy()
    extra_paths = [
        str(WORKSPACE_DIR),
        "/usr/lib/python3/dist-packages",
        os.path.expanduser("~/.local/lib/python3.12/site-packages"),
    ]
    existing_py_path = env.get("PYTHONPATH", "")
    env["PYTHONPATH"] = ":".join([p for p in extra_paths if os.path.isdir(p)] + ([existing_py_path] if existing_py_path else []))

    proc = subprocess.run(
        [sys.executable, str(scanner), str(excel_path)],
        capture_output=True,
        text=True,
        env=env,
        check=False,
    )
    if proc.returncode != 0:
        # フォールバック: システム python3 でも試行
        proc2 = subprocess.run(
            ["/usr/bin/python3", str(scanner), str(excel_path)],
            capture_output=True,
            text=True,
            check=False,
        )
        if proc2.returncode == 0:
            return json.loads(proc2.stdout)
        raise RuntimeError(f"Tier 1 スキャン失敗: {proc.stderr.strip() or proc2.stderr.strip()}")
    return json.loads(proc.stdout)


def load_sheet_as_dict(wb: Any, sheet_name: str) -> Tuple[Dict[str, Any], List[str]]:
    """openpyxl ワークシートを検品エンジン用の座標辞書と結合セル一覧へ変換する"""
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"シート '{sheet_name}' が存在しません。利用可能シート: {wb.sheetnames}")
    ws = wb[sheet_name]
    sheet_dict: Dict[str, Any] = {}
    for row in ws.iter_rows(values_only=False):
        for cell in row:
            if cell.value is not None:
                # 先頭ゼロ文字列や数式("=...")・数値型をそのまま保持
                if cell.data_type == "s" and not isinstance(cell.value, str):
                    sheet_dict[cell.coordinate] = str(cell.value)
                else:
                    sheet_dict[cell.coordinate] = cell.value
    merged_spans = [str(rng) for rng in ws.merged_cells.ranges]
    return sheet_dict, merged_spans


class LazyEscrowRuntime:
    """Initialize remote Pro/WASM gate if configured; otherwise fall back to local-only OSS guard."""
    def __init__(self) -> None:
        self._client: Optional[McpSheetEscrowClient] = None

    def get_client(self) -> Optional[McpSheetEscrowClient]:
        if self._client is not None:
            return self._client
        worker_url = os.environ.get("ZTSE_WORKER_URL", "").strip() or None
        api_key = os.environ.get("ZTSE_API_KEY", "").strip()
        if worker_url and api_key:
            self._client = McpSheetEscrowClient(api_key=api_key, worker_url=worker_url)
            return self._client
        try:
            from gate_server import GateServer
            gate = GateServer()
            self._client = McpSheetEscrowClient(api_key=api_key or "local_dev", gate=gate)
            return self._client
        except ImportError:
            return None

RUNTIME = LazyEscrowRuntime()

TOOLS_MANIFEST: List[Dict[str, Any]] = [
    {
        "name": "scan_sheet_fragility",
        "description": "[Required Pre-Edit Safety Scan - Free / Tier 1] Run before editing any Excel workbook (.xlsx / .xlsm). Returns a JSON report of read-only formula sheets, fixed row capacity walls (e.g., row 25 limits), data validations (dropdowns, integers, decimals, dates), leading-zero risk cells, and merged cell spans.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "file_path": {
                    "type": "string",
                    "description": "Path to the target Excel file (WSL/Linux or Windows path)."
                }
            },
            "required": [
                "file_path"
            ]
        }
    },
    {
        "name": "verify_and_apply_excel_edit",
        "description": "[Zero-Trust Excel Safe Edit Gate] Validates proposed cell edits against deterministic local guards (formula protection, row capacity walls, dropdown strict match, leading-zero preservation, read-only sheets) and optional Pro WASM graph verification before saving. Rolls back on any violation and returns fix_instructions.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "file_path": {
                    "type": "string",
                    "description": "Source Excel file path."
                },
                "sheet_name": {
                    "type": "string",
                    "description": "Target worksheet name (e.g., 'Invoice')."
                },
                "edits": {
                    "type": "object",
                    "description": "Cell-to-value map (e.g., {'B6': 'Support', 'F6': 'Net 30'}).",
                    "additionalProperties": True
                },
                "allowed_cells": {
                    "type": "array",
                    "items": {
                        "type": "string"
                    },
                    "description": "Optional editable cell whitelist."
                },
                "output_path": {
                    "type": "string",
                    "description": "Optional output path (defaults to '<stem>_verified<ext>', preserving .xlsx or .xlsm)."
                }
            },
            "required": [
                "file_path",
                "sheet_name",
                "edits"
            ]
        }
    }
]


def handle_tool_call(name: str, arguments: Dict[str, Any]) -> Dict[str, Any]:
    if name == "scan_sheet_fragility":
        excel_path = resolve_excel_path(str(arguments["file_path"]))
        if not excel_path.exists():
            return {
                "isError": True,
                "content": [{"type": "text", "text": f"ファイルが見つかりません: {excel_path}"}],
            }
        report = run_tier1_scan(excel_path)
        return {
            "isError": False,
            "content": [{"type": "text", "text": json.dumps(report, ensure_ascii=False, indent=2)}],
        }

    if name == "verify_and_apply_excel_edit":
        openpyxl = _ensure_openpyxl()
        excel_path = resolve_excel_path(str(arguments["file_path"]))
        if not excel_path.exists():
            return {
                "isError": True,
                "content": [{"type": "text", "text": f"ファイルが見つかりません: {excel_path}"}],
            }

        sheet_name = str(arguments["sheet_name"])
        edits: Dict[str, Any] = dict(arguments.get("edits") or {})
        allowed_raw = arguments.get("allowed_cells")
        allowed_cells = set(allowed_raw) if allowed_raw is not None else set(edits.keys())

        # 1. Tier 1 レポートを自動取得して実務トラップ検品に連携
        tier1_report = run_tier1_scan(excel_path)

        # 2. 数式を保持したまま（data_only=False）シート構造を読み込む
        src_ext = excel_path.suffix.lower()
        wb = openpyxl.load_workbook(excel_path, data_only=False, keep_vba=(src_ext == ".xlsm"))
        current_sheet, merged_spans = load_sheet_as_dict(wb, sheet_name)
        proposed_sheet = deepcopy(current_sheet)
        for coord, val in edits.items():
            proposed_sheet[coord] = val

        # 3. ゼロトラスト検品ゲート（ローカルv0.4トラップ ＋ WASMコア）を実行
        client = RUNTIME.get_client()
        if client is not None:
            verdict = client.validate_and_apply_sheet_edit(
                current_sheet=current_sheet,
                proposed_sheet=proposed_sheet,
                allowed_cells=allowed_cells,
                merged_spans_before=merged_spans,
                merged_spans_after=merged_spans,
                tier1_report=tier1_report,
                sheet_name=sheet_name,
            )
        else:
            from mcp_client_wrapper import build_fix_instructions, inspect_local_v04_traps
            lang = os.environ.get("ZTSE_LANG", "en")
            local_violations = inspect_local_v04_traps(
                current_sheet=current_sheet,
                proposed_sheet=proposed_sheet,
                tier1_report=tier1_report,
                sheet_name=sheet_name,
                lang=lang,
            )
            formula_overwrites = []
            for coord, val in edits.items():
                old_val = current_sheet.get(coord)
                if isinstance(old_val, str) and old_val.startswith("=") and not (isinstance(val, str) and val.startswith("=")):
                    formula_overwrites.append({
                        "code": "SILENT_FORMULA_OVERWRITE",
                        "target": coord,
                        "actual": val,
                        "suggested_action": "RESTORE_FORMULA",
                        "requires_human_confirmation": False,
                        "detail": f"Formula in {coord} would be overwritten.",
                    })
            all_v = local_violations + formula_overwrites
            if all_v:
                verdict = {
                    "applied": False,
                    "rolled_back": True,
                    "stage": "OSS_LOCAL_GUARD",
                    "credit_consumed": False,
                    "receipt": None,
                    "usage": None,
                    "violations": all_v,
                    "fix_instructions": build_fix_instructions(all_v, lang=lang),
                }
            else:
                verdict = {
                    "applied": True,
                    "rolled_back": False,
                    "stage": "OSS_LOCAL_GUARD",
                    "credit_consumed": False,
                    "receipt": None,
                    "usage": {"mode": "free_local"},
                    "fix_instructions": [],
                }

        # 検品結果から巨大な sheet 全セル辞書を除いたクリーンなレスポンスを作る
        summary_out = {k: v for k, v in verdict.items() if k != "sheet"}
        summary_out["target_file"] = str(excel_path)
        summary_out["sheet_name"] = sheet_name
        summary_out["edited_cells"] = list(edits.keys())

        if verdict.get("applied"):
            raw_out = arguments.get("output_path")
            src_ext = excel_path.suffix.lower()
            if raw_out:
                out_path = resolve_excel_path(str(raw_out))
                out_ext = out_path.suffix.lower()
                if src_ext in (".xlsx", ".xlsm") and out_ext != src_ext:
                    raise ValueError(
                        f"Output extension ({out_ext}) must match source extension ({src_ext}) to avoid corrupting the workbook."
                    )
            else:
                out_ext = src_ext if src_ext in (".xlsx", ".xlsm") else ".xlsx"
                out_path = excel_path.with_name(f"{excel_path.stem}_verified{out_ext}")

            ws = wb[sheet_name]
            for coord, val in edits.items():
                ws[coord].value = val
                # 先頭ゼロ文字列はExcel上で文字列書式('@')を明示維持
                if isinstance(val, str) and len(val) >= 2 and val.startswith("0") and not val.startswith("0."):
                    ws[coord].number_format = "@"
            wb.save(out_path)
            summary_out["saved_to"] = str(out_path)

        return {
            "isError": not bool(verdict.get("applied")),
            "content": [{"type": "text", "text": json.dumps(summary_out, ensure_ascii=False, indent=2)}],
        }

    return {
        "isError": True,
        "content": [{"type": "text", "text": f"未知のツール名です: {name}"}],
    }


def _read_rpc_message() -> Optional[Dict[str, Any]]:
    """MCP標準の改行区切りJSON-RPCとContent-Lengthヘッダ方式の両方を自動判別して読み取る"""
    while True:
        line = sys.stdin.buffer.readline()
        if not line:
            return None
        stripped = line.strip()
        if not stripped:
            continue
        if stripped.lower().startswith(b"content-length:"):
            length = int(stripped.split(b":", 1)[1].strip())
            # 空行までヘッダを読み飛ばす
            while True:
                hline = sys.stdin.buffer.readline()
                if not hline or hline in (b"\r\n", b"\n"):
                    break
            body = sys.stdin.buffer.read(length)
            return json.loads(body.decode("utf-8"))
        return json.loads(stripped.decode("utf-8"))


def _write_rpc_message(msg: Dict[str, Any]) -> None:
    raw = json.dumps(msg, ensure_ascii=False, separators=(",", ":"))
    sys.stdout.write(raw + "\n")
    sys.stdout.flush()


def serve_stdio() -> None:
    while True:
        req = _read_rpc_message()
        if req is None:
            break

        method = req.get("method", "")
        msg_id = req.get("id")
        params = req.get("params") or {}

        # Notification（id無し）はレスポンス不要
        if msg_id is None:
            continue

        try:
            if method == "initialize":
                client_proto = params.get("protocolVersion") or "2024-11-05"
                result = {
                    "protocolVersion": client_proto,
                    "capabilities": {"tools": {}},
                    "serverInfo": {
                        "name": "ztse-zero-trust-excel",
                        "version": "0.4.1",
                    },
                }
                _write_rpc_message({"jsonrpc": "2.0", "id": msg_id, "result": result})

            elif method == "ping":
                _write_rpc_message({"jsonrpc": "2.0", "id": msg_id, "result": {}})

            elif method == "tools/list":
                _write_rpc_message({"jsonrpc": "2.0", "id": msg_id, "result": {"tools": TOOLS_MANIFEST}})

            elif method == "tools/call":
                tool_name = str(params.get("name") or "")
                tool_args = dict(params.get("arguments") or {})
                call_res = handle_tool_call(tool_name, tool_args)
                _write_rpc_message({"jsonrpc": "2.0", "id": msg_id, "result": call_res})

            else:
                _write_rpc_message({
                    "jsonrpc": "2.0",
                    "id": msg_id,
                    "error": {"code": -32601, "message": f"Method not found: {method}"},
                })
        except Exception as exc:
            _write_rpc_message({
                "jsonrpc": "2.0",
                "id": msg_id,
                "error": {"code": -32000, "message": str(exc)},
            })


if __name__ == "__main__":
    serve_stdio()
