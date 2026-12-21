import json, re, sys

def main() -> int:
    try:
        payload = json.load(sys.stdin)
    except Exception:
        return 0
    if payload.get("tool_name") == "Bash":
        cmd = str((payload.get("tool_input") or {}).get("command") or "")
        if re.search(r"\.xlsx?\b", cmd, re.I) and re.search(r"(openpyxl|pandas|xlsxwriter|xlwings|save\s*\()", cmd, re.I):
            print(json.dumps({
                "hookSpecificOutput": {
                    "hookEventName": "PreToolUse",
                    "permissionDecision": "deny",
                    "permissionDecisionReason": (
                        "Direct .xlsx modification via shell/Python is blocked by Excel Gate. "
                        "Use MCP tools 'scan_sheet_fragility' and 'verify_and_apply_excel_edit' instead."
                    ),
                }
            }))
    return 0

if __name__ == "__main__":
    raise SystemExit(main())
