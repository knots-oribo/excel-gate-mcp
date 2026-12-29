# Excel Gate MCP

[![Excel Gate MCP server - quality and maintenance score on Glama](https://glama.ai/mcp/servers/knots-oribo/excel-gate-mcp/badges/score.svg)](https://glama.ai/mcp/servers/knots-oribo/excel-gate-mcp)

Deterministic pre-write safety gate for AI agents editing operational Excel workbooks (`.xlsx` / `.xlsm`).

AI agents often overwrite formulas with static values, exceed fixed template row walls, break dropdown rules, or strip leading zeros. **Excel Gate MCP** enforces a two-step scan-and-verify gate before saving, rolling back on violations and returning `fix_instructions`.

## Key Capabilities (Free OSS Core - MIT)

- **`scan_sheet_fragility`**: Detects read-only formula sheets, fixed row capacity walls, dropdown/type validations, leading-zero risk cells, and merged spans.
- **`verify_and_apply_excel_edit`**: Blocks formula overwrites, row-wall overflows, invalid dropdown values, leading-zero loss, and read-only sheet edits. Writes to `<stem>_verified<ext>` by default (preserving `.xlsx` or `.xlsm`).
- **Claude Code `PreToolUse` Hook**: Blocks direct `.xlsx` edits via shell `openpyxl` / `pandas` one-liners.

## Free (MIT) vs. Pro Pack ($12 Early-Bird / Reg. $24)

| Capability | Free OSS (MIT) | Pro Pack ($12) |
| :--- | :--- | :--- |
| Formula, row-wall, dropdown & leading-zero guards | Included | Included |
| Claude Code `PreToolUse` shell-write blocker | Included | Included |
| Batch folder scanner CLI (CSV / JSON / HTML) & CI exit codes | - | Included |
| HMAC-SHA256 signed HTML audit reports & tamper verifier | - | Included |
| Production policy templates (`strict_finance`, `team_standard`, `audit_readonly`) | - | Included |

Get **Pro Pack ($12 early-bird one-time, regularly $24)**: https://oribo.gumroad.com/l/excel-gate-pro

### Need 1-Line `uvx` Setup & Ed25519 Signed Receipts? Try BeanGate MCP

If you want a zero-setup MCP server via `uvx` with **third-party Ed25519 cryptographic audit receipts** (raw cell text and numbers stay local; only structural skeletons and truncated hashes are inspected):

- **Install / Package (MIT)**: `uvx beangate-mcp` ([PyPI](https://pypi.org/project/beangate-mcp/))
- **500 Inspection Credits ($19 one-time, no subscription)**: https://oribo.gumroad.com/l/beangate-500

```json
{
  "mcpServers": {
    "beangate": {
      "command": "uvx",
      "args": ["beangate-mcp"]
    }
  }
}
```

## Quickstart

1. Install: `python3 -m venv .venv && source .venv/bin/activate && pip install openpyxl`
2. Add to `.mcp.json`:
   `{"mcpServers":{"excel-gate":{"command":"/path/to/.venv/bin/python3","args":["/path/to/mcp_server.py"],"env":{"ZTSE_LANG":"en"}}}}`
3. Claude Code Hook: merge `hooks/claude_settings_snippet.json` into `.claude/settings.json`.
4. Self-test: `python3 test_oss_guard.py`

## Privacy, Support & License

- **Free Mode**: Runs locally with no network calls.
- **BeanGate MCP (Optional Cloud Receipt)**: Only structural cell skeletons and truncated hashes are sent to `beangate.knots-oribo.com`; raw values remain local.
- **License**: MIT (`LICENSE`) | **Contact**: `contact@knots-oribo.com`