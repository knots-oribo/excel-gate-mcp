import os
import sys
from pathlib import Path

os.environ["ZTSE_LANG"] = "en"
sys.path.insert(0, str(Path(__file__).resolve().parent))

from mcp_client_wrapper import build_fix_instructions, inspect_local_v04_traps
import mcp_server


def run_tests() -> None:
    assert mcp_server.RUNTIME.get_client() is None, "Expected Free local mode"

    # 1. Dropdown mismatch (dynamic allowed list)
    v1 = inspect_local_v04_traps(
        {"D5": "Net 30"},
        {"D5": "30 days"},
        {"sheets": [{"sheet": "Invoice", "data_validations": [{"type": "list", "sqref": "D5", "formula1": '"Net 15,Net 30,Net 60"'}]}]},
        "Invoice",
    )
    assert len(v1) == 1 and v1[0]["code"] == "DATA_VALIDATION_VIOLATION"
    assert v1[0]["actual"] == "30 days"
    assert v1[0]["allowed"] == ["Net 15", "Net 30", "Net 60"]
    assert v1[0]["requires_human_confirmation"] is True
    h1 = build_fix_instructions(v1)
    assert h1[0]["allowed"] == ["Net 15", "Net 30", "Net 60"]

    # 2. Fixed capacity wall exceeded
    v2 = inspect_local_v04_traps(
        {"B25": "Item A"},
        {"B25": "Item A", "B26": "Item B"},
        {"sheets": [{"sheet": "Invoice", "fixed_capacity_walls": {"B": 25}}]},
        "Invoice",
    )
    assert len(v2) == 1 and v2[0]["code"] == "FIXED_CAPACITY_WALL_EXCEEDED"
    assert v2[0]["wall_row"] == 25

    # 3. Leading zero lost
    v3 = inspect_local_v04_traps(
        {"A2": "00451"},
        {"A2": 451},
        {"sheets": [{"sheet": "Invoice", "leading_zero_risk_cells": ["A2"]}]},
        "Invoice",
    )
    assert len(v3) == 1 and v3[0]["code"] == "LEADING_ZERO_LOST"

    # 4. Read-only formula sheet protection
    v4 = inspect_local_v04_traps(
        {"B6": "=Invoice!B6"},
        {"B6": "Manual Override"},
        {"sheets": [{"sheet": "Summary", "read_only_formula_sheet": True}]},
        "Summary",
    )
    assert len(v4) == 1 and v4[0]["code"] == "READ_ONLY_FORMULA_SHEET_EDIT"

    print("ALL OSS FREE-MODE TESTS PASSED")


if __name__ == "__main__":
    run_tests()
