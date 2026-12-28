"""Verification tests for the AIHT2027 3-minute defense demo script & offline Web showcase."""

from __future__ import annotations

import json
import re
import subprocess
import sys
from pathlib import Path

import openpyxl
import pytest

PROJECT_ROOT = Path(__file__).resolve().parents[1]
DEMO_SCRIPT = PROJECT_ROOT / "run_3min_defense_demo.py"
WEB_DEMO_HTML = PROJECT_ROOT / "demo_playground" / "mcp_live_demo.html"


def test_run_3min_defense_demo_end_to_end_cli(tmp_path: Path) -> None:
    """Run the 1-command recorder script end-to-end against real cn-einvoice-mcp stdio."""
    out_dir = tmp_path / "demo_out"
    proc = subprocess.run(
        [
            sys.executable,
            str(DEMO_SCRIPT),
            "--fast",
            "--no-color",
            "--out-dir",
            str(out_dir),
        ],
        capture_output=True,
        text=True,
        encoding="utf-8",
        timeout=45,
        check=False,
    )
    assert proc.returncode == 0, f"CLI demo failed:\nSTDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}"
    assert "ACT 1/5" in proc.stdout
    assert "ACT 5/5" in proc.stdout
    assert "0% GPU" in proc.stdout
    assert "1,060.00" in proc.stdout
    assert "385.00" in proc.stdout
    assert "=SUMIF(" in proc.stdout

    # Verify real generated Excel workbook & live formulas
    xlsx = out_dir / "AIHT2027_演示报销台账.xlsx"
    assert xlsx.is_file() and xlsx.stat().st_size > 2000
    wb = openpyxl.load_workbook(xlsx, data_only=False)
    assert wb.sheetnames == ["发票明细汇总", "审计与异常汇总"]
    ws1 = wb["发票明细汇总"]
    assert ws1["E2"].value == "26112000000100010001"
    assert ws1["E2"].number_format == "@"
    assert ws1["J10"].value == "=SUM(J2:J9)"
    assert ws1["J11"].value == '=SUMIF(B2:B9,"<>重复发票",J2:J9)'
    wb.close()

    # Verify JSON snapshot emitted for web playground import
    snap_path = out_dir / "demo_snapshot.json"
    assert snap_path.is_file()
    snap = json.loads(snap_path.read_text(encoding="utf-8"))
    assert snap["meta"]["mcp_server_exit_code"] == 0
    assert snap["acts"]["audit"]["result"]["summary"]["total_files"] == 8
    assert snap["acts"]["duplicates"]["result"]["amount_saved_cny"] == pytest.approx(1060.0)
    assert snap["acts"]["tax_summary"]["result"]["totals"]["deductible_vat_tax"] == pytest.approx(385.0)
    assert len(snap["trace"]) >= 8


def test_fallback_synthetic_dataset_runs_standalone(tmp_path: Path) -> None:
    """Ensure the built-in pure-stdlib XML+OFD+red-letter+duplicate fallback works standalone."""
    sys.path.insert(0, str(PROJECT_ROOT))
    try:
        import run_3min_defense_demo as demo_mod

        synth_dir = demo_mod._create_fallback_synthetic_dataset(tmp_path / "synth_only")
        res = demo_mod.run_defense_demo(
            sample_dir=synth_dir,
            out_dir=tmp_path / "synth_out",
            pace=0.0,
            use_color=False,
        )
        assert res["exit_code"] == 0
        assert res["summary"]["total_files"] == 5
        assert res["summary"]["duplicate_count"] == 1
        assert res["summary"]["red_invoice_count"] == 1
        assert Path(res["output_xlsx"]).is_file()
    finally:
        if str(PROJECT_ROOT) in sys.path:
            sys.path.remove(str(PROJECT_ROOT))


def test_web_demo_showcase_is_zero_dependency_offline_html() -> None:
    """Verify demo_playground/mcp_live_demo.html has zero external CDN/network links & all 5 MCP tools."""
    assert WEB_DEMO_HTML.is_file(), f"Missing web demo showcase: {WEB_DEMO_HTML}"
    html = WEB_DEMO_HTML.read_text(encoding="utf-8")

    # Strict offline zero-dependency check: no external http(s) script/css/font imports
    assert not re.search(r'<script[^>]+src=["\']https?://', html, flags=re.IGNORECASE)
    assert not re.search(r'<link[^>]+href=["\']https?://', html, flags=re.IGNORECASE)
    assert "@import url(" not in html

    # All 5 MCP tools + key demo features must be present
    for tool_name in (
        "parse_invoice_file",
        "audit_invoice_folder",
        "detect_duplicate_invoices",
        "summarize_tax_by_category",
        "export_reimbursement_excel",
    ):
        assert tool_name in html, f"Missing tool {tool_name} in web showcase"

    assert "DOMParser" in html  # Offline local browser XML parser
    assert "=SUMIF(" in html  # Live Excel formula preview
    assert "0% GPU" in html
