"""End-to-end subprocess stdio tests for the cn-einvoice-mcp JSON-RPC 2.0 server."""

from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any, Dict, Optional

import openpyxl
import pytest

PROJECT_ROOT = Path(__file__).resolve().parents[1]
SRC_DIR = PROJECT_ROOT / "src"
WORKSPACE_ROOT = PROJECT_ROOT.parents[1]
KIT_ROOT = WORKSPACE_ROOT / "OpenSource_cn-einvoice-kit"
KIT_SRC = KIT_ROOT / "src"
SAMPLE_DIR = KIT_ROOT / "examples" / "sample_invoices"


class StdioMCPClient:
    """Minimal JSON-RPC 2.0 stdio client driving the real cn-einvoice-mcp subprocess."""

    def __init__(self) -> None:
        env = os.environ.copy()
        py_paths = [str(SRC_DIR), str(KIT_SRC)]
        if env.get("PYTHONPATH"):
            py_paths.append(env["PYTHONPATH"])
        env["PYTHONPATH"] = os.pathsep.join(py_paths)
        env["PYTHONUTF8"] = "1"

        self.proc = subprocess.Popen(
            [sys.executable, "-m", "cn_einvoice_mcp"],
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            env=env,
        )
        self._next_id = 1

    def send_raw_line(self, raw: str) -> Dict[str, Any]:
        assert self.proc.stdin is not None and self.proc.stdout is not None
        self.proc.stdin.write((raw + "\n").encode("utf-8"))
        self.proc.stdin.flush()
        line = self.proc.stdout.readline()
        assert line, f"Server exited prematurely; stderr={self._read_stderr()}"
        return json.loads(line.decode("utf-8"))

    def notify(self, method: str, params: Optional[Dict[str, Any]] = None) -> None:
        assert self.proc.stdin is not None
        msg: Dict[str, Any] = {"jsonrpc": "2.0", "method": method}
        if params is not None:
            msg["params"] = params
        self.proc.stdin.write((json.dumps(msg, ensure_ascii=False) + "\n").encode("utf-8"))
        self.proc.stdin.flush()

    def request(self, method: str, params: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
        req_id = self._next_id
        self._next_id += 1
        msg: Dict[str, Any] = {"jsonrpc": "2.0", "id": req_id, "method": method}
        if params is not None:
            msg["params"] = params
        resp = self.send_raw_line(json.dumps(msg, ensure_ascii=False))
        assert resp.get("jsonrpc") == "2.0"
        assert resp.get("id") == req_id
        return resp

    def call_tool(self, name: str, arguments: Dict[str, Any]) -> Dict[str, Any]:
        resp = self.request("tools/call", {"name": name, "arguments": arguments})
        assert "result" in resp, f"Unexpected error response: {resp}"
        return resp["result"]

    def _read_stderr(self) -> str:
        if self.proc.stderr is None:
            return ""
        try:
            return self.proc.stderr.read().decode("utf-8", errors="replace")
        except Exception:
            return ""

    def close(self) -> int:
        if self.proc.stdin and not self.proc.stdin.closed:
            self.proc.stdin.close()
        ret = self.proc.wait(timeout=10)
        if self.proc.stdout and not self.proc.stdout.closed:
            self.proc.stdout.close()
        if self.proc.stderr and not self.proc.stderr.closed:
            self.proc.stderr.close()
        return ret


@pytest.fixture()
def mcp_client():
    client = StdioMCPClient()
    init_resp = client.request(
        "initialize",
        {
            "protocolVersion": "2024-11-05",
            "capabilities": {},
            "clientInfo": {"name": "pytest-mcp-harness", "version": "1.0.0"},
        },
    )
    assert init_resp["result"]["serverInfo"]["name"] == "cn-einvoice-mcp"
    assert init_resp["result"]["protocolVersion"] == "2024-11-05"
    client.notify("notifications/initialized")
    yield client
    exit_code = client.close()
    assert exit_code == 0


def _decode_tool_json(tool_result: Dict[str, Any]) -> Dict[str, Any]:
    assert isinstance(tool_result.get("content"), list)
    assert len(tool_result["content"]) == 1
    assert tool_result["content"][0]["type"] == "text"
    return json.loads(tool_result["content"][0]["text"])


def test_handshake_ping_resources_and_tools_list(mcp_client: StdioMCPClient) -> None:
    ping_resp = mcp_client.request("ping")
    assert ping_resp["result"] == {}

    tools_resp = mcp_client.request("tools/list")
    tools = tools_resp["result"]["tools"]
    tool_names = [t["name"] for t in tools]
    assert tool_names == [
        "parse_invoice_file",
        "audit_invoice_folder",
        "export_reimbursement_excel",
        "detect_duplicate_invoices",
        "summarize_tax_by_category",
    ]
    for tool in tools:
        assert "description" in tool and tool["description"]
        assert tool["inputSchema"]["type"] == "object"

    res_list = mcp_client.request("resources/list")["result"]["resources"]
    uris = [r["uri"] for r in res_list]
    assert "einvoice://docs/schema" in uris
    assert "einvoice://docs/workflow" in uris

    res_read = mcp_client.request("resources/read", {"uri": "einvoice://docs/schema"})["result"]
    schema_doc = json.loads(res_read["contents"][0]["text"])
    assert schema_doc["supported_formats"] == ["XML", "OFD", "PDF"]
    assert "DUPLICATE" in schema_doc["status_codes"]


def test_tool_1_parse_invoice_file_xml_ofd_and_red_ink(mcp_client: StdioMCPClient) -> None:
    assert SAMPLE_DIR.is_dir(), f"Missing sample invoices directory: {SAMPLE_DIR}"

    # 1. Standard XML VAT special invoice
    res_xml = mcp_client.call_tool(
        "parse_invoice_file",
        {"file_path": str(SAMPLE_DIR / "01_shudian_cloud_vat.xml")},
    )
    assert res_xml["isError"] is False
    data_xml = _decode_tool_json(res_xml)
    assert data_xml["invoice"]["invoice_number"] == "26112000000100010001"
    assert data_xml["invoice"]["total_amount"] == pytest.approx(1060.0)
    assert data_xml["expense_category"] == "信息技术服务"
    assert data_xml["is_deductible_vat_special"] is True
    assert data_xml["single_file_audit"]["status"] == "OK"

    # 2. GB/T 33190 OFD hotel invoice
    res_ofd = mcp_client.call_tool(
        "parse_invoice_file",
        {"file_path": str(SAMPLE_DIR / "04_gbt33190_hotel.ofd")},
    )
    assert res_ofd["isError"] is False
    data_ofd = _decode_tool_json(res_ofd)
    assert data_ofd["invoice"]["source_format"] == "OFD"
    assert data_ofd["invoice"]["seller_name"] == "星悦商旅酒店有限公司"
    assert data_ofd["invoice"]["total_amount"] == pytest.approx(530.0)
    assert data_ofd["expense_category"] == "住宿服务"

    # 3. Red-ink credit note (-330.00)
    res_red = mcp_client.call_tool(
        "parse_invoice_file",
        {"file_path": str(SAMPLE_DIR / "03_red_ink_credit_note.xml")},
    )
    assert res_red["isError"] is False
    data_red = _decode_tool_json(res_red)
    assert data_red["invoice"]["is_red_invoice"] is True
    assert data_red["invoice"]["total_amount"] == pytest.approx(-330.0)
    assert data_red["single_file_audit"]["is_math_valid"] is True


def test_tool_2_audit_invoice_folder(mcp_client: StdioMCPClient) -> None:
    # Matching expected buyer
    res = mcp_client.call_tool(
        "audit_invoice_folder",
        {
            "folder_path": str(SAMPLE_DIR),
            "expected_buyer": "示例科技有限公司",
        },
    )
    assert res["isError"] is False
    data = _decode_tool_json(res)
    summary = data["summary"]
    assert summary["total_files"] == 8
    assert summary["ok_count"] == 5
    assert summary["duplicate_count"] == 1
    assert summary["math_mismatch_count"] == 1
    assert summary["buyer_mismatch_count"] == 0
    assert summary["parse_error_count"] == 1
    assert summary["red_invoice_count"] == 1
    assert summary["sum_total"] == pytest.approx(5560.0)
    assert summary["dedup_total"] == pytest.approx(4500.0)
    assert summary["blocked_duplicate_amount"] == pytest.approx(1060.0)
    assert len(data["anomalies"]) == 3

    # Mismatched expected buyer triggers buyer_mismatch flags
    res_wrong = mcp_client.call_tool(
        "audit_invoice_folder",
        {
            "folder_path": str(SAMPLE_DIR),
            "expected_buyer": "另一家集团股份有限公司",
        },
    )
    assert res_wrong["isError"] is False
    data_wrong = _decode_tool_json(res_wrong)
    assert data_wrong["summary"]["buyer_mismatch_count"] == 7


def test_tool_3_export_reimbursement_excel_and_verify_formulas(
    mcp_client: StdioMCPClient,
    tmp_path: Path,
) -> None:
    out_xlsx = tmp_path / "audited_reimbursement_2026.xlsx"
    res = mcp_client.call_tool(
        "export_reimbursement_excel",
        {
            "folder_path": str(SAMPLE_DIR),
            "output_xlsx": str(out_xlsx),
            "expected_buyer": "示例科技有限公司",
        },
    )
    assert res["isError"] is False
    data = _decode_tool_json(res)
    assert Path(data["output_xlsx"]).is_file()
    assert data["file_size_bytes"] > 2000
    assert data["summary"]["dedup_total"] == pytest.approx(4500.0)

    # Open the real exported workbook with openpyxl and verify live formulas & formatting
    wb = openpyxl.load_workbook(out_xlsx, data_only=False)
    assert wb.sheetnames == ["发票明细汇总", "审计与异常汇总"]

    ws1 = wb["发票明细汇总"]
    # 8 records -> rows 2..9, row 10 is gross total (=SUM), row 11 is dedup total (=SUMIF)
    assert ws1["A10"].value == "合计"
    assert ws1["H10"].value == "=SUM(H2:H9)"
    assert ws1["I10"].value == "=SUM(I2:I9)"
    assert ws1["J10"].value == "=SUM(J2:J9)"

    assert ws1["A11"].value == "去重合计"
    assert ws1["H11"].value == '=SUMIF(B2:B9,"<>重复发票",H2:H9)'
    assert ws1["I11"].value == '=SUMIF(B2:B9,"<>重复发票",I2:I9)'
    assert ws1["J11"].value == '=SUMIF(B2:B9,"<>重复发票",J2:J9)'

    # 20-digit invoice number stored as text to prevent Excel scientific notation
    assert ws1["E2"].value == "26112000000100010001"
    assert ws1["E2"].number_format == "@"

    # Sheet 2 format breakdown total uses =SUM()
    ws2 = wb["审计与异常汇总"]
    formulas_ws2 = [
        cell.value
        for row in ws2.iter_rows()
        for cell in row
        if isinstance(cell.value, str) and cell.value.startswith("=SUM(")
    ]
    assert len(formulas_ws2) >= 5
    wb.close()


def test_tool_4_detect_duplicate_invoices_cross_format_and_sha256_clone(
    mcp_client: StdioMCPClient,
    tmp_path: Path,
) -> None:
    # 1. Sample folder (contains XML + PDF cross-format duplicate of ¥1,060.00)
    res = mcp_client.call_tool(
        "detect_duplicate_invoices",
        {"folder_path": str(SAMPLE_DIR)},
    )
    assert res["isError"] is False
    data = _decode_tool_json(res)
    assert data["total_files_scanned"] == 8
    assert data["duplicate_count"] == 1
    assert data["cross_format_duplicate_count"] == 1
    assert data["exact_sha256_clone_count"] == 0
    assert data["amount_saved_cny"] == pytest.approx(1060.0)
    pair = data["duplicate_pairs"][0]
    assert pair["match_type"] == "invoice_number_cross_format"
    assert pair["original_file"] == "01_shudian_cloud_vat.xml"
    assert pair["duplicate_file"] == "06_duplicate_cloud_vat.pdf"

    # 2. Add a renamed byte-identical SHA-256 clone of the OFD hotel invoice (¥530.00)
    sandbox = tmp_path / "dup_mix"
    shutil.copytree(SAMPLE_DIR, sandbox)
    shutil.copy2(
        sandbox / "04_gbt33190_hotel.ofd",
        sandbox / "99_renamed_hotel_copy.ofd",
    )
    res2 = mcp_client.call_tool(
        "detect_duplicate_invoices",
        {"folder_path": str(sandbox)},
    )
    assert res2["isError"] is False
    data2 = _decode_tool_json(res2)
    assert data2["duplicate_count"] == 2
    assert data2["exact_sha256_clone_count"] == 1
    assert data2["amount_saved_cny"] == pytest.approx(1590.0)
    clone_pair = next(p for p in data2["duplicate_pairs"] if p["sha256_match"])
    assert clone_pair["original_file"] == "04_gbt33190_hotel.ofd"
    assert clone_pair["duplicate_file"] == "99_renamed_hotel_copy.ofd"


def test_tool_5_summarize_tax_by_category(mcp_client: StdioMCPClient) -> None:
    res = mcp_client.call_tool(
        "summarize_tax_by_category",
        {"folder_path": str(SAMPLE_DIR)},
    )
    assert res["isError"] is False
    data = _decode_tool_json(res)
    totals = data["totals"]
    assert totals["total_files_scanned"] == 8
    assert totals["included_invoice_count"] == 6
    assert totals["excluded_duplicate_count"] == 1
    assert totals["excluded_parse_error_count"] == 1
    assert totals["math_mismatch_warning_count"] == 1
    assert totals["amount_excl_tax"] == pytest.approx(4050.0)
    assert totals["tax_amount"] == pytest.approx(420.0)
    # Only VAT special invoices (01: 60.0 + 05: 325.0 = 385.0) are deductible
    assert totals["deductible_vat_tax"] == pytest.approx(385.0)
    assert totals["non_deductible_vat_tax"] == pytest.approx(35.0)
    assert totals["total_amount"] == pytest.approx(4500.0)

    cat_map = {item["category"]: item for item in data["by_category"]}
    assert set(cat_map.keys()) == {
        "计算机配套产品",
        "信息技术服务",
        "住宿服务",
        "办公用品",
        "物流辅助服务",
    }
    assert cat_map["信息技术服务"]["invoice_count"] == 2
    assert cat_map["信息技术服务"]["red_invoice_count"] == 1
    assert cat_map["信息技术服务"]["total_amount"] == pytest.approx(730.0)
    assert cat_map["信息技术服务"]["deductible_tax_amount"] == pytest.approx(60.0)
    assert cat_map["计算机配套产品"]["deductible_tax_amount"] == pytest.approx(325.0)

    # Category totals reconcile exactly with grand total
    assert sum(c["total_amount"] for c in data["by_category"]) == pytest.approx(4500.0)
    assert sum(s["total_amount"] for s in data["by_seller"]) == pytest.approx(4500.0)


def test_jsonrpc_and_tool_error_handling(mcp_client: StdioMCPClient) -> None:
    # 1. Malformed JSON -> -32700 Parse error
    bad_json = mcp_client.send_raw_line("{not-valid-json")
    assert bad_json["error"]["code"] == -32700

    # 2. Unknown method -> -32601 Method not found
    bad_method = mcp_client.request("unknown/method")
    assert bad_method["error"]["code"] == -32601

    # 3. Unknown tool -> -32602 Invalid params
    bad_tool = mcp_client.request("tools/call", {"name": "nonexistent_tool", "arguments": {}})
    assert bad_tool["error"]["code"] == -32602

    # 4. Missing file passed to valid tool -> MCP isError=True with structured error payload
    missing_res = mcp_client.call_tool(
        "parse_invoice_file",
        {"file_path": str(SAMPLE_DIR / "does_not_exist_999.xml")},
    )
    assert missing_res["isError"] is True
    err_data = _decode_tool_json(missing_res)
    assert err_data["error_type"] == "FileNotFoundError"


def test_client_configs_are_valid_json() -> None:
    config_dir = PROJECT_ROOT / "configs"
    expected_files = [
        "claude_desktop_config.json",
        "cursor_mcp.json",
        "qwen_agent_mcp.json",
    ]
    for fname in expected_files:
        path = config_dir / fname
        assert path.is_file(), f"Missing config file: {path}"
        cfg = json.loads(path.read_text(encoding="utf-8"))
        assert "mcpServers" in cfg and "cn-einvoice" in cfg["mcpServers"]
        srv = cfg["mcpServers"]["cn-einvoice"]
        assert isinstance(srv.get("command"), str) and srv["command"]
        assert isinstance(srv.get("args"), list)

