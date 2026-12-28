#!/usr/bin/env python3
"""1-Command 3-Minute Defense Demo Recorder for ModelScope AIHT2027 (cn-einvoice-mcp).

Runs a clean, formatted, pure-CPU (0% GPU) terminal walkthrough exercising the REAL
``cn-einvoice-mcp`` JSON-RPC 2.0 stdio server subprocess across all 5 MCP tools:
  1. MCP handshake (initialize + tools/list + resources/read)
  2. parse_invoice_file (UTF-8 XML, GB/T 33190 OFD, Red-letter credit note -¥330.00)
  3. audit_invoice_folder + detect_duplicate_invoices (cross-format duplicate saving ¥1,060.00)
  4. summarize_tax_by_category (5 tax categories + ¥385.00 deductible VAT special tax)
  5. export_reimbursement_excel (styled 2-sheet .xlsx verified with real =SUM / =SUMIF formulas)

Usage (for 1-take 3-minute screen recording):
    python run_3min_defense_demo.py --pace 1.2
    python run_3min_defense_demo.py --interactive
    python run_3min_defense_demo.py --fast --no-color
"""

from __future__ import annotations

import argparse
import json
import os
import subprocess
import sys
import time
import webbrowser
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple
from xml.sax.saxutils import escape as xml_escape

import openpyxl

PROJECT_ROOT = Path(__file__).resolve().parent
SRC_DIR = PROJECT_ROOT / "src"
WORKSPACE_ROOT = PROJECT_ROOT.parents[1] if len(PROJECT_ROOT.parents) >= 2 else PROJECT_ROOT.parent
KIT_ROOT = WORKSPACE_ROOT / "OpenSource_cn-einvoice-kit"
KIT_SRC = KIT_ROOT / "src"
DEFAULT_SAMPLE_DIR = KIT_ROOT / "examples" / "sample_invoices"
DEFAULT_OUT_DIR = PROJECT_ROOT / "demo_output"
WEB_DEMO_HTML = PROJECT_ROOT / "demo_playground" / "mcp_live_demo.html"

EXPECTED_BUYER_OK = "示例科技有限公司"
EXPECTED_BUYER_BAD = "另一家集团股份有限公司"


# ---------------------------------------------------------------------------
# Terminal formatting helpers (Windows PowerShell UTF-8 & ANSI safe)
# ---------------------------------------------------------------------------
class _Theme:
    def __init__(self, use_color: bool = True) -> None:
        self.enabled = use_color

    def _c(self, code: str, text: str) -> str:
        return f"\033[{code}m{text}\033[0m" if self.enabled else text

    def bold(self, s: str) -> str:
        return self._c("1", s)

    def dim(self, s: str) -> str:
        return self._c("2", s)

    def cyan(self, s: str) -> str:
        return self._c("96", s)

    def blue(self, s: str) -> str:
        return self._c("94", s)

    def green(self, s: str) -> str:
        return self._c("92", s)

    def yellow(self, s: str) -> str:
        return self._c("93", s)

    def red(self, s: str) -> str:
        return self._c("91", s)

    def magenta(self, s: str) -> str:
        return self._c("95", s)


def _enable_windows_utf8_and_ansi() -> None:
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
    if os.name == "nt":
        # Enable VT100 processing in Windows PowerShell / cmd without extra deps
        try:
            import ctypes

            kernel32 = ctypes.windll.kernel32  # type: ignore[attr-defined]
            handle = kernel32.GetStdHandle(-11)  # STD_OUTPUT_HANDLE
            mode = ctypes.c_ulong()
            if kernel32.GetConsoleMode(handle, ctypes.byref(mode)):
                kernel32.SetConsoleMode(handle, mode.value | 0x0004)
        except Exception:
            pass


# ---------------------------------------------------------------------------
# Pure-stdlib synthetic invoice fallback (runs even if sample_invoices absent)
# ---------------------------------------------------------------------------
def _build_synthetic_xml(
    inv_num: str,
    date_str: str,
    inv_type: str,
    buyer: str,
    seller: str,
    excl: float,
    tax: float,
    total: float,
    item_name: str,
    encoding: str = "UTF-8",
) -> bytes:
    xml_text = f"""<?xml version="1.0" encoding="{encoding}"?>
<EInvoice>
  <Header>
    <EIid>{xml_escape(inv_num)}</EIid>
    <Version>0.3</Version>
    <InherentLabel>
      <GeneralOrSpecialVAT>
        <LabelCode>02</LabelCode>
        <LabelName>{xml_escape(inv_type)}</LabelName>
      </GeneralOrSpecialVAT>
    </InherentLabel>
  </Header>
  <EInvoiceData>
    <SellerInformation>
      <SellerIdNum>91330106MA00DEMO01</SellerIdNum>
      <SellerName>{xml_escape(seller)}</SellerName>
    </SellerInformation>
    <BuyerInformation>
      <BuyerIdNum>91110108MA00DEMO01</BuyerIdNum>
      <BuyerName>{xml_escape(buyer)}</BuyerName>
    </BuyerInformation>
    <BasicInformation>
      <TotalAmWithoutTax>{excl:.2f}</TotalAmWithoutTax>
      <TotalTaxAm>{tax:.2f}</TotalTaxAm>
      <TotalTax-includedAmount>{total:.2f}</TotalTax-includedAmount>
      <RequestTime>{xml_escape(date_str)} 10:00:00</RequestTime>
    </BasicInformation>
    <IssuItemInformation>
      <ItemName>{xml_escape(item_name)}</ItemName>
      <Amount>{excl:.2f}</Amount>
      <TaxRate>0.06</TaxRate>
      <ComTaxAm>{tax:.2f}</ComTaxAm>
    </IssuItemInformation>
  </EInvoiceData>
  <TaxSupervisionInfo>
    <InvoiceNumber>{xml_escape(inv_num)}</InvoiceNumber>
    <IssueTime>{xml_escape(date_str)}</IssueTime>
  </TaxSupervisionInfo>
</EInvoice>
"""
    return xml_text.encode(encoding)


def _create_fallback_synthetic_dataset(target_dir: Path) -> Path:
    """Create a minimal pure-stdlib XML + OFD + red-letter + duplicate synthetic set."""
    target_dir.mkdir(parents=True, exist_ok=True)
    xml1 = _build_synthetic_xml(
        "26112000000100010001",
        "2026-03-02",
        "电子发票（增值税专用发票）",
        EXPECTED_BUYER_OK,
        "云端算力服务有限公司",
        1000.0,
        60.0,
        1060.0,
        "*信息技术服务*云服务器月租",
        encoding="UTF-8",
    )
    (target_dir / "01_shudian_cloud_vat.xml").write_bytes(xml1)
    (target_dir / "02_shudian_express_gbk.xml").write_bytes(
        _build_synthetic_xml(
            "26442000000200020002",
            "2026-03-05",
            "电子发票（普通发票）",
            EXPECTED_BUYER_OK,
            "速达物流有限公司",
            150.0,
            9.0,
            159.0,
            "*物流辅助服务*标准快递费",
            encoding="GBK",
        )
    )
    (target_dir / "03_red_ink_credit_note.xml").write_bytes(
        _build_synthetic_xml(
            "26312000000300030003",
            "2026-03-08",
            "电子发票（普通发票）",
            EXPECTED_BUYER_OK,
            "云端算力服务有限公司",
            -300.0,
            -30.0,
            -330.0,
            "*信息技术服务*云资源退订红字冲销",
            encoding="UTF-8",
        )
    )
    # Minimal GB/T 33190 OFD archive with embedded Attachs XML
    ofd_xml = _build_synthetic_xml(
        "26312000000400040004",
        "2026-03-10",
        "电子发票（普通发票）",
        EXPECTED_BUYER_OK,
        "星悦商旅酒店有限公司",
        500.0,
        30.0,
        530.0,
        "*住宿服务*出差标准间住宿费",
        encoding="UTF-8",
    )
    with zipfile.ZipFile(target_dir / "04_gbt33190_hotel.ofd", "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "OFD.xml",
            '<?xml version="1.0" encoding="UTF-8"?><ofd:OFD xmlns:ofd="http://www.ofdspec.org/2016">'
            "<ofd:DocBody><ofd:DocRoot>Doc_0/Document.xml</ofd:DocRoot></ofd:DocBody></ofd:OFD>",
        )
        zf.writestr(
            "Doc_0/Document.xml",
            '<?xml version="1.0" encoding="UTF-8"?><ofd:Document xmlns:ofd="http://www.ofdspec.org/2016"/>',
        )
        zf.writestr("Doc_0/Attachs/original_invoice.xml", ofd_xml)
    # Duplicate XML copy
    (target_dir / "06_duplicate_cloud_vat.xml").write_bytes(xml1)
    return target_dir


# ---------------------------------------------------------------------------
# Real MCP JSON-RPC 2.0 Stdio Subprocess Driver
# ---------------------------------------------------------------------------
class LiveMCPDemoClient:
    """Drives the real ``python -m cn_einvoice_mcp`` stdio subprocess and records timings."""

    def __init__(self) -> None:
        env = os.environ.copy()
        py_paths = [str(SRC_DIR)]
        if KIT_SRC.is_dir():
            py_paths.append(str(KIT_SRC))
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
        self.trace: List[Dict[str, Any]] = []

    def notify(self, method: str, params: Optional[Dict[str, Any]] = None) -> None:
        assert self.proc.stdin is not None
        msg: Dict[str, Any] = {"jsonrpc": "2.0", "method": method}
        if params is not None:
            msg["params"] = params
        self.proc.stdin.write((json.dumps(msg, ensure_ascii=False) + "\n").encode("utf-8"))
        self.proc.stdin.flush()

    def request(self, method: str, params: Optional[Dict[str, Any]] = None) -> Tuple[Dict[str, Any], float]:
        assert self.proc.stdin is not None and self.proc.stdout is not None
        req_id = self._next_id
        self._next_id += 1
        msg: Dict[str, Any] = {"jsonrpc": "2.0", "id": req_id, "method": method}
        if params is not None:
            msg["params"] = params

        t0 = time.perf_counter()
        self.proc.stdin.write((json.dumps(msg, ensure_ascii=False) + "\n").encode("utf-8"))
        self.proc.stdin.flush()
        raw = self.proc.stdout.readline()
        elapsed_ms = round((time.perf_counter() - t0) * 1000.0, 2)
        if not raw:
            err = self.proc.stderr.read().decode("utf-8", errors="replace") if self.proc.stderr else ""
            raise RuntimeError(f"cn-einvoice-mcp exited unexpectedly: {err}")

        resp = json.loads(raw.decode("utf-8"))
        self.trace.append(
            {
                "method": method,
                "request": msg,
                "response": resp,
                "elapsed_ms": elapsed_ms,
            }
        )
        return resp, elapsed_ms

    def call_tool(self, name: str, arguments: Dict[str, Any]) -> Tuple[Dict[str, Any], float, bool]:
        resp, elapsed_ms = self.request("tools/call", {"name": name, "arguments": arguments})
        result = resp["result"]
        is_error = bool(result.get("isError", False))
        payload = json.loads(result["content"][0]["text"])
        return payload, elapsed_ms, is_error

    def close(self) -> int:
        if self.proc.stdin and not self.proc.stdin.closed:
            self.proc.stdin.close()
        rc = self.proc.wait(timeout=10)
        if self.proc.stdout and not self.proc.stdout.closed:
            self.proc.stdout.close()
        if self.proc.stderr and not self.proc.stderr.closed:
            self.proc.stderr.close()
        return rc


# ---------------------------------------------------------------------------
# Formatted CLI Showcase Runner
# ---------------------------------------------------------------------------
def _fmt_rmb(val: float) -> str:
    return f"-¥{abs(val):,.2f}" if val < 0 else f"¥{val:,.2f}"


def _pad_cjk(text: str, target_width: int) -> str:
    width = sum(2 if ord(ch) > 127 else 1 for ch in text)
    return text + (" " * max(0, target_width - width))


def _pause(pace: float, interactive: bool, prompt_label: str, theme: _Theme) -> None:
    if interactive:
        input(theme.dim(f"\n  [按 Enter 进入下一幕: {prompt_label}] "))
    elif pace > 0:
        time.sleep(pace)


def _banner(theme: _Theme, title: str, subtitle: str) -> None:
    line = "=" * 78
    print(theme.cyan(line))
    print(theme.bold(theme.cyan(f"  {title}")))
    print(theme.dim(f"  {subtitle}"))
    print(theme.cyan(line))


def _act_header(theme: _Theme, act_no: int, timecode: str, title: str) -> None:
    print()
    print(theme.bold(theme.blue(f"[ACT {act_no}/5 | {timecode}] {title}")))
    print(theme.dim("-" * 78))


def _resolve_demo_sample_dir(sample_dir: Optional[Path], out_dir: Path) -> Path:
    if sample_dir is not None:
        if not sample_dir.is_dir():
            raise FileNotFoundError(f"Sample directory not found: {sample_dir}")
        return sample_dir.resolve()
    if DEFAULT_SAMPLE_DIR.is_dir():
        return DEFAULT_SAMPLE_DIR.resolve()
    return _create_fallback_synthetic_dataset(out_dir / "synthetic_invoices").resolve()


def run_defense_demo(
    *,
    sample_dir: Optional[Path] = None,
    out_dir: Path = DEFAULT_OUT_DIR,
    pace: float = 0.0,
    interactive: bool = False,
    use_color: bool = True,
    open_web: bool = False,
) -> Dict[str, Any]:
    """Execute the full 5-act live MCP defense demo and write .xlsx + JSON snapshot."""
    _enable_windows_utf8_and_ansi()
    theme = _Theme(use_color=use_color)
    out_dir = Path(out_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    invoices_dir = _resolve_demo_sample_dir(sample_dir, out_dir)
    out_xlsx = out_dir / "AIHT2027_演示报销台账.xlsx"
    snapshot_json = out_dir / "demo_snapshot.json"

    t_global_start = time.perf_counter()

    _banner(
        theme,
        "cn-einvoice-mcp | 魔搭 AI 公开赛 2027（AIHT2027）3 分钟一镜到底实机演示",
        "运行环境: 100% 本地离线 | 0% GPU (纯 CPU) | 协议: Python stdlib MCP JSON-RPC 2.0 stdio",
    )
    print(f"  演示票据目录 : {theme.bold(str(invoices_dir))}")
    print(f"  导出台账路径 : {theme.bold(str(out_xlsx))}")
    print(f"  合规脱敏声明 : 全部票据均为脚本合成脱敏样本，零真实税号/个人隐私")

    client = LiveMCPDemoClient()
    snapshot: Dict[str, Any] = {
        "meta": {
            "project": "cn-einvoice-mcp",
            "competition": "ModelScope AIHT2027",
            "gpu_usage": "0% (Pure CPU)",
            "sample_dir": str(invoices_dir),
            "output_xlsx": str(out_xlsx),
        },
        "acts": {},
    }

    try:
        # ------------------------------------------------------------------
        # ACT 1: MCP Handshake, Tools Discovery & Resource Schema
        # ------------------------------------------------------------------
        _act_header(theme, 1, "0:00–0:25", "MCP 协议握手 (initialize / tools/list / resources/read)")
        init_resp, ms_init = client.request(
            "initialize",
            {
                "protocolVersion": "2024-11-05",
                "capabilities": {},
                "clientInfo": {"name": "aiht2027-defense-recorder", "version": "1.0.0"},
            },
        )
        client.notify("notifications/initialized")
        srv_info = init_resp["result"]["serverInfo"]
        tools_resp, ms_tools = client.request("tools/list")
        tools = tools_resp["result"]["tools"]
        schema_resp, ms_schema = client.request("resources/read", {"uri": "einvoice://docs/schema"})
        schema_obj = json.loads(schema_resp["result"]["contents"][0]["text"])

        print(
            f"  {theme.green('✓')} 服务端上线: {theme.bold(srv_info['name'])} v{srv_info['version']} "
            f"(协议 {init_resp['result']['protocolVersion']}, 耗时 {ms_init:.1f} ms)"
        )
        print(
            f"  {theme.green('✓')} 已注册 {len(tools)} 个确定性财务工具 "
            f"(耗时 {ms_tools:.1f} ms) + 支持格式: {', '.join(schema_obj['supported_formats'])}"
        )
        for idx, t in enumerate(tools, start=1):
            t_name = f"{t['name']:<28}"
            print(f"      {idx}. {theme.cyan(t_name)} {theme.dim(t['description'][:44] + '...')}")

        snapshot["acts"]["handshake"] = {
            "serverInfo": srv_info,
            "tools": [t["name"] for t in tools],
            "schema": schema_obj,
            "elapsed_ms": round(ms_init + ms_tools + ms_schema, 2),
        }

        _pause(pace, interactive, "ACT 2 单票解析", theme)

        # ------------------------------------------------------------------
        # ACT 2: Single-file parse (XML + OFD + Red-letter credit note)
        # ------------------------------------------------------------------
        _act_header(theme, 2, "0:25–0:55", "单票精准解析：UTF-8 数电 XML + 国标 OFD + 红字冲销负票")
        demo_targets = [
            ("01_shudian_cloud_vat.xml", "UTF-8 20位数电专票"),
            ("04_gbt33190_hotel.ofd", "国标 GB/T 33190 OFD"),
            ("03_red_ink_credit_note.xml", "红字冲销负票 (-¥330)"),
        ]
        single_results: List[Dict[str, Any]] = []
        for fname, tag in demo_targets:
            fpath = invoices_dir / fname
            if not fpath.is_file():
                continue
            payload, ms_single, is_err = client.call_tool("parse_invoice_file", {"file_path": str(fpath)})
            assert not is_err, f"Unexpected parse error on {fname}: {payload}"
            inv = payload["invoice"]
            amt = inv["total_amount"]
            amt_txt = _fmt_rmb(amt)
            amt_str = theme.red(amt_txt) if inv.get("is_red_invoice") else theme.green(amt_txt)
            ded_tag = theme.green("[专票可抵扣]") if payload["is_deductible_vat_special"] else theme.dim("[普票]")
            print(
                f"  {theme.green('✓')} [{_pad_cjk(tag, 20)}] {fname:<28} "
                f"格式={inv['source_format']:<3} 税目={_pad_cjk(payload['expense_category'], 12)} "
                f"价税合计={amt_str} {ded_tag} ({ms_single:.1f} ms)"
            )
            single_results.append({"file": fname, "elapsed_ms": ms_single, "result": payload})

        snapshot["acts"]["single_parse"] = single_results
        _pause(pace, interactive, "ACT 3 批量审计与跨格式查重", theme)

        # ------------------------------------------------------------------
        # ACT 3: Folder Audit + Duplicate Detection + Buyer Title Check
        # ------------------------------------------------------------------
        _act_header(theme, 3, "0:55–1:45", "批量财务体检 + 跨格式防重复报销拦截")
        audit_data, ms_audit, is_err = client.call_tool(
            "audit_invoice_folder",
            {"folder_path": str(invoices_dir), "expected_buyer": EXPECTED_BUYER_OK},
        )
        assert not is_err
        summary = audit_data["summary"]
        dup_data, ms_dup, is_err2 = client.call_tool(
            "detect_duplicate_invoices",
            {"folder_path": str(invoices_dir)},
        )
        assert not is_err2
        wrong_buyer_data, ms_wb, _ = client.call_tool(
            "audit_invoice_folder",
            {"folder_path": str(invoices_dir), "expected_buyer": EXPECTED_BUYER_BAD},
        )

        print(
            f"  {theme.green('✓')} audit_invoice_folder 完成 ({ms_audit:.1f} ms) | "
            f"共扫 {theme.bold(str(summary['total_files']))} 份 | "
            f"正常 {theme.green(str(summary['ok_count']))} | "
            f"重复 {theme.red(str(summary['duplicate_count']))} | "
            f"错账 {theme.yellow(str(summary['math_mismatch_count']))} | "
            f"非发票拦截 {theme.magenta(str(summary['parse_error_count']))}"
        )
        print()
        print(f"  {'文件名':<30} {'格式':<5} {'状态':<14} {'价税合计':>11}  说明")
        print(f"  {'-' * 30} {'-' * 5} {'-' * 14} {'-' * 11}  {'-' * 24}")
        for inv in audit_data["invoices"]:
            st = inv["status"]
            if st == "OK":
                st_col = theme.green(f"{st:<14}")
            elif st == "DUPLICATE":
                st_col = theme.red(f"{st:<14}")
            elif st == "MATH_MISMATCH":
                st_col = theme.yellow(f"{st:<14}")
            else:
                st_col = theme.magenta(f"{st:<14}")
            note = "；".join(inv.get("warnings") or []) or ("红字冲销票" if inv.get("is_red_invoice") else "勾稽通过")
            amt_txt = _fmt_rmb(inv["total_amount"])
            print(f"  {inv['file_name']:<30} {inv['source_format']:<5} {st_col} {amt_txt:>11}  {note[:30]}")

        print()
        saved_str = f"¥{dup_data['amount_saved_cny']:,.2f}"
        print(
            f"  {theme.red('★')} detect_duplicate_invoices ({ms_dup:.1f} ms): "
            f"拦截重复 {theme.bold(str(dup_data['duplicate_count']))} 笔 | "
            f"直接为企业省下 {theme.bold(theme.green(saved_str))}"
        )
        for p in dup_data["duplicate_pairs"]:
            print(
                f"      ↳ [{p['match_type']}] {p['original_file']} ↔ {p['duplicate_file']} "
                f"(票号 {p['invoice_number']}, 金额 ¥{p['total_amount']:,.2f})"
            )
        print(
            f"  {theme.cyan('ℹ')} 抬头一致性压力测试 (expected_buyer='{EXPECTED_BUYER_BAD}', {ms_wb:.1f} ms): "
            f"即时拦截 {theme.yellow(str(wrong_buyer_data['summary']['buyer_mismatch_count']))} 份抬头不符发票"
        )

        snapshot["acts"]["audit"] = {"elapsed_ms": ms_audit, "result": audit_data}
        snapshot["acts"]["duplicates"] = {"elapsed_ms": ms_dup, "result": dup_data}
        snapshot["acts"]["wrong_buyer_check"] = {
            "expected_buyer": EXPECTED_BUYER_BAD,
            "buyer_mismatch_count": wrong_buyer_data["summary"]["buyer_mismatch_count"],
        }
        _pause(pace, interactive, "ACT 4 税目归类与进项税拆分", theme)

        # ------------------------------------------------------------------
        # ACT 4: Tax Summary by Category & Deductible VAT Split
        # ------------------------------------------------------------------
        _act_header(theme, 4, "1:45–2:20", "国税星号税目归类 & 增值税专票可抵扣进项税拆分")
        tax_data, ms_tax, is_err = client.call_tool(
            "summarize_tax_by_category",
            {"folder_path": str(invoices_dir), "expected_buyer": EXPECTED_BUYER_OK},
        )
        assert not is_err
        tot = tax_data["totals"]
        tot_amt_str = f"¥{tot['total_amount']:,.2f}"
        ded_vat_str = f"¥{tot['deductible_vat_tax']:,.2f}"
        print(
            f"  {theme.green('✓')} summarize_tax_by_category 完成 ({ms_tax:.1f} ms) | "
            f"净报销合计: {theme.bold(tot_amt_str)} | "
            f"专票可抵扣进项税: {theme.bold(theme.green(ded_vat_str))} | "
            f"普票税额: ¥{tot['non_deductible_vat_tax']:,.2f}"
        )
        print()
        max_cat = max((abs(c["total_amount"]) for c in tax_data["by_category"]), default=1.0) or 1.0
        for cat in tax_data["by_category"]:
            bar_len = max(1, int(round((abs(cat["total_amount"]) / max_cat) * 24)))
            bar_padded = ("█" * bar_len).ljust(24)
            ded_str = (
                theme.green(f"可抵扣 ¥{cat['deductible_tax_amount']:,.2f}")
                if cat["deductible_tax_amount"] > 0
                else theme.dim("普票不可抵扣")
            )
            print(
                f"  {_pad_cjk(cat['category'], 14)} | {theme.cyan(bar_padded)} "
                f"{_fmt_rmb(cat['total_amount']):>10} ({cat['invoice_count']}张)  {ded_str}"
            )

        snapshot["acts"]["tax_summary"] = {"elapsed_ms": ms_tax, "result": tax_data}
        _pause(pace, interactive, "ACT 5 公式化 Excel 导表与实机验真", theme)

        # ------------------------------------------------------------------
        # ACT 5: Formula-Driven 2-Sheet Excel Export & openpyxl Verification
        # ------------------------------------------------------------------
        _act_header(theme, 5, "2:20–3:00", "一键导出 2-Sheet 公式化财务台账 & 实时公式验真")
        exp_data, ms_exp, is_err = client.call_tool(
            "export_reimbursement_excel",
            {
                "folder_path": str(invoices_dir),
                "output_xlsx": str(out_xlsx),
                "expected_buyer": EXPECTED_BUYER_OK,
            },
        )
        assert not is_err

        wb = openpyxl.load_workbook(out_xlsx, data_only=False)
        ws1 = wb["发票明细汇总"]
        ws2 = wb["审计与异常汇总"]
        last_data_row = 1 + summary["total_files"]
        gross_row = last_data_row + 1
        dedup_row = last_data_row + 2

        verified_formulas = {
            "sheets": wb.sheetnames,
            "invoice_number_cell_E2": ws1["E2"].value,
            "invoice_number_format_E2": ws1["E2"].number_format,
            "gross_total_cell": f"J{gross_row}",
            "gross_total_formula": ws1[f"J{gross_row}"].value,
            "dedup_total_cell": f"J{dedup_row}",
            "dedup_total_formula": ws1[f"J{dedup_row}"].value,
            "sheet2_sum_formula_count": sum(
                1
                for row in ws2.iter_rows()
                for c in row
                if isinstance(c.value, str) and c.value.startswith("=SUM(")
            ),
        }
        wb.close()

        print(
            f"  {theme.green('✓')} export_reimbursement_excel 完成 ({ms_exp:.1f} ms) | "
            f"文件大小: {exp_data['file_size_bytes']:,} bytes"
        )
        print(f"  {theme.green('✓')} 工作表校验 : {', '.join(verified_formulas['sheets'])}")
        print(
            f"  {theme.green('✓')} 20位票号防截断 [E2] : {verified_formulas['invoice_number_cell_E2']} "
            f"(格式='{verified_formulas['invoice_number_format_E2']}')"
        )
        print(
            f"  {theme.green('✓')} 原始合计实时公式 [{verified_formulas['gross_total_cell']}] : "
            f"{theme.yellow(str(verified_formulas['gross_total_formula']))}"
        )
        print(
            f"  {theme.green('✓')} 去重可报销公式   [{verified_formulas['dedup_total_cell']}] : "
            f"{theme.green(str(verified_formulas['dedup_total_formula']))}"
        )
        print(
            f"  {theme.green('✓')} Sheet 2 汇总公式数 : "
            f"{verified_formulas['sheet2_sum_formula_count']} 处实时 =SUM() 公式"
        )

        snapshot["acts"]["excel_export"] = {
            "elapsed_ms": ms_exp,
            "result": exp_data,
            "verified_formulas": verified_formulas,
        }
    finally:
        exit_code = client.close()

    total_ms = round((time.perf_counter() - t_global_start) * 1000.0, 1)
    snapshot["meta"]["mcp_server_exit_code"] = exit_code
    snapshot["meta"]["total_demo_elapsed_ms"] = total_ms
    snapshot["trace"] = client.trace
    snapshot_json.write_text(json.dumps(snapshot, ensure_ascii=False, indent=2), encoding="utf-8")

    print()
    _banner(
        theme,
        f"演示圆满结束！全流程纯 CPU 总耗时 {total_ms:.1f} ms | MCP Server Exit Code = {exit_code}",
        f"Excel 台账: {out_xlsx} | 交互快照: {snapshot_json}",
    )
    if WEB_DEMO_HTML.is_file():
        print(f"  本地零依赖 Web 演示沙箱: {theme.cyan(str(WEB_DEMO_HTML))}")
        if open_web:
            webbrowser.open(WEB_DEMO_HTML.as_uri())

    return {
        "exit_code": exit_code,
        "output_xlsx": str(out_xlsx),
        "snapshot_json": str(snapshot_json),
        "total_ms": total_ms,
        "summary": snapshot["acts"]["audit"]["result"]["summary"],
        "verified_formulas": snapshot["acts"]["excel_export"]["verified_formulas"],
    }


def _parse_args(argv: Optional[Sequence[str]] = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="1-command 3-minute defense demo recorder for cn-einvoice-mcp (0% GPU)."
    )
    parser.add_argument(
        "--pace",
        type=float,
        default=0.0,
        help="Pause in seconds between acts for smooth video recording (e.g. --pace 1.2).",
    )
    parser.add_argument(
        "--interactive",
        action="store_true",
        help="Wait for Enter keypress between acts for live narration.",
    )
    parser.add_argument(
        "--fast",
        action="store_true",
        help="Run with zero pauses (equivalent to --pace 0).",
    )
    parser.add_argument(
        "--no-color",
        action="store_true",
        help="Disable ANSI color codes in terminal output.",
    )
    parser.add_argument(
        "--sample-dir",
        type=Path,
        default=None,
        help="Optional directory containing XML/OFD/PDF sample invoices.",
    )
    parser.add_argument(
        "--out-dir",
        type=Path,
        default=DEFAULT_OUT_DIR,
        help="Output directory for generated Excel ledger and JSON snapshot.",
    )
    parser.add_argument(
        "--open-web",
        action="store_true",
        help="Automatically open demo_playground/mcp_live_demo.html after finishing.",
    )
    return parser.parse_args(argv)


def main(argv: Optional[Sequence[str]] = None) -> int:
    args = _parse_args(argv)
    pace = 0.0 if args.fast else max(0.0, args.pace)
    result = run_defense_demo(
        sample_dir=args.sample_dir,
        out_dir=args.out_dir,
        pace=pace,
        interactive=args.interactive,
        use_color=not args.no_color,
        open_web=args.open_web,
    )
    return 0 if result["exit_code"] == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
