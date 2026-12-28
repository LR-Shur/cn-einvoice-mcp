"""Pure-stdlib MCP (Model Context Protocol) JSON-RPC 2.0 Server over stdio.

Wraps ``cn_einvoice_kit`` so AI agents (Qwen-Agent, Claude Desktop, Cursor,
OpenClaw, etc.) can offline-parse, deduplicate, audit, summarize, and export
China e-Invoices (数电票 XML / GB/T 33190 OFD / PDF) with zero cloud uploads.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
import traceback
from collections import defaultdict
from pathlib import Path
from typing import Any, BinaryIO, Callable, Dict, List, Optional, Sequence, Tuple

from cn_einvoice_mcp import __version__

SERVER_NAME = "cn-einvoice-mcp"
DEFAULT_PROTOCOL_VERSION = "2024-11-05"
SUPPORTED_PROTOCOL_VERSIONS = ("2024-11-05", "2025-03-26", "2025-06-18")

# JSON-RPC 2.0 standard error codes
ERR_PARSE_ERROR = -32700
ERR_INVALID_REQUEST = -32600
ERR_METHOD_NOT_FOUND = -32601
ERR_INVALID_PARAMS = -32602
ERR_INTERNAL_ERROR = -32603


# ---------------------------------------------------------------------------
# cn_einvoice_kit loader (supports pip install AND sibling workspace checkout)
# ---------------------------------------------------------------------------
def _ensure_cn_einvoice_kit() -> Any:
    """Import ``cn_einvoice_kit``, probing sibling repo paths if not pip-installed."""
    try:
        import cn_einvoice_kit  # type: ignore[import-not-found]

        return cn_einvoice_kit
    except ImportError:
        pass

    candidate_srcs: List[Path] = []
    env_src = os.environ.get("CN_EINVOICE_KIT_SRC", "").strip()
    if env_src:
        candidate_srcs.append(Path(env_src))

    here = Path(__file__).resolve()
    for parent in list(here.parents)[:6]:
        candidate_srcs.append(parent / "OpenSource_cn-einvoice-kit" / "src")
        candidate_srcs.append(parent / "cn-einvoice-kit" / "src")

    for cand in candidate_srcs:
        if (cand / "cn_einvoice_kit" / "__init__.py").is_file():
            cand_str = str(cand)
            if cand_str not in sys.path:
                sys.path.insert(0, cand_str)
            import cn_einvoice_kit  # type: ignore[import-not-found]

            return cn_einvoice_kit

    raise ImportError(
        "Unable to import 'cn_einvoice_kit'. Install it via "
        "'pip install -e path/to/OpenSource_cn-einvoice-kit' or set "
        "the CN_EINVOICE_KIT_SRC environment variable."
    )


_KIT = _ensure_cn_einvoice_kit()


# ---------------------------------------------------------------------------
# Domain helpers for MCP tools
# ---------------------------------------------------------------------------
_CATEGORY_RE = re.compile(r"^\*([^*]{1,40})\*")


def _extract_expense_category(record: Any) -> str:
    """Extract standardized Chinese tax category from '*分类*品名' notation."""
    candidates: List[str] = []
    if getattr(record, "main_item", ""):
        candidates.append(record.main_item)
    for item in getattr(record, "items", []) or []:
        if getattr(item, "name", ""):
            candidates.append(item.name)

    for text in candidates:
        m = _CATEGORY_RE.search(text.strip())
        if m:
            cat = m.group(1).strip()
            if cat:
                return cat
    return "未分类"


def _is_deductible_vat_special(record: Any) -> bool:
    """Check whether invoice is a VAT special invoice eligible for input tax deduction."""
    inv_type = (getattr(record, "invoice_type", "") or "").strip()
    return "专用发票" in inv_type or "专票" in inv_type


def _invoice_number_key(record: Any) -> str:
    inv_num = (getattr(record, "invoice_number", "") or "").strip()
    if not inv_num:
        return ""
    if len(inv_num) >= 20:
        return inv_num
    inv_code = (getattr(record, "invoice_code", "") or "").strip()
    return f"{inv_code}:{inv_num}" if inv_code else inv_num


def _require_str(args: Dict[str, Any], key: str, allow_empty: bool = False) -> str:
    if key not in args or args[key] is None:
        if allow_empty:
            return ""
        raise ValueError(f"Missing required string argument: '{key}'")
    val = args[key]
    if not isinstance(val, str):
        raise ValueError(f"Argument '{key}' must be a string, got {type(val).__name__}")
    val = val.strip()
    if not val and not allow_empty:
        raise ValueError(f"Argument '{key}' must not be empty")
    return val


def _optional_bool(args: Dict[str, Any], key: str, default: bool) -> bool:
    if key not in args or args[key] is None:
        return default
    val = args[key]
    if not isinstance(val, bool):
        raise ValueError(f"Argument '{key}' must be a boolean, got {type(val).__name__}")
    return val


def _resolve_folder(folder_path: str) -> Path:
    path = Path(folder_path).expanduser()
    if not path.exists():
        raise FileNotFoundError(f"Folder path does not exist: {folder_path}")
    if not path.is_dir():
        raise NotADirectoryError(f"Expected a directory path, got file: {folder_path}")
    return path.resolve()


# ---------------------------------------------------------------------------
# Tool implementations (5 core tools)
# ---------------------------------------------------------------------------
def tool_parse_invoice_file(args: Dict[str, Any]) -> Dict[str, Any]:
    file_path = _require_str(args, "file_path")
    path = Path(file_path).expanduser()
    if not path.exists():
        raise FileNotFoundError(f"Invoice file does not exist: {file_path}")
    if not path.is_file():
        raise IsADirectoryError(f"Expected a single file path, got directory: {file_path}")

    record = _KIT.parse_invoice(path)
    # Run single-record math check so callers immediately know if amounts reconcile
    summary = _KIT.audit_invoices([record])
    return {
        "file_path": str(path.resolve()),
        "expense_category": _extract_expense_category(record),
        "is_deductible_vat_special": _is_deductible_vat_special(record),
        "invoice": record.to_dict(),
        "single_file_audit": {
            "status": record.status,
            "is_math_valid": record.is_math_valid,
            "is_red_invoice": record.is_red_invoice,
            "warnings": list(record.warnings),
            "parse_error_count": summary.parse_error_count,
        },
    }


def tool_audit_invoice_folder(args: Dict[str, Any]) -> Dict[str, Any]:
    folder_path = _require_str(args, "folder_path")
    expected_buyer = _require_str(args, "expected_buyer", allow_empty=True)
    recursive = _optional_bool(args, "recursive", True)

    folder = _resolve_folder(folder_path)
    records = _KIT.parse_folder(folder, recursive=recursive)
    summary = _KIT.audit_invoices(records, expected_buyer=expected_buyer)

    anomalies: List[Dict[str, Any]] = []
    for rec in records:
        if rec.status != _KIT.STATUS_OK or rec.warnings:
            anomalies.append(
                {
                    "file_name": rec.file_name,
                    "source_file": rec.source_file,
                    "source_format": rec.source_format,
                    "status": rec.status,
                    "invoice_number": rec.invoice_number,
                    "seller_name": rec.seller_name,
                    "buyer_name": rec.buyer_name,
                    "total_amount": round(rec.total_amount, 2),
                    "warnings": list(rec.warnings),
                }
            )

    return {
        "folder_path": str(folder),
        "expected_buyer": expected_buyer,
        "recursive": recursive,
        "summary": summary.to_dict(),
        "anomalies": anomalies,
        "invoices": [rec.to_dict() for rec in records],
    }


def tool_export_reimbursement_excel(args: Dict[str, Any]) -> Dict[str, Any]:
    folder_path = _require_str(args, "folder_path")
    output_xlsx = _require_str(args, "output_xlsx")
    expected_buyer = _require_str(args, "expected_buyer", allow_empty=True)
    recursive = _optional_bool(args, "recursive", True)

    folder = _resolve_folder(folder_path)
    out_path = Path(output_xlsx).expanduser()
    if out_path.suffix.lower() != ".xlsx":
        raise ValueError(f"output_xlsx must end with '.xlsx', got: {output_xlsx}")

    records = _KIT.parse_folder(folder, recursive=recursive)
    summary = _KIT.audit_invoices(records, expected_buyer=expected_buyer)
    saved_path = _KIT.export_excel(records, out_path, summary=summary)

    return {
        "folder_path": str(folder),
        "output_xlsx": str(saved_path),
        "file_size_bytes": saved_path.stat().st_size,
        "expected_buyer": expected_buyer,
        "sheets": ["发票明细汇总", "审计与异常汇总"],
        "formula_features": [
            "Gross totals (=SUM) on Sheet 1",
            "Deduplicated reimbursable totals (=SUMIF excluding 重复发票) on Sheet 1",
            "Format breakdown totals (=SUM) on Sheet 2",
        ],
        "summary": summary.to_dict(),
    }


def tool_detect_duplicate_invoices(args: Dict[str, Any]) -> Dict[str, Any]:
    folder_path = _require_str(args, "folder_path")
    recursive = _optional_bool(args, "recursive", True)

    folder = _resolve_folder(folder_path)
    records = _KIT.parse_folder(folder, recursive=recursive)
    summary = _KIT.audit_invoices(records)

    seen_numbers: Dict[str, Any] = {}
    seen_hashes: Dict[str, Any] = {}
    duplicate_pairs: List[Dict[str, Any]] = []
    exact_sha256_clones = 0
    cross_format_duplicates = 0

    for rec in records:
        if rec.parse_error:
            continue

        num_key = _invoice_number_key(rec)
        num_first = seen_numbers.get(num_key) if num_key else None
        hash_first = seen_hashes.get(rec.sha256) if rec.sha256 else None

        if num_first is not None or hash_first is not None:
            orig = num_first or hash_first
            sha_match = hash_first is not None
            num_match = num_first is not None
            is_cross_fmt = orig.source_format != rec.source_format

            if sha_match:
                exact_sha256_clones += 1
            if num_match and is_cross_fmt:
                cross_format_duplicates += 1

            if num_match and sha_match:
                match_type = "invoice_number_and_sha256_clone"
            elif sha_match:
                match_type = "sha256_clone"
            elif is_cross_fmt:
                match_type = "invoice_number_cross_format"
            else:
                match_type = "invoice_number_same_format"

            duplicate_pairs.append(
                {
                    "match_type": match_type,
                    "invoice_number": rec.invoice_number,
                    "seller_name": rec.seller_name,
                    "issue_date": rec.issue_date,
                    "total_amount": round(rec.total_amount, 2),
                    "original_file": orig.file_name,
                    "original_path": orig.source_file,
                    "original_format": orig.source_format,
                    "duplicate_file": rec.file_name,
                    "duplicate_path": rec.source_file,
                    "duplicate_format": rec.source_format,
                    "sha256_match": sha_match,
                    "sha256": rec.sha256,
                    "reason": "；".join(rec.warnings),
                }
            )
        else:
            if num_key:
                seen_numbers[num_key] = rec
            if rec.sha256:
                seen_hashes[rec.sha256] = rec

    amount_saved = round(sum(pair["total_amount"] for pair in duplicate_pairs), 2)

    return {
        "folder_path": str(folder),
        "total_files_scanned": summary.total_files,
        "duplicate_count": len(duplicate_pairs),
        "cross_format_duplicate_count": cross_format_duplicates,
        "exact_sha256_clone_count": exact_sha256_clones,
        "amount_saved_cny": amount_saved,
        "duplicate_pairs": duplicate_pairs,
    }


def tool_summarize_tax_by_category(args: Dict[str, Any]) -> Dict[str, Any]:
    folder_path = _require_str(args, "folder_path")
    expected_buyer = _require_str(args, "expected_buyer", allow_empty=True)
    include_duplicates = _optional_bool(args, "include_duplicates", False)
    recursive = _optional_bool(args, "recursive", True)

    folder = _resolve_folder(folder_path)
    records = _KIT.parse_folder(folder, recursive=recursive)
    summary = _KIT.audit_invoices(records, expected_buyer=expected_buyer)

    cat_buckets: Dict[str, Dict[str, Any]] = defaultdict(
        lambda: {
            "category": "",
            "invoice_count": 0,
            "red_invoice_count": 0,
            "amount_excl_tax": 0.0,
            "tax_amount": 0.0,
            "deductible_tax_amount": 0.0,
            "non_deductible_tax_amount": 0.0,
            "total_amount": 0.0,
            "sellers": set(),
            "files": [],
        }
    )
    seller_buckets: Dict[str, Dict[str, Any]] = defaultdict(
        lambda: {
            "seller_name": "",
            "seller_tax_id": "",
            "invoice_count": 0,
            "red_invoice_count": 0,
            "amount_excl_tax": 0.0,
            "tax_amount": 0.0,
            "deductible_tax_amount": 0.0,
            "total_amount": 0.0,
            "categories": set(),
        }
    )

    included_count = 0
    excluded_duplicates = 0
    excluded_parse_errors = 0
    math_mismatch_included = 0
    tot_excl = 0.0
    tot_tax = 0.0
    tot_deductible_tax = 0.0
    tot_non_deductible_tax = 0.0
    tot_amount = 0.0

    for rec in records:
        if rec.parse_error:
            excluded_parse_errors += 1
            continue
        if rec.is_duplicate and not include_duplicates:
            excluded_duplicates += 1
            continue

        included_count += 1
        if not rec.is_math_valid:
            math_mismatch_included += 1

        category = _extract_expense_category(rec)
        seller = rec.seller_name or "未知销售方"
        is_deductible = _is_deductible_vat_special(rec)
        ded_tax = rec.tax_amount if is_deductible else 0.0
        non_ded_tax = 0.0 if is_deductible else rec.tax_amount

        tot_excl = round(tot_excl + rec.amount_excl_tax, 2)
        tot_tax = round(tot_tax + rec.tax_amount, 2)
        tot_deductible_tax = round(tot_deductible_tax + ded_tax, 2)
        tot_non_deductible_tax = round(tot_non_deductible_tax + non_ded_tax, 2)
        tot_amount = round(tot_amount + rec.total_amount, 2)

        cb = cat_buckets[category]
        cb["category"] = category
        cb["invoice_count"] += 1
        if rec.is_red_invoice:
            cb["red_invoice_count"] += 1
        cb["amount_excl_tax"] = round(cb["amount_excl_tax"] + rec.amount_excl_tax, 2)
        cb["tax_amount"] = round(cb["tax_amount"] + rec.tax_amount, 2)
        cb["deductible_tax_amount"] = round(cb["deductible_tax_amount"] + ded_tax, 2)
        cb["non_deductible_tax_amount"] = round(cb["non_deductible_tax_amount"] + non_ded_tax, 2)
        cb["total_amount"] = round(cb["total_amount"] + rec.total_amount, 2)
        cb["sellers"].add(seller)
        cb["files"].append(rec.file_name)

        sb = seller_buckets[seller]
        sb["seller_name"] = seller
        if rec.seller_tax_id and not sb["seller_tax_id"]:
            sb["seller_tax_id"] = rec.seller_tax_id
        sb["invoice_count"] += 1
        if rec.is_red_invoice:
            sb["red_invoice_count"] += 1
        sb["amount_excl_tax"] = round(sb["amount_excl_tax"] + rec.amount_excl_tax, 2)
        sb["tax_amount"] = round(sb["tax_amount"] + rec.tax_amount, 2)
        sb["deductible_tax_amount"] = round(sb["deductible_tax_amount"] + ded_tax, 2)
        sb["total_amount"] = round(sb["total_amount"] + rec.total_amount, 2)
        sb["categories"].add(category)

    by_category = []
    for entry in sorted(cat_buckets.values(), key=lambda x: x["total_amount"], reverse=True):
        entry_copy = dict(entry)
        entry_copy["sellers"] = sorted(entry["sellers"])
        by_category.append(entry_copy)

    by_seller = []
    for entry in sorted(seller_buckets.values(), key=lambda x: x["total_amount"], reverse=True):
        entry_copy = dict(entry)
        entry_copy["categories"] = sorted(entry["categories"])
        by_seller.append(entry_copy)

    return {
        "folder_path": str(folder),
        "expected_buyer": expected_buyer,
        "include_duplicates": include_duplicates,
        "totals": {
            "total_files_scanned": summary.total_files,
            "included_invoice_count": included_count,
            "excluded_duplicate_count": excluded_duplicates,
            "excluded_parse_error_count": excluded_parse_errors,
            "math_mismatch_warning_count": math_mismatch_included,
            "amount_excl_tax": tot_excl,
            "tax_amount": tot_tax,
            "deductible_vat_tax": tot_deductible_tax,
            "non_deductible_vat_tax": tot_non_deductible_tax,
            "total_amount": tot_amount,
        },
        "by_category": by_category,
        "by_seller": by_seller,
    }


# ---------------------------------------------------------------------------
# Tool & Resource Registry
# ---------------------------------------------------------------------------
TOOL_SPECS: List[Dict[str, Any]] = [
    {
        "name": "parse_invoice_file",
        "description": (
            "Parse a single China e-Invoice file (.xml / .ofd / .pdf) completely offline "
            "and return structured JSON fields (invoice number, issue date, buyer/seller "
            "names & tax IDs, amounts, line items, red-ink flag, SHA-256, and math check)."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "file_path": {
                    "type": "string",
                    "description": "Absolute or relative path to a single .xml, .ofd, or .pdf invoice file.",
                }
            },
            "required": ["file_path"],
            "additionalProperties": False,
        },
    },
    {
        "name": "audit_invoice_folder",
        "description": (
            "Batch parse and financially audit all .xml / .ofd / .pdf China e-Invoices in a folder. "
            "Detects cross-format duplicates, SHA-256 clones, trial-balance math mismatches, "
            "red-ink credit notes, non-invoice files, and optional buyer title mismatches."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "folder_path": {
                    "type": "string",
                    "description": "Directory containing mixed XML / OFD / PDF e-invoice files.",
                },
                "expected_buyer": {
                    "type": "string",
                    "default": "",
                    "description": "Optional expected buyer company name for title consistency checking.",
                },
                "recursive": {
                    "type": "boolean",
                    "default": True,
                    "description": "Whether to recursively scan subdirectories (default: true).",
                },
            },
            "required": ["folder_path"],
            "additionalProperties": False,
        },
    },
    {
        "name": "export_reimbursement_excel",
        "description": (
            "Parse and audit an invoice folder, then generate a styled 2-sheet reimbursement "
            "Excel workbook (.xlsx) with real =SUM() / =SUMIF() formulas, text-formatted "
            "20-digit invoice numbers, anomaly highlights, and an audit summary sheet."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "folder_path": {
                    "type": "string",
                    "description": "Directory containing XML / OFD / PDF e-invoices.",
                },
                "output_xlsx": {
                    "type": "string",
                    "description": "Destination path for the generated .xlsx workbook.",
                },
                "expected_buyer": {
                    "type": "string",
                    "default": "",
                    "description": "Optional expected buyer company name for title consistency checking.",
                },
                "recursive": {
                    "type": "boolean",
                    "default": True,
                    "description": "Whether to recursively scan subdirectories (default: true).",
                },
            },
            "required": ["folder_path", "output_xlsx"],
            "additionalProperties": False,
        },
    },
    {
        "name": "detect_duplicate_invoices",
        "description": (
            "Focused duplicate reimbursement and byte-identical SHA-256 clone detector across "
            "mixed XML / OFD / PDF files. Returns exact original-vs-duplicate pairs and total "
            "CNY amount saved by blocking duplicate submissions."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "folder_path": {
                    "type": "string",
                    "description": "Directory containing XML / OFD / PDF e-invoices.",
                },
                "recursive": {
                    "type": "boolean",
                    "default": True,
                    "description": "Whether to recursively scan subdirectories (default: true).",
                },
            },
            "required": ["folder_path"],
            "additionalProperties": False,
        },
    },
    {
        "name": "summarize_tax_by_category",
        "description": (
            "Aggregate spend, tax amount, and deductible VAT special-invoice tax by standardized "
            "Chinese tax expense category (*Category*Item) and by seller for instant AI financial reporting."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "folder_path": {
                    "type": "string",
                    "description": "Directory containing XML / OFD / PDF e-invoices.",
                },
                "expected_buyer": {
                    "type": "string",
                    "default": "",
                    "description": "Optional expected buyer company name.",
                },
                "include_duplicates": {
                    "type": "boolean",
                    "default": False,
                    "description": "Include duplicate invoices in totals (default: false to avoid double counting).",
                },
                "recursive": {
                    "type": "boolean",
                    "default": True,
                    "description": "Whether to recursively scan subdirectories (default: true).",
                },
            },
            "required": ["folder_path"],
            "additionalProperties": False,
        },
    },
]

TOOL_HANDLERS: Dict[str, Callable[[Dict[str, Any]], Dict[str, Any]]] = {
    "parse_invoice_file": tool_parse_invoice_file,
    "audit_invoice_folder": tool_audit_invoice_folder,
    "export_reimbursement_excel": tool_export_reimbursement_excel,
    "detect_duplicate_invoices": tool_detect_duplicate_invoices,
    "summarize_tax_by_category": tool_summarize_tax_by_category,
}

RESOURCE_SPECS: List[Dict[str, Any]] = [
    {
        "uri": "einvoice://docs/schema",
        "name": "China e-Invoice Audit Schema & Status Codes",
        "description": "Field dictionary and audit status definitions returned by cn-einvoice-mcp tools.",
        "mimeType": "application/json",
    },
    {
        "uri": "einvoice://docs/workflow",
        "name": "Recommended Agent Reimbursement Audit Workflow",
        "description": "Step-by-step guide for AI agents auditing Chinese XML/OFD/PDF reimbursement folders.",
        "mimeType": "text/markdown",
    },
]

RESOURCE_CONTENTS: Dict[str, Tuple[str, str]] = {
    "einvoice://docs/schema": (
        "application/json",
        json.dumps(
            {
                "supported_formats": ["XML", "OFD", "PDF"],
                "status_codes": {
                    "OK": "Passed parsing, deduplication, math trial balance, and buyer check",
                    "DUPLICATE": "Duplicate invoice number across formats or identical SHA-256 clone",
                    "MATH_MISMATCH": "|amount_excl_tax + tax_amount - total_amount| > 0.02 CNY",
                    "BUYER_MISMATCH": "Buyer name does not contain expected_buyer",
                    "PARSE_ERROR": "Unreadable, empty, encrypted, or non-invoice document",
                },
                "kit_version": getattr(_KIT, "__version__", "unknown"),
                "server_version": __version__,
            },
            ensure_ascii=False,
            indent=2,
        ),
    ),
    "einvoice://docs/workflow": (
        "text/markdown",
        "# cn-einvoice-mcp Recommended Agent Workflow\n\n"
        "1. Call `audit_invoice_folder(folder_path, expected_buyer)` to inspect all invoices and anomalies.\n"
        "2. Call `detect_duplicate_invoices(folder_path)` to list exact duplicate pairs and blocked CNY amount.\n"
        "3. Call `summarize_tax_by_category(folder_path)` to generate category & deductible VAT summaries.\n"
        "4. Call `export_reimbursement_excel(folder_path, output_xlsx, expected_buyer)` to produce a formula-driven `.xlsx` ledger.\n"
        "5. For single-file inspection, call `parse_invoice_file(file_path)`.\n",
    ),
}


# ---------------------------------------------------------------------------
# MCP JSON-RPC 2.0 Protocol Engine
# ---------------------------------------------------------------------------
class MCPServer:
    """Stateless-friendly JSON-RPC 2.0 MCP Server over stdio."""

    def __init__(self) -> None:
        self.initialized = False
        self.client_info: Dict[str, Any] = {}
        self.protocol_version = DEFAULT_PROTOCOL_VERSION

    @staticmethod
    def _ok(req_id: Any, result: Dict[str, Any]) -> Dict[str, Any]:
        return {"jsonrpc": "2.0", "id": req_id, "result": result}

    @staticmethod
    def _error(req_id: Any, code: int, message: str, data: Optional[Any] = None) -> Dict[str, Any]:
        err: Dict[str, Any] = {"code": code, "message": message}
        if data is not None:
            err["data"] = data
        return {"jsonrpc": "2.0", "id": req_id, "error": err}

    def handle_message(self, message: Any) -> Optional[Dict[str, Any]]:
        """Dispatch a single decoded JSON-RPC 2.0 object. Returns None for notifications."""
        if not isinstance(message, dict):
            return self._error(None, ERR_INVALID_REQUEST, "JSON-RPC message must be a JSON object")

        if message.get("jsonrpc") != "2.0":
            return self._error(
                message.get("id"),
                ERR_INVALID_REQUEST,
                "Unsupported or missing jsonrpc version; expected '2.0'",
            )

        method = message.get("method")
        if not isinstance(method, str) or not method:
            return self._error(
                message.get("id"),
                ERR_INVALID_REQUEST,
                "Missing or invalid 'method' field",
            )

        has_id = "id" in message
        req_id = message.get("id")
        params = message.get("params")
        if params is None:
            params = {}
        elif not isinstance(params, dict):
            if not has_id:
                return None
            return self._error(req_id, ERR_INVALID_PARAMS, "'params' must be a JSON object")

        # Notifications carry no id and must NOT receive a response per JSON-RPC 2.0
        if not has_id or method.startswith("notifications/"):
            if method == "notifications/initialized":
                self.initialized = True
            return None

        try:
            if method == "initialize":
                return self._handle_initialize(req_id, params)
            if method == "ping":
                return self._ok(req_id, {})
            if method == "tools/list":
                return self._ok(req_id, {"tools": TOOL_SPECS})
            if method == "tools/call":
                return self._handle_tools_call(req_id, params)
            if method == "resources/list":
                return self._ok(req_id, {"resources": RESOURCE_SPECS})
            if method == "resources/read":
                return self._handle_resources_read(req_id, params)
            if method == "prompts/list":
                return self._ok(req_id, {"prompts": []})

            return self._error(req_id, ERR_METHOD_NOT_FOUND, f"Method not found: {method}")
        except Exception as exc:
            return self._error(
                req_id,
                ERR_INTERNAL_ERROR,
                f"Internal server error: {exc}",
                data=traceback.format_exc(limit=3),
            )

    def _handle_initialize(self, req_id: Any, params: Dict[str, Any]) -> Dict[str, Any]:
        requested = params.get("protocolVersion")
        if isinstance(requested, str) and requested in SUPPORTED_PROTOCOL_VERSIONS:
            self.protocol_version = requested
        else:
            self.protocol_version = DEFAULT_PROTOCOL_VERSION

        client_info = params.get("clientInfo")
        if isinstance(client_info, dict):
            self.client_info = client_info

        return self._ok(
            req_id,
            {
                "protocolVersion": self.protocol_version,
                "capabilities": {
                    "tools": {"listChanged": False},
                    "resources": {"subscribe": False, "listChanged": False},
                },
                "serverInfo": {
                    "name": SERVER_NAME,
                    "version": __version__,
                },
                "instructions": (
                    "Offline China e-Invoice (数电票 XML / OFD / PDF) parser, auditor, "
                    "duplicate detector, tax categorizer, and Excel exporter. "
                    "All files are processed 100% locally with zero network uploads."
                ),
            },
        )

    def _handle_tools_call(self, req_id: Any, params: Dict[str, Any]) -> Dict[str, Any]:
        name = params.get("name")
        if not isinstance(name, str) or name not in TOOL_HANDLERS:
            return self._error(req_id, ERR_INVALID_PARAMS, f"Unknown tool: {name!r}")

        arguments = params.get("arguments")
        if arguments is None:
            arguments = {}
        if not isinstance(arguments, dict):
            return self._error(req_id, ERR_INVALID_PARAMS, "Tool 'arguments' must be a JSON object")

        handler = TOOL_HANDLERS[name]
        try:
            payload = handler(arguments)
            text = json.dumps(payload, ensure_ascii=False, indent=2)
            return self._ok(
                req_id,
                {
                    "content": [{"type": "text", "text": text}],
                    "isError": False,
                },
            )
        except Exception as exc:
            err_payload = {
                "error": str(exc),
                "error_type": type(exc).__name__,
                "tool": name,
            }
            return self._ok(
                req_id,
                {
                    "content": [
                        {
                            "type": "text",
                            "text": json.dumps(err_payload, ensure_ascii=False, indent=2),
                        }
                    ],
                    "isError": True,
                },
            )

    def _handle_resources_read(self, req_id: Any, params: Dict[str, Any]) -> Dict[str, Any]:
        uri = params.get("uri")
        if not isinstance(uri, str) or uri not in RESOURCE_CONTENTS:
            return self._error(req_id, ERR_INVALID_PARAMS, f"Unknown resource URI: {uri!r}")
        mime_type, content_text = RESOURCE_CONTENTS[uri]
        return self._ok(
            req_id,
            {
                "contents": [
                    {
                        "uri": uri,
                        "mimeType": mime_type,
                        "text": content_text,
                    }
                ]
            },
        )

    def serve_stdio(
        self,
        in_stream: Optional[BinaryIO] = None,
        out_stream: Optional[BinaryIO] = None,
    ) -> int:
        """Run the newline-delimited JSON-RPC 2.0 loop on binary UTF-8 stdio streams."""
        reader = in_stream if in_stream is not None else sys.stdin.buffer
        writer = out_stream if out_stream is not None else sys.stdout.buffer

        while True:
            raw_line = reader.readline()
            if not raw_line:
                break
            stripped = raw_line.strip()
            if not stripped:
                continue

            try:
                decoded = stripped.decode("utf-8")
                message = json.loads(decoded)
            except (UnicodeDecodeError, json.JSONDecodeError) as exc:
                response = self._error(None, ERR_PARSE_ERROR, f"Invalid JSON payload: {exc}")
            else:
                response = self.handle_message(message)

            if response is not None:
                encoded = (json.dumps(response, ensure_ascii=False, separators=(",", ":")) + "\n").encode("utf-8")
                writer.write(encoded)
                writer.flush()

        return 0


def _build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="cn-einvoice-mcp",
        description="Stdio MCP Server for offline China e-Invoice (XML / OFD / PDF) parsing and auditing.",
    )
    parser.add_argument(
        "-V",
        "--version",
        action="version",
        version=f"%(prog)s {__version__}",
    )
    return parser


def main(argv: Optional[Sequence[str]] = None) -> int:
    _build_arg_parser().parse_args(argv)
    server = MCPServer()
    return server.serve_stdio()


if __name__ == "__main__":
    raise SystemExit(main())
