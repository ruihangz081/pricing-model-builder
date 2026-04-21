#!/usr/bin/env python3
"""
parse_quote.py — 从报价单输入中提取结构化费用项清单

用法：
  python parse_quote.py inspect <xlsx_path>
      检查已有 Excel model 的结构（sheet 名、公式、样式），用作参考模板 inspect

  python parse_quote.py extract <file_path>
      从 PDF/Word/文本报价单中粗提取费用项（辅助 Phase 1）

输出：JSON 格式的费用项清单到 stdout，包含：
  - quote_name: 报价方名称
  - entity: 签约主体
  - patterns: 涉及的范式（A/B/C/D）
  - fees: 费用项列表 [{name, pattern, value, unit, note}]
  - tbd_items: 未注明/打码项列表

此脚本为辅助工具 —— Claude 可直接阅读报价单文本提取费用项，本脚本用于
需要处理大量费用项或结构化 Excel 模板时。
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path


def inspect_xlsx(path: str) -> dict:
    """Inspect an existing Excel model to understand its structure."""
    try:
        from openpyxl import load_workbook
    except ImportError:
        print("ERROR: openpyxl not installed. Run: pip install openpyxl", file=sys.stderr)
        sys.exit(1)

    wb = load_workbook(path, data_only=False)
    result = {
        "path": path,
        "sheets": [],
    }
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        sheet_info = {
            "name": sheet_name,
            "dimensions": ws.dimensions,
            "max_row": ws.max_row,
            "max_col": ws.max_column,
            "named_cells": [],
            "formula_cells": [],
        }
        for row in ws.iter_rows(values_only=False):
            for cell in row:
                if cell.value is None:
                    continue
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    sheet_info["formula_cells"].append({
                        "coord": cell.coordinate,
                        "formula": cell.value,
                    })
                elif isinstance(cell.value, str) and len(cell.value) > 0:
                    sheet_info["named_cells"].append({
                        "coord": cell.coordinate,
                        "text": cell.value,
                    })
        result["sheets"].append(sheet_info)
    return result


def extract_from_text(text: str) -> dict:
    """Heuristic extraction of fee items from plain text.

    This is a best-effort parser. Claude should verify the extracted
    items against the original quote document.
    """
    result = {
        "quote_name": None,
        "entity": None,
        "patterns": [],
        "fees": [],
        "tbd_items": [],
    }

    # 简单关键词识别
    lower = text.lower()

    # 识别范式
    if "ic++" in lower or "interchange++" in lower or "interchange plus" in lower:
        result["patterns"].append("A")
    if "blended" in lower or "混合费率" in text or "flat rate" in lower:
        result["patterns"].append("B")
    if "阶梯" in text or "tier" in lower or any(f"${m}m" in lower for m in ["3", "5", "10"]):
        result["patterns"].append("C")
    if "gateway" in lower or "网关" in text or "3ds" in lower or "chargeback" in lower or "拒付" in text:
        result["patterns"].append("D")

    # 识别常见费项
    fee_keywords = {
        "Gateway Fee": ["gateway fee", "gateway", "网关费"],
        "3DS Fee": ["3ds", "3d secure", "风险系统"],
        "Refund Fee": ["refund fee", "退款费", "退款手续费"],
        "Chargeback Fee": ["chargeback fee", "拒付费", "拒付处理费"],
        "Chargeback Alert": ["chargeback alert", "拒付预警"],
        "Monthly Fee": ["monthly fee", "月费", "monthly subscription"],
        "Withdraw Fee": ["withdraw fee", "提现费", "withdrawal"],
        "Setup Fee": ["setup fee", "集成", "integration support", "setup"],
        "Markup %": ["markup", "bps"],
    }

    for fee_name, kws in fee_keywords.items():
        for kw in kws:
            if kw in lower:
                # 找附近是否有「未注明」「TBD」「打码」
                idx = lower.find(kw)
                context = text[max(0, idx-50):idx+100]
                is_tbd = any(mark in context for mark in [
                    "未注明", "未注明具体数值", "TBD", "打码", "---", "[未注明]"
                ])
                fee_item = {
                    "name": fee_name,
                    "matched_keyword": kw,
                    "context": context.strip(),
                    "is_tbd": is_tbd,
                }
                result["fees"].append(fee_item)
                if is_tbd:
                    result["tbd_items"].append(fee_name)
                break

    # 识别机构名
    for brand in ["Airwallex", "PingPong", "Stripe", "Adyen", "Checkout", "Worldpay"]:
        if brand.lower() in lower:
            result["quote_name"] = brand
            break

    # 识别主体
    if "香港" in text or "hk entity" in lower or "hong kong" in lower:
        result["entity"] = "HK"
    elif "澳洲" in text or "australia" in lower or "au entity" in lower:
        result["entity"] = "AU"

    return result


def extract_from_file(path: str) -> dict:
    """Read a file and extract fee items."""
    p = Path(path)
    if not p.exists():
        print(f"ERROR: File not found: {path}", file=sys.stderr)
        sys.exit(1)

    suffix = p.suffix.lower()
    if suffix in {".txt", ".md"}:
        text = p.read_text(encoding="utf-8")
    elif suffix == ".pdf":
        # Claude 的 Read 工具原生支持 PDF，这里仅提示
        print(f"NOTE: For PDF, use Claude's Read tool directly. Falling back to plain text read.", file=sys.stderr)
        text = p.read_text(encoding="utf-8", errors="ignore")
    elif suffix in {".docx"}:
        try:
            from docx import Document
            doc = Document(str(p))
            text = "\n".join(para.text for para in doc.paragraphs)
        except ImportError:
            print("ERROR: python-docx not installed. Run: pip install python-docx", file=sys.stderr)
            sys.exit(1)
    elif suffix in {".xlsx", ".xls"}:
        return inspect_xlsx(str(p))
    else:
        print(f"ERROR: Unsupported file type: {suffix}", file=sys.stderr)
        sys.exit(1)

    return extract_from_text(text)


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    subparsers = parser.add_subparsers(dest="command", required=True)

    p_inspect = subparsers.add_parser("inspect", help="Inspect an existing Excel model")
    p_inspect.add_argument("path", help="Path to .xlsx file")

    p_extract = subparsers.add_parser("extract", help="Extract fee items from a quote file")
    p_extract.add_argument("path", help="Path to quote file (.pdf/.docx/.txt/.md/.xlsx)")

    args = parser.parse_args()

    if args.command == "inspect":
        result = inspect_xlsx(args.path)
    elif args.command == "extract":
        result = extract_from_file(args.path)

    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
