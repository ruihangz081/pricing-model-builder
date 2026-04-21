#!/usr/bin/env python3
"""
sanity_check.py — 用 Python 独立复算 base case，与 Excel 公式结果比对

用法：
  python sanity_check.py <xlsx_path> <config.json>

输出：
  JSON 报告，包含：
    - per_quote_breakdown: 每家报价每项的 Python 复算 vs Excel 值
    - totals: 综合笔均、综合费率、月度总成本
    - warnings: 异常提示（如费率超出 0.5% ~ 5% 合理区间）
    - mismatches: Python 与 Excel 公式结果不一致的单元格

此脚本是 Phase 5 的核心保险机制：Excel 公式容易写错，独立复算确保
交付给用户的数字是对的。
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

try:
    from openpyxl import load_workbook
except ImportError:
    print("ERROR: openpyxl not installed. Run: pip install openpyxl", file=sys.stderr)
    sys.exit(1)


def compute_base_case(config: dict) -> list[dict]:
    """Pure-Python computation of each quote's base case.

    Returns a list of dicts, one per quote, with breakdown + totals.
    """
    biz = config["business"]
    ic_scheme = config["ic_scheme"]

    N = biz["monthly_txns"]
    A = biz["avg_ticket"]
    GMV = N * A
    refund_rate = biz.get("refund_rate", 0)
    cb_rate = biz.get("chargeback_rate", 0)
    withdraw_count = biz.get("monthly_withdraw_count", 0)

    ic_rate = ic_scheme["ic_rate"]
    scheme_fee = ic_scheme["scheme_fee"]

    results = []

    for quote in config["quotes"]:
        # 阶梯切档
        if "tiers" in quote and quote["tiers"]:
            tier = None
            for t in quote["tiers"]:
                if t["gmv_lower"] <= GMV <= t["gmv_upper"]:
                    tier = t
                    break
            if tier is None:
                tier = quote["tiers"][-1]  # fallback 到最高档
            markup_pct = tier["markup_pct"]
            markup_fixed = tier["markup_fixed"]
            tier_name = tier["name"]
        else:
            markup_pct = quote.get("markup_pct", 0)
            markup_fixed = quote.get("markup_fixed", 0)
            tier_name = None

        breakdown = {
            "IC 成本": ic_rate * A,
            "Scheme 费": scheme_fee,
            "markup %": markup_pct * A,
            "markup fixed": markup_fixed,
        }

        per_txn = quote.get("per_txn_fees", {})
        if "gateway_fee" in per_txn:
            breakdown["Gateway Fee"] = per_txn["gateway_fee"]
        if "risk_3ds_fee" in per_txn:
            breakdown["Risk / 3DS"] = per_txn["risk_3ds_fee"]
        if "3ds_fee" in per_txn:
            breakdown["3DS Fee"] = per_txn["3ds_fee"]
        if "chargeback_alert" in per_txn:
            breakdown["Chargeback Alert"] = per_txn["chargeback_alert"]

        per_evt = quote.get("per_event_fees", {})
        if "refund_fee" in per_evt:
            if "refund_fee_mc" in per_evt and "mc_weight" in per_evt:
                mc_w = per_evt["mc_weight"]
                weighted = (1 - mc_w) * per_evt["refund_fee"] + mc_w * per_evt["refund_fee_mc"]
                breakdown["Refund 摊销"] = weighted * refund_rate
            else:
                breakdown["Refund 摊销"] = per_evt["refund_fee"] * refund_rate
        if "chargeback_fee" in per_evt:
            breakdown["Chargeback 摊销"] = per_evt["chargeback_fee"] * cb_rate
        if "chargeback_alert" in per_evt and "Chargeback Alert" not in breakdown:
            breakdown["Chargeback Alert"] = per_evt["chargeback_alert"]

        base_fees = quote.get("base_fees", {})
        if "monthly_fee" in base_fees:
            breakdown["月费摊销"] = base_fees["monthly_fee"] / N if N else 0
        if "withdraw_fee" in base_fees and withdraw_count:
            breakdown["提现费摊销"] = base_fees["withdraw_fee"] * withdraw_count / N if N else 0

        total_per_txn = sum(breakdown.values())
        rate = total_per_txn / A if A else 0
        monthly_total = total_per_txn * N

        results.append({
            "name": quote["name"],
            "tier": tier_name,
            "breakdown": breakdown,
            "total_per_txn": total_per_txn,
            "rate_pct": rate,
            "monthly_total_usd": monthly_total,
        })

    return results


def load_excel_totals(xlsx_path: str, quote_names: list[str]) -> dict:
    """Read computed cached values from Excel."""
    wb = load_workbook(xlsx_path, data_only=True)
    result = {}
    for name in quote_names:
        sheet_name = f"{name}_计算"
        if sheet_name not in wb.sheetnames:
            result[name] = {"error": f"Sheet '{sheet_name}' not found"}
            continue
        ws = wb[sheet_name]
        # 扫描 A 列找「综合笔均成本」和「综合笔均费率」
        total_val = None
        rate_val = None
        for row in ws.iter_rows(values_only=False):
            a_cell = row[0]
            if a_cell.value == "综合笔均成本 (USD)":
                total_val = ws[f"C{a_cell.row}"].value
            elif a_cell.value == "综合笔均费率 (%)":
                rate_val = ws[f"C{a_cell.row}"].value
        result[name] = {
            "total_per_txn": total_val,
            "rate_pct": rate_val,
        }
    return result


def format_report(python_results: list[dict], excel_results: dict, config: dict) -> dict:
    """Produce the final report dict."""
    report = {
        "business_context": {
            "monthly_txns": config["business"]["monthly_txns"],
            "avg_ticket": config["business"]["avg_ticket"],
            "monthly_gmv": config["business"]["monthly_txns"] * config["business"]["avg_ticket"],
        },
        "per_quote": [],
        "warnings": [],
    }

    for py_r in python_results:
        name = py_r["name"]
        xl_r = excel_results.get(name, {})

        py_total = py_r["total_per_txn"]
        py_rate = py_r["rate_pct"]
        xl_total = xl_r.get("total_per_txn")
        xl_rate = xl_r.get("rate_pct")

        entry = {
            "name": name,
            "tier": py_r.get("tier"),
            "breakdown": {k: round(v, 6) for k, v in py_r["breakdown"].items()},
            "python_total_per_txn": round(py_total, 6),
            "python_rate_pct": round(py_rate * 100, 4),
            "python_monthly_total_usd": round(py_r["monthly_total_usd"], 2),
            "excel_total_per_txn": round(xl_total, 6) if isinstance(xl_total, (int, float)) else xl_total,
            "excel_rate_pct": round(xl_rate * 100, 4) if isinstance(xl_rate, (int, float)) else xl_rate,
        }

        # 一致性检查
        if isinstance(xl_total, (int, float)) and isinstance(py_total, (int, float)):
            diff = abs(xl_total - py_total)
            if diff > 0.0001:
                report["warnings"].append(
                    f"⚠ {name} 综合笔均 Python={py_total:.6f} vs Excel={xl_total:.6f}，差异 {diff:.6f}"
                )
            entry["match"] = diff <= 0.0001
        else:
            entry["match"] = None
            report["warnings"].append(
                f"⚠ {name} Excel 值未缓存（可能需要先在 Excel 中打开保存一次让公式重算）"
            )

        # 合理性检查
        if py_rate < 0.005:
            report["warnings"].append(f"⚠ {name} 综合费率 {py_rate*100:.4f}% < 0.5%，请核对业务量与打码假设")
        elif py_rate > 0.05:
            report["warnings"].append(f"⚠ {name} 综合费率 {py_rate*100:.4f}% > 5%，请核对业务量与打码假设")

        report["per_quote"].append(entry)

    # 多份时加一个差异总结
    if len(python_results) >= 2:
        a, b = python_results[0], python_results[1]
        diff_per_txn = b["total_per_txn"] - a["total_per_txn"]
        diff_monthly = diff_per_txn * config["business"]["monthly_txns"]
        report["comparison"] = {
            "diff_per_txn_usd": round(diff_per_txn, 6),
            "diff_monthly_usd": round(diff_monthly, 2),
            "winner": a["name"] if diff_per_txn > 0 else b["name"],
        }

    return report


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("xlsx", help="Path to generated Excel model")
    parser.add_argument("config", help="Path to config JSON used to generate the model")
    args = parser.parse_args()

    with open(args.config, "r", encoding="utf-8") as f:
        config = json.load(f)

    # Python 复算
    python_results = compute_base_case(config)

    # 读 Excel 缓存值
    quote_names = [q["name"] for q in config["quotes"]]
    excel_results = load_excel_totals(args.xlsx, quote_names)

    # 报告
    report = format_report(python_results, excel_results, config)
    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
