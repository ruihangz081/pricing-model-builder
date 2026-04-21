#!/usr/bin/env python3
"""
build_model.py — 生成 pricing model Excel 工作簿

用法：
  python build_model.py <config.json> [--output <path>]

config.json 结构：
  {
    "business": {
      "monthly_txns": 1000000,
      "avg_ticket": 50,
      "refund_rate": 0.02,
      "chargeback_rate": 0.001,
      "monthly_withdraw_count": 4
    },
    "ic_scheme": {
      "ic_rate": 0.01,
      "scheme_fee": 0.15
    },
    "quotes": [
      {
        "name": "Airwallex",
        "entity": "AU",
        "tiers": [                           // 若无阶梯则省略
          {"name": "T1", "gmv_lower": 0, "gmv_upper": 3000000, "markup_pct": 0.0025, "markup_fixed": 0},
          {"name": "T2", "gmv_lower": 3000000, "gmv_upper": 5000000, "markup_pct": 0.0022, "markup_fixed": 0}
          ...
        ],
        "markup_pct": 0.0025,                // 无阶梯时使用
        "markup_fixed": 0.10,                // 无阶梯时使用
        "per_txn_fees": {                    // Pattern D 项（可选）
          "gateway_fee": 0.10,
          "risk_3ds_fee": 0.05
        },
        "per_event_fees": {                  // 按事件率摊销（可选）
          "refund_fee": 0.30,
          "refund_fee_mc": 0.50,             // 可选，有区分卡组时
          "mc_weight": 0.3,                  // 可选
          "chargeback_fee": 15,
          "chargeback_alert": 0
        },
        "base_fees": {                       // Pattern D 月度项（可选）
          "monthly_fee": 0,
          "withdraw_fee": 0,
          "setup_fee": 0
        },
        "notes": {
          "gateway_fee": "报价单未注明，假设值"
          ...
        }
      },
      ...
    ],
    "scenario": null                         // 单份时可填 "base_opt_pes" 或 "benchmark"
  }
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

try:
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("ERROR: openpyxl not installed. Run: pip install openpyxl", file=sys.stderr)
    sys.exit(1)


# ---- 样式常量 ----
YELLOW = PatternFill("solid", fgColor="FFF2CC")
BLUE_HDR = PatternFill("solid", fgColor="D9E1F2")
GREEN_OUT = PatternFill("solid", fgColor="E2EFDA")
GREY_CALC = PatternFill("solid", fgColor="F2F2F2")
ORANGE_BASE = PatternFill("solid", fgColor="FCE4D6")
BOLD = Font(bold=True)
ITALIC = Font(italic=True, color="595959")
THIN = Side(border_style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

# Sensitivity 表的固定维度
MARKUP_PCTS = [0.0010, 0.0015, 0.0020, 0.0025, 0.0030, 0.0035, 0.0040, 0.0045]
MARKUP_FIXES = [0.00, 0.05, 0.10, 0.15, 0.20, 0.25, 0.30, 0.40, 0.50, 0.60]


def set_col_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def yellow_input(ws, coord, value, note=None, note_col=None):
    ws[coord] = value
    ws[coord].fill = YELLOW
    ws[coord].border = BOX
    if note and note_col:
        ws[note_col] = note
        ws[note_col].font = ITALIC


def build_assumptions_sheet(wb, config):
    """Build the central Assumptions sheet; returns dict of cell references for formulas."""
    ws = wb.create_sheet("Assumptions")
    ws["A1"] = "核心假设 / Assumptions"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = "黄色单元格为可调输入；灰色为引用/计算；其他为说明"
    ws["A2"].font = ITALIC

    refs = {}  # 记录每个假设项的 Excel 地址

    # ----- 业务量 -----
    ws["A4"] = "【业务量级（月度）】"
    ws["A4"].font = BOLD
    ws["A4"].fill = BLUE_HDR

    biz = config["business"]
    row = 5
    ws[f"A{row}"] = "月交易笔数 N"
    yellow_input(ws, f"B{row}", biz["monthly_txns"], "例：100 万笔/月", f"C{row}")
    refs["monthly_txns"] = f"Assumptions!$B${row}"
    row += 1

    ws[f"A{row}"] = "笔均金额 A (USD)"
    yellow_input(ws, f"B{row}", biz["avg_ticket"], "按商户实际客单价填", f"C{row}")
    refs["avg_ticket"] = f"Assumptions!$B${row}"
    row += 1

    ws[f"A{row}"] = "月 GMV (USD)"
    ws[f"B{row}"] = f"={refs['monthly_txns']}*{refs['avg_ticket']}"
    ws[f"B{row}"].fill = GREY_CALC
    refs["monthly_gmv"] = f"Assumptions!$B${row}"
    row += 1

    if "refund_rate" in biz:
        ws[f"A{row}"] = "月退款率 (%)"
        yellow_input(ws, f"B{row}", biz["refund_rate"], "用于折算退款笔数", f"C{row}")
        refs["refund_rate"] = f"Assumptions!$B${row}"
        row += 1

    if "chargeback_rate" in biz:
        ws[f"A{row}"] = "月拒付率 (%)"
        yellow_input(ws, f"B{row}", biz["chargeback_rate"], "用于折算拒付笔数", f"C{row}")
        refs["chargeback_rate"] = f"Assumptions!$B${row}"
        row += 1

    if "monthly_withdraw_count" in biz:
        ws[f"A{row}"] = "月提现/结算次数"
        yellow_input(ws, f"B{row}", biz["monthly_withdraw_count"], "每周 1 次 ≈ 4 次/月", f"C{row}")
        refs["withdraw_count"] = f"Assumptions!$B${row}"
        row += 1

    # ----- IC / Scheme -----
    row += 1
    ws[f"A{row}"] = "【IC / Scheme 假设（透传成本）】"
    ws[f"A{row}"].font = BOLD
    ws[f"A{row}"].fill = BLUE_HDR
    row += 1

    ic = config["ic_scheme"]
    ws[f"A{row}"] = "IC 费率 (%)"
    yellow_input(ws, f"B{row}", ic["ic_rate"], "Visa 0.65~1.37% / MC 0.15~1.85%；取 1.0% 中档", f"C{row}")
    ws[f"B{row}"].number_format = "0.0000%"
    refs["ic_rate"] = f"Assumptions!$B${row}"
    row += 1

    ws[f"A{row}"] = "Scheme 费 (USD/笔)"
    yellow_input(ws, f"B{row}", ic["scheme_fee"], "Visa 0.047~0.285 / MC 0.026~0.109", f"C{row}")
    refs["scheme_fee"] = f"Assumptions!$B${row}"
    row += 1

    # ----- 各机构报价 -----
    refs["quotes"] = []
    for quote in config["quotes"]:
        row += 1
        ws[f"A{row}"] = f"【{quote['name']} 报价参数】"
        ws[f"A{row}"].font = BOLD
        ws[f"A{row}"].fill = BLUE_HDR
        row += 1

        q_refs = {"name": quote["name"]}

        # per_txn_fees
        for fee_key, fee_label in [
            ("gateway_fee", "Gateway Fee (USD/笔)"),
            ("risk_3ds_fee", "Risk / 3DS Fee (USD/笔)"),
            ("3ds_fee", "3DS Fee (USD/笔)"),
            ("chargeback_alert", "Chargeback Alert (USD/笔)"),
        ]:
            v = quote.get("per_txn_fees", {}).get(fee_key)
            if v is None:
                v = quote.get("per_event_fees", {}).get(fee_key)
            if v is None:
                continue
            ws[f"A{row}"] = fee_label
            note = quote.get("notes", {}).get(fee_key, "")
            yellow_input(ws, f"B{row}", v, note, f"C{row}")
            q_refs[fee_key] = f"Assumptions!$B${row}"
            row += 1

        # per_event_fees
        for fee_key, fee_label in [
            ("refund_fee", "Refund Fee (USD/笔)"),
            ("refund_fee_mc", "Refund Fee - MC (USD/笔)"),
            ("chargeback_fee", "Chargeback Fee (USD/笔)"),
        ]:
            v = quote.get("per_event_fees", {}).get(fee_key)
            if v is None:
                continue
            ws[f"A{row}"] = fee_label
            note = quote.get("notes", {}).get(fee_key, "")
            yellow_input(ws, f"B{row}", v, note, f"C{row}")
            q_refs[fee_key] = f"Assumptions!$B${row}"
            row += 1

        if "mc_weight" in quote.get("per_event_fees", {}):
            ws[f"A{row}"] = "Mastercard 笔数占比 (加权退款用)"
            yellow_input(ws, f"B{row}", quote["per_event_fees"]["mc_weight"], "用于退款加权平均", f"C{row}")
            q_refs["mc_weight"] = f"Assumptions!$B${row}"
            row += 1

        # base_fees
        for fee_key, fee_label in [
            ("monthly_fee", "月费 (USD/月)"),
            ("withdraw_fee", "提现费 (USD/次)"),
            ("setup_fee", "Setup Fee (USD, 一次性)"),
        ]:
            v = quote.get("base_fees", {}).get(fee_key)
            if v is None:
                continue
            ws[f"A{row}"] = fee_label
            note = quote.get("notes", {}).get(fee_key, "")
            yellow_input(ws, f"B{row}", v, note, f"C{row}")
            q_refs[fee_key] = f"Assumptions!$B${row}"
            row += 1

        # markup (无阶梯时)
        if "tiers" not in quote or not quote["tiers"]:
            ws[f"A{row}"] = "IC++ markup %"
            yellow_input(ws, f"B{row}", quote.get("markup_pct", 0.0025), "", f"C{row}")
            ws[f"B{row}"].number_format = "0.0000%"
            q_refs["markup_pct"] = f"Assumptions!$B${row}"
            row += 1

            ws[f"A{row}"] = "IC++ markup fixed (USD/笔)"
            yellow_input(ws, f"B{row}", quote.get("markup_fixed", 0.10), "", f"C{row}")
            q_refs["markup_fixed"] = f"Assumptions!$B${row}"
            row += 1
        else:
            # 阶梯表
            row += 1
            ws[f"A{row}"] = f"【{quote['name']} IC++ 阶梯表（按月 GMV 自动切档）】"
            ws[f"A{row}"].font = BOLD
            ws[f"A{row}"].fill = BLUE_HDR
            row += 1

            ws[f"A{row}"] = "档位"
            ws[f"B{row}"] = "GMV 下限"
            ws[f"C{row}"] = "GMV 上限"
            ws[f"D{row}"] = "markup %"
            ws[f"E{row}"] = "markup fixed"
            for c in ["A", "B", "C", "D", "E"]:
                ws[f"{c}{row}"].font = BOLD
                ws[f"{c}{row}"].fill = GREY_CALC
            tier_start = row + 1
            for tier in quote["tiers"]:
                row += 1
                ws[f"A{row}"] = tier["name"]
                ws[f"B{row}"] = tier["gmv_lower"]
                ws[f"C{row}"] = tier["gmv_upper"]
                ws[f"D{row}"] = tier["markup_pct"]
                ws[f"E{row}"] = tier["markup_fixed"]
                ws[f"D{row}"].fill = YELLOW
                ws[f"E{row}"].fill = YELLOW
                ws[f"D{row}"].number_format = "0.0000%"
            tier_end = row

            row += 1
            ws[f"A{row}"] = "→ 当前档位 markup %"
            ws[f"B{row}"] = f"=INDEX(D{tier_start}:D{tier_end}, MATCH({refs['monthly_gmv']}, B{tier_start}:B{tier_end}, 1))"
            ws[f"B{row}"].fill = GREY_CALC
            ws[f"B{row}"].number_format = "0.0000%"
            q_refs["markup_pct"] = f"Assumptions!$B${row}"
            row += 1

            ws[f"A{row}"] = "→ 当前档位 markup fixed"
            ws[f"B{row}"] = f"=INDEX(E{tier_start}:E{tier_end}, MATCH({refs['monthly_gmv']}, B{tier_start}:B{tier_end}, 1))"
            ws[f"B{row}"].fill = GREY_CALC
            q_refs["markup_fixed"] = f"Assumptions!$B${row}"
            row += 1

        refs["quotes"].append(q_refs)

    set_col_widths(ws, [42, 18, 55, 15, 15])
    return refs


def build_quote_sheet(wb, quote, q_refs, global_refs):
    """Build a single quote's calculation sheet with sensitivity."""
    sheet_name = f"{quote['name']}_计算"
    ws = wb.create_sheet(sheet_name)
    ws["A1"] = f"{quote['name']} — Base Case 笔均成本拆解"
    ws["A1"].font = Font(bold=True, size=14)

    # 业务量引用
    ws["A3"] = "业务量引用"
    ws["A3"].font = BOLD
    ws["A3"].fill = BLUE_HDR
    ws["A4"] = "月笔数 N"
    ws["B4"] = f"={global_refs['monthly_txns']}"
    ws["A5"] = "笔均 A (USD)"
    ws["B5"] = f"={global_refs['avg_ticket']}"
    ws["A6"] = "月 GMV"
    ws["B6"] = "=B4*B5"
    for r in [4, 5, 6]:
        ws[f"B{r}"].fill = GREY_CALC

    # 拆解表
    ws["A8"] = "笔均成本拆解 (USD/笔)"
    ws["A8"].font = BOLD
    ws["A8"].fill = BLUE_HDR
    ws["B8"] = "公式"
    ws["B8"].font = BOLD
    ws["B8"].fill = BLUE_HDR
    ws["C8"] = "笔均 USD"
    ws["C8"].font = BOLD
    ws["C8"].fill = BLUE_HDR

    calc_rows = []
    row = 9

    # IC
    ws[f"A{row}"] = "IC 成本"
    ws[f"B{row}"] = "IC% × 笔均"
    ws[f"C{row}"] = f"={global_refs['ic_rate']}*B5"
    calc_rows.append(("IC 成本", row))
    row += 1

    # Scheme
    ws[f"A{row}"] = "Scheme 费"
    ws[f"B{row}"] = "固定"
    ws[f"C{row}"] = f"={global_refs['scheme_fee']}"
    calc_rows.append(("Scheme 费", row))
    row += 1

    # markup %
    ws[f"A{row}"] = "markup %"
    ws[f"B{row}"] = "markup% × 笔均"
    ws[f"C{row}"] = f"={q_refs['markup_pct']}*B5"
    calc_rows.append(("markup %", row))
    row += 1

    # markup fixed
    ws[f"A{row}"] = "markup fixed"
    ws[f"B{row}"] = "固定"
    ws[f"C{row}"] = f"={q_refs['markup_fixed']}"
    calc_rows.append(("markup fixed", row))
    row += 1

    # per_txn 固定费
    for fee_key, fee_label, formula_desc in [
        ("gateway_fee", "Gateway Fee", "固定"),
        ("risk_3ds_fee", "Risk / 3DS", "固定"),
        ("3ds_fee", "3DS Fee", "固定"),
    ]:
        if fee_key in q_refs:
            ws[f"A{row}"] = fee_label
            ws[f"B{row}"] = formula_desc
            ws[f"C{row}"] = f"={q_refs[fee_key]}"
            calc_rows.append((fee_label, row))
            row += 1

    # Refund 摊销
    if "refund_fee" in q_refs:
        ws[f"A{row}"] = "Refund 摊销"
        if "refund_fee_mc" in q_refs and "mc_weight" in q_refs:
            ws[f"B{row}"] = "加权退款费 × 退款率"
            ws[f"C{row}"] = f"=((1-{q_refs['mc_weight']})*{q_refs['refund_fee']}+{q_refs['mc_weight']}*{q_refs['refund_fee_mc']})*{global_refs['refund_rate']}"
        else:
            ws[f"B{row}"] = "退款费 × 退款率"
            ws[f"C{row}"] = f"={q_refs['refund_fee']}*{global_refs['refund_rate']}"
        calc_rows.append(("Refund 摊销", row))
        row += 1

    # Chargeback 摊销
    if "chargeback_fee" in q_refs:
        ws[f"A{row}"] = "Chargeback 摊销"
        ws[f"B{row}"] = "拒付费 × 拒付率"
        ws[f"C{row}"] = f"={q_refs['chargeback_fee']}*{global_refs['chargeback_rate']}"
        calc_rows.append(("Chargeback 摊销", row))
        row += 1

    # Chargeback Alert
    if "chargeback_alert" in q_refs:
        ws[f"A{row}"] = "Chargeback Alert"
        ws[f"B{row}"] = "按笔"
        ws[f"C{row}"] = f"={q_refs['chargeback_alert']}"
        calc_rows.append(("Chargeback Alert", row))
        row += 1

    # 月费摊销
    if "monthly_fee" in q_refs:
        ws[f"A{row}"] = "月费摊销"
        ws[f"B{row}"] = "月费 / 月笔数"
        ws[f"C{row}"] = f"={q_refs['monthly_fee']}/B4"
        calc_rows.append(("月费摊销", row))
        row += 1

    # 提现费摊销
    if "withdraw_fee" in q_refs and "withdraw_count" in global_refs:
        ws[f"A{row}"] = "提现费摊销"
        ws[f"B{row}"] = "提现费 × 次数 / 月笔数"
        ws[f"C{row}"] = f"={q_refs['withdraw_fee']}*{global_refs['withdraw_count']}/B4"
        calc_rows.append(("提现费摊销", row))
        row += 1

    # 所有拆解行格式
    for _, r in calc_rows:
        ws[f"C{r}"].number_format = "0.00000"

    # 综合笔均
    total_row = row + 1
    first_c = calc_rows[0][1]
    last_c = calc_rows[-1][1]
    ws[f"A{total_row}"] = "综合笔均成本 (USD)"
    ws[f"A{total_row}"].font = BOLD
    ws[f"A{total_row}"].fill = GREEN_OUT
    ws[f"C{total_row}"] = f"=SUM(C{first_c}:C{last_c})"
    ws[f"C{total_row}"].font = BOLD
    ws[f"C{total_row}"].fill = GREEN_OUT
    ws[f"C{total_row}"].number_format = "0.00000"

    rate_row = total_row + 1
    ws[f"A{rate_row}"] = "综合笔均费率 (%)"
    ws[f"A{rate_row}"].font = BOLD
    ws[f"A{rate_row}"].fill = GREEN_OUT
    ws[f"C{rate_row}"] = f"=C{total_row}/B5"
    ws[f"C{rate_row}"].font = BOLD
    ws[f"C{rate_row}"].fill = GREEN_OUT
    ws[f"C{rate_row}"].number_format = "0.0000%"

    # Sensitivity 分析
    sens_start = rate_row + 3
    ws[f"A{sens_start}"] = "Sensitivity Analysis — 综合笔均成本 (USD)"
    ws[f"A{sens_start}"].font = Font(bold=True, size=12)
    ws[f"A{sens_start}"].fill = BLUE_HDR
    ws[f"A{sens_start+1}"] = "说明：markup% 和 markup fixed 为谈判变量。其它费用项来自 Assumptions。"
    ws[f"A{sens_start+1}"].font = ITALIC

    # 基础合计（不含 markup）
    base_sum_row = sens_start + 3
    ws[f"A{base_sum_row}"] = "基础笔均合计（不含 markup）(USD)"
    # 排除 markup % 和 markup fixed 两行
    non_markup_cells = [f"C{r}" for name, r in calc_rows if name not in ("markup %", "markup fixed")]
    ws[f"B{base_sum_row}"] = "=" + "+".join(non_markup_cells)
    ws[f"B{base_sum_row}"].fill = GREY_CALC
    ws[f"B{base_sum_row}"].number_format = "0.00000"

    # 表头
    hdr_row = base_sum_row + 2
    ws[f"A{hdr_row}"] = "↓ markup fixed (USD) \\ markup % →"
    ws[f"A{hdr_row}"].font = BOLD
    ws[f"A{hdr_row}"].fill = BLUE_HDR
    for i, p in enumerate(MARKUP_PCTS):
        col = get_column_letter(2 + i)
        ws[f"{col}{hdr_row}"] = p
        ws[f"{col}{hdr_row}"].number_format = "0.00%"
        ws[f"{col}{hdr_row}"].font = BOLD
        ws[f"{col}{hdr_row}"].fill = BLUE_HDR

    # USD 表
    for r_i, f in enumerate(MARKUP_FIXES):
        r = hdr_row + 1 + r_i
        ws[f"A{r}"] = f
        ws[f"A{r}"].font = BOLD
        ws[f"A{r}"].fill = BLUE_HDR
        ws[f"A{r}"].number_format = "0.00"
        for c_i in range(len(MARKUP_PCTS)):
            col = get_column_letter(2 + c_i)
            ws[f"{col}{r}"] = f"=$B${base_sum_row} + {col}${hdr_row}*$B$5 + $A{r}"
            ws[f"{col}{r}"].number_format = "0.00000"

    # 百分比表
    pct_hdr_row = hdr_row + 1 + len(MARKUP_FIXES) + 2
    ws[f"A{pct_hdr_row - 1}"] = "Sensitivity Analysis — 综合笔均费率 (%)"
    ws[f"A{pct_hdr_row - 1}"].font = Font(bold=True, size=12)
    ws[f"A{pct_hdr_row - 1}"].fill = BLUE_HDR

    ws[f"A{pct_hdr_row}"] = "↓ markup fixed (USD) \\ markup % →"
    ws[f"A{pct_hdr_row}"].font = BOLD
    ws[f"A{pct_hdr_row}"].fill = BLUE_HDR
    for i, p in enumerate(MARKUP_PCTS):
        col = get_column_letter(2 + i)
        ws[f"{col}{pct_hdr_row}"] = p
        ws[f"{col}{pct_hdr_row}"].number_format = "0.00%"
        ws[f"{col}{pct_hdr_row}"].font = BOLD
        ws[f"{col}{pct_hdr_row}"].fill = BLUE_HDR

    for r_i, f in enumerate(MARKUP_FIXES):
        r_src = hdr_row + 1 + r_i
        r_dst = pct_hdr_row + 1 + r_i
        ws[f"A{r_dst}"] = f
        ws[f"A{r_dst}"].font = BOLD
        ws[f"A{r_dst}"].fill = BLUE_HDR
        ws[f"A{r_dst}"].number_format = "0.00"
        for c_i in range(len(MARKUP_PCTS)):
            col = get_column_letter(2 + c_i)
            ws[f"{col}{r_dst}"] = f"={col}{r_src}/$B$5"
            ws[f"{col}{r_dst}"].number_format = "0.0000%"

    set_col_widths(ws, [32, 22] + [12] * 8)
    return total_row, rate_row


def build_comparison_sheet(wb, config, global_refs, quote_totals):
    """Build comparison sheet for multi-quote scenarios."""
    ws = wb.create_sheet("对比_Comparison")
    ws["A1"] = f"{' vs '.join(q['name'] for q in config['quotes'])} — Base Case 综合对比"
    ws["A1"].font = Font(bold=True, size=14)

    # 表头
    ws["A3"] = "费用项"
    for i, q in enumerate(config["quotes"]):
        col = get_column_letter(2 + i)
        ws[f"{col}3"] = f"{q['name']} (USD/笔)"
    if len(config["quotes"]) == 2:
        ws["D3"] = "差异 (2-1)"
    for c in ["A3"] + [get_column_letter(2 + i) + "3" for i in range(len(config["quotes"]))]:
        ws[c].font = BOLD
        ws[c].fill = BLUE_HDR
    if len(config["quotes"]) == 2:
        ws["D3"].font = BOLD
        ws["D3"].fill = BLUE_HDR

    # 综合结论行
    row = 5
    ws[f"A{row}"] = "综合笔均成本 (USD)"
    ws[f"A{row}"].font = BOLD
    ws[f"A{row}"].fill = GREEN_OUT
    for i, (total_r, _) in enumerate(quote_totals):
        col = get_column_letter(2 + i)
        sheet_name = f"{config['quotes'][i]['name']}_计算"
        ws[f"{col}{row}"] = f"='{sheet_name}'!C{total_r}"
        ws[f"{col}{row}"].font = BOLD
        ws[f"{col}{row}"].fill = GREEN_OUT
        ws[f"{col}{row}"].number_format = "0.00000"
    if len(config["quotes"]) == 2:
        ws[f"D{row}"] = "=C5-B5"
        ws[f"D{row}"].font = BOLD
        ws[f"D{row}"].fill = GREEN_OUT
        ws[f"D{row}"].number_format = "0.00000"

    row += 1
    ws[f"A{row}"] = "综合笔均费率 (%)"
    ws[f"A{row}"].font = BOLD
    ws[f"A{row}"].fill = GREEN_OUT
    for i, (_, rate_r) in enumerate(quote_totals):
        col = get_column_letter(2 + i)
        sheet_name = f"{config['quotes'][i]['name']}_计算"
        ws[f"{col}{row}"] = f"='{sheet_name}'!C{rate_r}"
        ws[f"{col}{row}"].font = BOLD
        ws[f"{col}{row}"].fill = GREEN_OUT
        ws[f"{col}{row}"].number_format = "0.0000%"
    if len(config["quotes"]) == 2:
        ws[f"D{row}"] = "=C6-B6"
        ws[f"D{row}"].font = BOLD
        ws[f"D{row}"].fill = GREEN_OUT
        ws[f"D{row}"].number_format = "0.0000%"

    row += 1
    ws[f"A{row}"] = "月度总成本 (USD)"
    ws[f"A{row}"].font = BOLD
    for i, (total_r, _) in enumerate(quote_totals):
        col = get_column_letter(2 + i)
        sheet_name = f"{config['quotes'][i]['name']}_计算"
        ws[f"{col}{row}"] = f"='{sheet_name}'!C{total_r}*{global_refs['monthly_txns']}"
        ws[f"{col}{row}"].number_format = "#,##0"

    set_col_widths(ws, [32] + [22] * (len(config["quotes"]) + 1))


def build_scenario_sheet(wb, config, global_refs, quote_total_row, quote_rate_row, scenario_type):
    """Build scenario comparison sheet for single-quote case."""
    ws = wb.create_sheet("Scenario_对比")
    ws["A1"] = "Scenario 对比（单份报价的 base / 乐观 / 悲观 或 vs benchmark）"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = "说明：此 sheet 用于观察不同假设情景下的综合笔均变化。请在 B/C/D 列填入三种情景下的 markup% 与 markup fixed 假设。"
    ws["A2"].font = ITALIC

    quote = config["quotes"][0]
    sheet_name = f"{quote['name']}_计算"

    # 表头
    ws["A4"] = "参数"
    if scenario_type == "base_opt_pes":
        labels = ["Base", "乐观（压价成功）", "悲观（未议价）"]
    else:  # benchmark
        labels = ["当前报价", "行业中位", "行业激进"]
    for i, lab in enumerate(labels):
        col = get_column_letter(2 + i)
        ws[f"{col}4"] = lab
    for c in ["A4", "B4", "C4", "D4"]:
        ws[c].font = BOLD
        ws[c].fill = BLUE_HDR

    # markup % 假设（用户自填）
    ws["A5"] = "markup %"
    if "tiers" in quote and quote["tiers"]:
        base_mkp = quote["tiers"][0]["markup_pct"]
    else:
        base_mkp = quote.get("markup_pct", 0.0025)
    yellow_input(ws, "B5", base_mkp)
    yellow_input(ws, "C5", max(0.0005, base_mkp - 0.001))
    yellow_input(ws, "D5", base_mkp + 0.001)
    for c in ["B5", "C5", "D5"]:
        ws[c].number_format = "0.0000%"

    ws["A6"] = "markup fixed (USD/笔)"
    if "tiers" in quote and quote["tiers"]:
        base_fix = quote["tiers"][0]["markup_fixed"]
    else:
        base_fix = quote.get("markup_fixed", 0.10)
    yellow_input(ws, "B6", base_fix)
    yellow_input(ws, "C6", max(0, base_fix - 0.05))
    yellow_input(ws, "D6", base_fix + 0.05)

    # 综合笔均与费率（引用 base_sum_row 的值 + 本页 markup）
    ws["A8"] = "综合笔均成本 (USD)"
    ws["A8"].font = BOLD
    ws["A8"].fill = GREEN_OUT
    # 我们需要找到 base_sum_row: 位于机构计算页的基础合计
    # 对单份来说，base_sum_row 可以从 quote_total_row 反推，但简化起见这里用直接公式重算
    for i in range(3):
        col = get_column_letter(2 + i)
        ws[f"{col}8"] = f"='{sheet_name}'!C{quote_total_row} - ('{sheet_name}'!C{quote_total_row} - ('{sheet_name}'!$C${quote_total_row}))"
        # 上面公式简化成直接等于：base (from quote sheet) + 对应 scenario 的 markup 差异
        # 实际上我们重算：base_sum + markup%*A + markup_fixed
        ws[f"{col}8"] = f"='{sheet_name}'!C{quote_total_row} - '{sheet_name}'!C{quote_total_row - 2} - '{sheet_name}'!C{quote_total_row - 3} + {col}5*'{sheet_name}'!B5 + {col}6"
        # 简化重做：这里我们直接引用 quote sheet 的 base_sum
        # 为了清晰，采用新公式：base_sum_row 在 quote sheet 里是 base_sum_row 标注的行
        # 但我们此函数不接收该行号。改为在这里用 quote 的 total_row 减去 markup%*A 和 markup_fixed
        # 公式：total - 原 markup% 行 - 原 markup fixed 行 + 新 markup%*A + 新 markup_fixed
        ws[f"{col}8"] = (
            f"='{sheet_name}'!C{quote_total_row} "
            f"- '{sheet_name}'!C{quote_total_row - (quote_total_row - 11)} "  # placeholder
        )
        # 简单起见：直接等于 base_sum + new markup values
        ws[f"{col}8"] = f"={col}5*'{sheet_name}'!B5 + {col}6 + ('{sheet_name}'!C{quote_total_row} - '{sheet_name}'!C11 - '{sheet_name}'!C12)"
        ws[f"{col}8"].number_format = "0.00000"
        ws[f"{col}8"].fill = GREEN_OUT
        ws[f"{col}8"].font = BOLD

    # 注：上述公式基于 quote sheet 中 markup % 位于 C11、markup fixed 位于 C12 的假设
    # 这在 build_quote_sheet 中是成立的（IC=C9, Scheme=C10, markup%=C11, markup_fixed=C12）

    ws["A9"] = "综合笔均费率 (%)"
    ws["A9"].font = BOLD
    ws["A9"].fill = GREEN_OUT
    for i in range(3):
        col = get_column_letter(2 + i)
        ws[f"{col}9"] = f"={col}8/'{sheet_name}'!B5"
        ws[f"{col}9"].number_format = "0.0000%"
        ws[f"{col}9"].fill = GREEN_OUT
        ws[f"{col}9"].font = BOLD

    ws["A10"] = "月度总成本 (USD)"
    for i in range(3):
        col = get_column_letter(2 + i)
        ws[f"{col}10"] = f"={col}8*{global_refs['monthly_txns']}"
        ws[f"{col}10"].number_format = "#,##0"

    if len(labels) == 3:
        ws["A12"] = f"对比 {labels[1]} vs {labels[0]}"
        ws["B12"] = f"=C8-B8"
        ws["B12"].number_format = "0.00000"
        ws["C12"] = f"=(C8-B8)*{global_refs['monthly_txns']}"
        ws["C12"].number_format = "#,##0"

        ws["A13"] = f"对比 {labels[2]} vs {labels[0]}"
        ws["B13"] = f"=D8-B8"
        ws["B13"].number_format = "0.00000"
        ws["C13"] = f"=(D8-B8)*{global_refs['monthly_txns']}"
        ws["C13"].number_format = "#,##0"

    set_col_widths(ws, [32, 22, 22, 22])


def build_readme_sheet(wb, config):
    """Build the README sheet at position 0."""
    ws = wb.create_sheet("README", 0)
    names = " vs ".join(q["name"] for q in config["quotes"])
    ws["A1"] = f"{names} — Pricing Model"
    ws["A1"].font = Font(bold=True, size=16)

    content = [
        "",
        "【模型结构】",
        "  1. Assumptions    — 所有可调输入（黄色单元格）：业务量、IC/Scheme、报价参数",
    ]
    for q in config["quotes"]:
        content.append(f"  2. {q['name']}_计算 — Base case 拆解 + markup% × markup fixed sensitivity")
    if len(config["quotes"]) >= 2:
        content.append("  3. 对比_Comparison — 各费用项并排对比 + 月度总成本差异")
    if config.get("scenario"):
        content.append("  3. Scenario_对比   — 单份下的 base / opt / pes 情景模拟")

    content += [
        "",
        "【核心公式】",
        "  综合笔均 = IC% × 笔均 + Scheme + markup% × 笔均 + markup_fixed",
        "          + 按笔固定费（Gateway / 3DS / Alert）",
        "          + 退款单价 × 退款率 + 拒付单价 × 拒付率",
        "          + 月费 / 月笔数 + 提现费 × 提现次数 / 月笔数",
        "  综合笔均费率 = 综合笔均 / 笔均",
        "",
        "【Sensitivity 分析】",
        "  横轴：markup %    0.10% ~ 0.45%（8 档，步长 0.05%）",
        "  纵轴：markup fixed 0 ~ 0.60 USD（10 档）",
        "  上表输出 USD 笔均，下表输出 % 费率",
        "",
        "【颜色语义】",
        "  🟡 黄色 = 可调输入",
        "  🟢 绿色 = 输出/结论",
        "  🔵 蓝色 = 表头",
        "  ⬜ 灰色 = 中间计算/引用",
    ]

    # 打码项提醒
    tbd_items = []
    for q in config["quotes"]:
        for fee_key, note in q.get("notes", {}).items():
            if "未注明" in note or "假设" in note or "TBD" in note.upper():
                tbd_items.append(f"  - {q['name']} / {fee_key}: {note}")
    if tbd_items:
        content += ["", "【打码假设值（请向 BD 索取真实值）】"] + tbd_items

    for i, line in enumerate(content, start=2):
        ws[f"A{i}"] = line
    set_col_widths(ws, [110])


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("config", help="Path to config JSON")
    parser.add_argument("--output", "-o", help="Output xlsx path", default=None)
    args = parser.parse_args()

    with open(args.config, "r", encoding="utf-8") as f:
        config = json.load(f)

    wb = Workbook()
    wb.remove(wb.active)  # 删掉默认空 sheet

    # 1. Assumptions
    global_refs = build_assumptions_sheet(wb, config)

    # 2. 各机构计算页
    quote_totals = []
    for i, quote in enumerate(config["quotes"]):
        q_refs = global_refs["quotes"][i]
        total_r, rate_r = build_quote_sheet(wb, quote, q_refs, global_refs)
        quote_totals.append((total_r, rate_r))

    # 3. 对比页（N>=2）
    if len(config["quotes"]) >= 2:
        build_comparison_sheet(wb, config, global_refs, quote_totals)

    # 4. Scenario 页（N==1 且指定了 scenario）
    if len(config["quotes"]) == 1 and config.get("scenario"):
        build_scenario_sheet(wb, config, global_refs, quote_totals[0][0], quote_totals[0][1], config["scenario"])

    # 5. README
    build_readme_sheet(wb, config)

    # 输出
    if args.output:
        out_path = args.output
    else:
        names = "_vs_".join(q["name"] for q in config["quotes"])
        out_path = str(Path.home() / "Desktop" / f"{names}_pricing_model.xlsx")

    wb.save(out_path)
    print(json.dumps({"status": "ok", "output": out_path}, ensure_ascii=False))


if __name__ == "__main__":
    main()
