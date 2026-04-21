# 成本公式范式（Cost Formula Patterns）

> 任何报价单都可归类为以下 4 类范式的组合。`build_model.py` 按识别到的范式
> 组装公式。

---

## Pattern A: IC++ 透传（Interchange Plus Plus）

**特征**：明确把 IC、Scheme、Markup 分开报价。商户承担透传成本 + 机构加成。

**公式**：
```
笔均 = IC% × A + Scheme + markup% × A + markup_fixed
```

**变量**：
- `A` = 笔均金额（USD）
- `IC%` = 卡组发布的 interchange 费率（透传）
- `Scheme` = 卡组织费（透传，固定 USD/笔）
- `markup%` = 机构加成费率（机构利润）
- `markup_fixed` = 机构加成固定费（机构利润）

**识别关键词**：IC++、Interchange Plus Plus、透传、pass-through、IC+Scheme++

**典型报价方**：Airwallex、Stripe、Adyen（大商户）、Checkout.com

**建模要点**：
- `IC%` 和 `Scheme` 是透传，建模时给行业常见值即可
- 真正可议价的是 `markup%` 和 `markup_fixed` → **这是 sensitivity 的天然双维度**

---

## Pattern B: Blended 混合费率

**特征**：不拆分 IC、Scheme、Markup，直接给一个总费率（+ 可选固定费）。

**公式**：
```
笔均 = rate% × A + fixed
```

**变量**：
- `rate%` = 综合费率（包含透传成本 + 机构利润）
- `fixed` = 固定手续费（可为 0）

**识别关键词**：Blended、Flat rate、一口价、综合费率、"2.9% + 0.30"

**典型报价方**：
- Stripe 标准费率（2.9% + $0.30）
- PayPal Commerce
- 某些收单机构对小商户的简化报价
- AMEX / Diners / Discover / JCB 经常给 Blended 而非 IC++

**建模要点**：
- Blended 对商户透明度低，但上限可控
- sensitivity 维度：`rate%` × `fixed`

---

## Pattern C: 阶梯定价（Tiered Pricing）

**特征**：按月 GMV / 月笔数 / 累计金额切档，不同档位适用不同 Pattern A 或 B。

**公式**：
```
if GMV <= T1: apply Pattern(tier_1)
elif GMV <= T2: apply Pattern(tier_2)
...
```

**变量**：
- `T1, T2, ...` = 档位边界
- 每档有自己的 `markup%` / `fixed` / `rate%`

**识别关键词**：阶梯、tier、按月量、"$0-3M / 3M-5M / 5M-10M / >10M"

**典型报价方**：Airwallex（按月 GMV 4 档）、Adyen（按年量分档）、SaaS 订阅

**建模要点**：
- 必须在 Excel 里用 `INDEX+MATCH` 或 `VLOOKUP` 做自动切档：
  ```
  =INDEX(markup_col, MATCH(GMV, tier_lower_bound_col, 1))
  ```
- Assumptions 页需保留完整阶梯表供用户调参
- 询问用户是否要「自动切档」还是「锁定某档」—— 谈判场景下常锁定下一档模拟

---

## Pattern D: 纯固定/按笔费（Per-transaction Flat Fee）

**特征**：与交易金额无关，按笔数或次数计费。

**公式**：
```
单项笔均 = fixed_fee (若全量按笔)
         = fixed_fee × trigger_rate (若部分触发)
         = fixed_fee × event_count / N (若按事件次数摊销)
```

**变量**：
- `fixed_fee` = 单次费用
- `trigger_rate` = 触发率（如 3DS 触发率、退款率、拒付率）
- `event_count` = 月事件次数（如提现次数）
- `N` = 月交易笔数

**常见项目**：
| 费项 | 摊销方式 |
|------|----------|
| Gateway Fee | `fixed` （全量按笔）|
| 3DS Fee（全量）| `fixed` |
| 3DS Fee（按触发）| `fixed × 3DS 触发率` |
| Refund Fee | `fixed × 退款率` |
| Chargeback Fee | `fixed × 拒付率` |
| Chargeback Alert | `fixed` 或 `fixed × 触发率` |
| 月费 | `月费 / N` |
| 提现费 | `提现费 × 月提现次数 / N` |
| Setup Fee | 通常不摊入笔均，单独列出 |

**建模要点**：
- 每个 Pattern D 项都是「按笔均固定 USD」加到综合笔均里
- 用户若关心某项，可在 sensitivity 里额外做该项的 1 维敏感度

---

## 组合示例：Airwallex 澳洲 IC++ 报价

```
Visa/MC/UP  → Pattern C (4 档阶梯) × Pattern A (每档是 IC++)
AMEX/DC/DI  → Pattern B (Blended)
Gateway     → Pattern D (全量按笔)
Risk/3DS    → Pattern D (全量按笔)
Refund      → Pattern D (按退款率)
Chargeback  → Pattern D (按拒付率)
Setup/月费  → 已豁免（= 0）
```

## 组合示例：PingPong 香港 IC++ 报价

```
全部卡组    → Pattern A (IC++，无阶梯)
3DS         → Pattern D (全量按笔)
Refund      → Pattern D (按退款率，分 V/MC 两档)
Chargeback  → Pattern D (按拒付率)
Chargeback Alert → Pattern D (可选)
月费        → Pattern D (月费/N)
提现费      → Pattern D (提现费 × 次数 / N)
```

---

## 综合笔均公式（万能式）

任何报价都可写成：

```
综合笔均 = Σ(Pattern A/B 项) + Σ(Pattern C 切档后的 A/B 项) + Σ(Pattern D 项)
```

展开：

```
综合笔均 = IC% × A
        + Scheme
        + markup% × A        ← 核心 sensitivity 维度 1
        + markup_fixed       ← 核心 sensitivity 维度 2
        + Σ(Gateway/3DS/...等按笔固定费)
        + Σ(Refund/CB/... × 触发率)
        + Σ(月费/N)
        + Σ(提现费 × 次数 / N)

综合笔均费率 = 综合笔均 / A
```

这正是本 skill Excel model 的核心公式结构。
