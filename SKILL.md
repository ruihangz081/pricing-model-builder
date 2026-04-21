---
name: pricing-model-builder
description: |
  当用户提供 1 份或多份商业报价单（支付/收单 IC++、SaaS 阶梯订阅、云服务
  多档定价等）并要求搭建 Excel 建模工具时使用。自动识别单份/多份：
    - 单份：生成 README + Assumptions + 机构_计算（含 sensitivity）3 个核心 sheet
    - 多份：额外生成对比_Comparison sheet 做并排对比
  Model 以黄色单元格为可调输入、公式贯通、附带 Python sanity check 与对话
  Markdown 摘要。

  TRIGGER when: 用户说"搭建 model / 做成本分析 / 算笔均 / sensitivity /
  敏感度分析 / 建模"，并提供了报价单信息（哪怕只有一份）。

  DO NOT TRIGGER when: 纯报价单解读（不建模）、DCF/NPV 估值、合同法务审查。
model: sonnet
---

# Pricing Model Builder

这个 skill 把一份或多份商业报价单转化为一个带公式、可调假设、带 sensitivity
分析的 Excel 工作簿，并附带 Python sanity check 报告和对话内 Markdown 摘要。

## 核心原则

1. **黄色单元格 = 唯一真源**。所有假设值必须集中在 Assumptions sheet 的黄色单元格中，其他 sheet 只做引用和计算，不得硬编码数字。
2. **公式透明**。每个成本项都必须有「项名 | 公式描述 | 计算单元格」三列，避免黑箱。
3. **打码必告知**。报价单中凡是「未注明/打码/TBD」的数值，必须用行业合理假设填充，并在交付摘要中列入「需向 BD 索取」清单。
4. **每一步对齐**。这是高度交互的 skill —— 不要自行假设用户意图，关键建模选择都必须通过 AskUserQuestion 确认。

## Workflow（6 阶段）

### Phase 1: 输入识别与解析

**目标**：识别输入形态与报价份数，提取费用项清单。

操作步骤：
1. 判断输入形态：
   - 粘贴文本 → 直接从对话中提取
   - 文件路径（.pdf / .xlsx / .docx / .md）→ 用 Read 工具读取
   - 结构化 JSON/YAML → 直接解析
   - 提到「参考 model」或给出现有 .xlsx 路径 → 用 `scripts/parse_quote.py inspect` inspect 其 sheet 与公式风格
2. **识别报价份数 N**（这是决定后续分支的关键变量）
3. 对每份报价，提取费用项清单（名称、数值/打码标记、计费方式）
4. 若费用项多且杂，可调用 `scripts/parse_quote.py extract <file>` 辅助（见该脚本文档）
5. 若用户未指定参考 model 风格，默认采用 `assets/reference_model.xlsx` 的结构
   （Assumptions + 各机构_sensitivity + 对比_comparison 三段式）
5. 若用户未指定参考 model 风格，默认采用 `assets/reference_model.xlsx` 的结构
   （Assumptions + 各机构_sensitivity + 对比_comparison 三段式）

**⚠ 检查点①**：输出以下内容让用户确认：
```
识别到 X 份报价单：
  1. [机构名]：共 N 项费用，其中 M 项未注明数值
  2. ...
```

如果份数或费用项识别明显有误，让用户补充。

### Phase 2: 业务量与场景假设

**目标**：收集建模所需的业务量参数。

用一次 AskUserQuestion 同时问完（不要分多次）：
- **业务量**：月交易笔数 N、笔均金额 A（月 GMV 自动 = N×A）
- **衍生率**（仅在报价含相关按笔费时问）：退款率、拒付率
- **结算参数**（仅在报价含月费/提现费时问）：月提现/结算次数
- **卡组/地域混合**（仅在报价按卡组或地区分定价时问）：比例

⚠ 如果报价单不涉及某项（例如没有退款费），就不要问对应参数 —— 避免无意义问题。

### Phase 3: 建模选择对齐（核心交互）

**目标**：锁定所有影响模型结构的关键选择。

用 AskUserQuestion 一次问完以下问题（仅问适用的）：

| 问题 | 适用条件 | 选项 |
|------|---------|------|
| Q1 阶梯处理 | 报价含按量阶梯（GMV / 笔数）| 自动切档（推荐）/ 固定某档 / 忽略阶梯 |
| Q2 固定成本处理 | 报价含月费/提现/Setup | 全计入 / 二选一 / 忽略 |
| Q3 Sensitivity 维度 | 总是问 | markup% × markup_fixed（推荐）/ 其他组合 |
| Q4 打码默认值 | 报价有未注明数值 | 接受 skill 建议值 / 用户自填 |
| Q5 Scenario 维度 | **仅单份 N=1 时** | base / 乐观 / 悲观（推荐）/ vs. 行业 benchmark / 不生成 |

Q4 的默认建议值来源：`references/typical_value_ranges.md`

**⚠ 检查点②**：选择全部对齐后，用简短列表回放一次所有决策，然后才进入 Phase 4。

### Phase 4: 生成 Excel Model

根据 N 分支调用 `scripts/build_model.py`：

**Phase 4a（N=1，单份）**：
```
Sheet 1: README           — 模型说明、公式清单、使用指南
Sheet 2: Assumptions      — 黄色输入区 + 阶梯表（若有）
Sheet 3: 机构_计算         — base case 拆解 + sensitivity 双表（USD 笔均 + % 费率）
（如 Phase 3 Q5 选择「不生成 scenario」，到此为止）
Sheet 4: Scenario_对比    — 仅当 Q5 选 base/opt/pes 或 vs benchmark 时生成
```

**Phase 4b（N≥2，多份）**：
```
Sheet 1: README
Sheet 2: Assumptions
Sheet 3~3+N-1: 机构A_计算 / 机构B_计算 / ...
Sheet 最后: 对比_Comparison — 并排费用项 + 月度差异 + 关键洞察
```

样式规范严格遵循 `assets/style_guide.md`：
- 🟡 黄色 = 用户可调输入
- 🟢 绿色 = 输出/结论
- 🔵 蓝色 = 表头
- ⬜ 灰色 = 中间计算/引用

**参考样式文件**：`assets/reference_model.xlsx`

这是 skill 诞生时的原始参考 model（Airwallex vs PingPong IC++ 对比的早期版本）。
新生成的 model 应保持**结构与视觉风格与之一致**（sheet 分工、颜色用法、sensitivity
表尺寸、分区标题风格等）。如用户对参考 model 的某些约定不满意并要求调整，以用户
新指示为准。

在 Phase 1 用户没有提供自己的参考 model 时，可以主动用 `scripts/parse_quote.py
inspect ~/.claude/skills/pricing-model-builder/assets/reference_model.xlsx`
检查该文件结构来对齐风格。

**参考样式文件**：`assets/reference_model.xlsx`

这是 skill 诞生时的原始参考 model（Airwallex vs PingPong IC++ 对比的早期版本）。
新生成的 model 应保持**结构与视觉风格与之一致**（sheet 分工、颜色用法、sensitivity
表尺寸、分区标题风格等）。如用户对参考 model 的某些约定不满意并要求调整，以用户
新指示为准。

在 Phase 1 用户没有提供自己的参考 model 时，可以主动用 `scripts/parse_quote.py
inspect ~/.claude/skills/pricing-model-builder/assets/reference_model.xlsx`
检查该文件结构来对齐风格。

输出路径：**默认 `~/Desktop/<机构名>_pricing_model.xlsx`**（单份）或 `~/Desktop/<机构A>_vs_<机构B>_pricing_model.xlsx`（多份）；用户有特定要求则按用户指定。

### Phase 5: Sanity Check

调用 `scripts/sanity_check.py <excel_path>`：

脚本独立用 Python 复算 base case，与 Excel 内公式结果做比对。输出到对话：

```
✅ Sanity Check：
  项目              Python 复算    Excel 值      差异
  IC 成本           0.50000       0.50000       0
  ...
  综合笔均          0.91100       0.91100       0
  综合费率          1.8220%       1.8220%       0%

⚠ 若综合费率 < 0.5% 或 > 5%：警告用户核对业务量级参数
⚠ 若 Python 与 Excel 值不一致：报告差异单元格，提示检查公式
```

### Phase 6: 对话摘要与交付

产出内容分为 **通用部分** + **单/多份各自部分**：

**通用部分**：
1. Base case 笔均拆解表（Markdown）
2. 交付文件绝对路径
3. BD 索取清单（所有打码值列表，附建议问法）

**单份特有** —— 聚焦议价空间：
- 对比当前报价 markup 与 `references/typical_value_ranges.md` 中的行业区间
- 指出哪些固定费项（Setup、月费、3DS）业界常被 waive
- 针对 markup%：给出「如果压低到 X%，每月节省 Y USD」的量化
- 针对 fixed fee：同样给出节省量化

**多份特有** —— 聚焦差异：
- 谁更贵 + 在哪一项更贵
- 随月量变化的反转点（若 sensitivity 显示）
- 结构性差异（如一方有月费一方无，量级到多少时月费摊薄变划算）

## 术语理解对齐

建模过程中涉及的核心术语必须与用户达成一致理解。skill 内置的术语表见
`references/icpp_glossary.md` —— **用途不是教育用户，而是在用户与 skill 理解
可能偏差时做确认**。例如：
- 用户说「费率 0.25%」时，是指 IC+Scheme+markup 总费率，还是仅 markup？
- 用户说「月费 100」时，是指平台月费，还是每结算币种月费？

当遇到歧义时，主动 reference glossary 条目并向用户确认。

## 成本公式范式

所有建模都归类为 4 类范式之一，详见 `references/cost_formula_patterns.md`：

- **Pattern A: IC++ 透传** — `IC% × A + Scheme + markup% × A + markup_fixed`
- **Pattern B: Blended 混合** — `rate% × A + fixed`
- **Pattern C: 阶梯定价** — 按 GMV/笔数切档后套 A 或 B
- **Pattern D: 纯固定/按笔** — Gateway / 3DS / Refund / CB / Alert 等

一份报价单通常是多个 Pattern 的组合。识别范式能让 `build_model.py`
按模板组装公式。

## 反模式（禁止做的事）

1. ❌ 不要在没有用户确认的情况下，自行决定 sensitivity 的维度或步长
2. ❌ 不要把打码值当成真实值 —— 必须标注并列入 BD 索取清单
3. ❌ 不要跳过 sanity check —— Excel 公式容易写错，Python 复算是保险
4. ❌ 不要在单份场景下生成「对比_Comparison」sheet —— 那是多份专属
5. ❌ 不要在 Assumptions 之外的 sheet 里硬编码数值 —— 全部用引用
