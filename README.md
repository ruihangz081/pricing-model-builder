# pricing-model-builder

A [Claude Code](https://github.com/anthropics/claude-code) skill that turns one or
multiple commercial quotation documents (payment/acquiring IC++, SaaS tiered
subscriptions, cloud service multi-tier pricing, etc.) into an Excel model with
adjustable assumptions, transparent formulas, and sensitivity analysis.

## What this skill does

Given a pricing quote (pasted text, PDF/Word/Excel file, or structured JSON), the
skill produces:

1. **A multi-sheet Excel workbook** with:
   - `README` — model structure, core formulas, and TBD items
   - `Assumptions` — all adjustable inputs in **yellow** cells
   - `{Vendor}_计算` — per-vendor cost breakdown + sensitivity analysis
     (markup% × markup_fixed, two-dimensional)
   - `对比_Comparison` — side-by-side comparison (only for 2+ quotes)
   - `Scenario_对比` — base / optimistic / pessimistic scenarios (optional, for single quote)

2. **A Python sanity-check report** that independently recomputes the base case
   and flags any mismatches with the Excel formulas.

3. **A Markdown conversation summary** with key insights:
   - For single quote: negotiation headroom (what can be waived, typical markup ranges)
   - For multiple quotes: cost-difference breakdown and break-even volume

## Installation

Place the entire `pricing-model-builder/` directory under your Claude Code skills folder:

```
~/.claude/skills/pricing-model-builder/
```

Claude Code will automatically discover the skill via its `SKILL.md` frontmatter.

## Usage

Trigger the skill by saying something like:

- "帮我把这份报价单做成 model"
- "Build a pricing model from this quote"
- "对比这两家的 IC++ 报价并做 sensitivity"
- "算一下这份报价的笔均综合成本"

The skill will ask clarifying questions at key decision points (business volumes,
tier handling, scenario choices) and produce all three deliverables.

## File structure

```
pricing-model-builder/
├── SKILL.md                          # Main skill definition (YAML + workflow)
├── references/
│   ├── icpp_glossary.md              # Payment industry term alignment
│   ├── cost_formula_patterns.md      # 4 cost-structure patterns (A/B/C/D)
│   └── typical_value_ranges.md       # Industry median values for placeholders
├── assets/
│   ├── reference_model.xlsx          # Reference model (Airwallex vs PingPong)
│   └── style_guide.md                # Excel style conventions
└── scripts/
    ├── parse_quote.py                # Inspect existing models / extract quote text
    ├── build_model.py                # Generate the Excel workbook
    └── sanity_check.py               # Verify Excel formulas via pure-Python recompute
```

## Requirements

- Python 3.8+
- `openpyxl` (`pip install openpyxl`)
- Optional: `python-docx` for parsing `.docx` quotes

## Design principles

1. **Yellow cells are the single source of truth** — all other cells reference them.
2. **Formulas are transparent** — every cost item has a human-readable formula description.
3. **TBD values are declared** — placeholder assumptions are flagged in a "BD索取清单".
4. **Every key choice is confirmed** — the skill is interactive at decision points.
5. **Dual verification** — Excel formulas + independent Python recompute.

## Acknowledgements

Built from a real Airwallex vs PingPong IC++ quote comparison case. The reference
model in `assets/reference_model.xlsx` is the original artifact that inspired this skill.

## License

MIT
