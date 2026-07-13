# Mortgage Calculator

Interactive decision model for a fixed-rate mortgage (French amortization).
Born from a real analysis of a 120k USD purchase — 5k down, 115k loan at 7%
fixed over 20 years — and generalized so every input can be tweaked.

It answers four questions:

1. **Prepayment scenarios** — how do extra monthly payments change the payoff
   date and total interest paid?
2. **Sell analysis** — if I sell at the purchase price in year T, what do I
   walk away with, what did I lose (sunk interest + selling costs), and what
   sale price / appreciation would I need to break even as a pure investment?
3. **Buy vs rent** — cumulative interest burned buying vs cumulative rent
   avoided, and the month buying pulls ahead.
4. **Prepay vs invest** — send a monthly budget to the mortgage (guaranteed
   return = the loan rate) or invest it at an alternative compound rate; net
   financial wealth of each strategy over time.

## Contents

| File | Purpose |
|------|---------|
| `mortgage_model.py` | Core math: `Params`, `Model`, amortization schedules, all four analyses, and the Excel workbook builder. Shared by the CLI and the app. |
| `app.py` | Streamlit frontend — sidebar inputs, live charts and tables for each analysis, and a button to download the workbook. |
| `mortgage_analysis.py` | CLI entry point — prints a summary and writes `mortgage_analysis.xlsx`. Edit its `Params(...)` block and rerun. |
| `mortgage_analysis.xlsx` | Generated workbook: inputs, scenario summary, sell analysis, buy-vs-rent, prepay-vs-invest, full amortization schedules, and charts. |

## Usage

Requires [uv](https://docs.astral.sh/uv/) — no other setup.

**Interactive app** (recommended):

```bash
uv run --with streamlit,altair,pandas,openpyxl streamlit run app.py
```

**CLI / regenerate the workbook:**

```bash
uv run mortgage_analysis.py
```

## Model notes

- French (fixed-payment) amortization; extra payments go straight to principal.
- The sell analysis is a *pure investment* view — it deliberately excludes the
  rent avoided by living in the property; the buy-vs-rent tab covers that side.
- Prepay-vs-invest compares net financial wealth (investments − remaining
  debt) and excludes the house itself, since both strategies own it.
