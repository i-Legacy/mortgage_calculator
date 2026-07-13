# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1"]
# ///
"""Mortgage decision model — CLI entry point.

Computes all scenarios and writes mortgage_analysis.xlsx.
Edit the Params(...) call below and rerun:  uv run mortgage_analysis.py
For an interactive UI, run the Streamlit app instead:
    uv run --with streamlit,altair,pandas,openpyxl streamlit run app.py
"""

from pathlib import Path

from mortgage_model import Model, Params, build_workbook

params = Params(
    principal=115_000,
    annual_rate=0.07,
    term_months=240,
    down_payment=5_000,
    extras=(0, 500, 1_000, 1_400, 1_500),
    monthly_rent=700,
    invest_rate=0.05,
    selling_cost_pct=0.05,
    max_extra=1_400,
    horizon_months=240,
)

model = Model(params)
out = Path(__file__).parent / "mortgage_analysis.xlsx"
build_workbook(model).save(out)

print(f"Base payment: {model.base_payment:,.2f}/month "
      f"({params.principal:,.0f} @ {params.annual_rate:.1%}, "
      f"{params.term_months} months)")
print(f"{'Extra':>7} {'Payoff':>8} {'Years':>6} {'Interest':>10} {'Saved':>10}")
for row in model.scenario_rows():
    print(f"{row['extra']:>7,.0f} {row['payoff_month']:>8} "
          f"{row['payoff_years']:>6.1f} {row['total_interest']:>10,.0f} "
          f"{row['interest_saved']:>10,.0f}")

crossover = model.rent_crossover()
if crossover:
    print(f"\nBuy-vs-rent crossover (cum. rent >= cum. interest): "
          f"month {crossover} (year {crossover / 12:.1f})")

for y in (10, params.horizon_months // 12):
    a, b = model.wealth_prepay(y * 12), model.wealth_invest(y * 12)
    print(f"Prepay vs invest @ year {y}: A={a:,.0f}  B={b:,.0f}  "
          f"advantage={a - b:,.0f}")

print(f"\nWrote {out}")
