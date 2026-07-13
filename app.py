"""Interactive frontend for the mortgage decision model.

Run:
    uv run --with streamlit,altair,pandas,openpyxl streamlit run app.py

Tweak any input in the sidebar and every table/chart recalculates instantly.
The Download button exports the same multi-sheet .xlsx the CLI produces.
"""

import altair as alt
import pandas as pd
import streamlit as st

from mortgage_model import Model, Params, workbook_bytes

st.set_page_config(page_title="Mortgage Decision Model", page_icon="🏠",
                   layout="wide")

# Validated categorical palette (dataviz reference palette, slots 1-5).
LIGHT = ["#2a78d6", "#1baf7a", "#eda100", "#008300", "#4a3aa7"]
DARK = ["#3987e5", "#199e70", "#c98500", "#008300", "#9085e9"]
try:
    IS_DARK = st.context.theme.type == "dark"
except Exception:
    IS_DARK = False
PALETTE = DARK if IS_DARK else LIGHT
GRID = "#2c2c2a" if IS_DARK else "#e1e0d9"
MUTED = "#898781"


def styled(chart: alt.Chart) -> alt.Chart:
    return chart.configure_axis(
        gridColor=GRID, labelColor=MUTED, titleColor=MUTED, domainColor=GRID,
    ).configure_legend(labelColor=MUTED, titleColor=MUTED).configure_view(
        strokeWidth=0)


def line_chart(df: pd.DataFrame, x: str, y: str, series: str,
               x_title: str, y_title: str, order: list[str]) -> alt.Chart:
    scale = alt.Scale(domain=order, range=PALETTE[: len(order)])
    return styled(
        alt.Chart(df).mark_line(strokeWidth=2).encode(
            x=alt.X(x, title=x_title),
            y=alt.Y(y, title=y_title, axis=alt.Axis(format=",.0f")),
            color=alt.Color(series, scale=scale, sort=order,
                            legend=alt.Legend(title=None)),
            tooltip=[alt.Tooltip(x, title=x_title),
                     alt.Tooltip(series, title="Series"),
                     alt.Tooltip(y, title=y_title, format=",.0f")],
        ).interactive()
    )


# ----------------------------------------------------------------------------
# Sidebar inputs
# ----------------------------------------------------------------------------
with st.sidebar:
    st.header("Inputs")
    principal = st.number_input("Loan principal (USD)", 1_000, 2_000_000,
                                115_000, step=5_000)
    rate_pct = st.number_input("Annual interest rate (%)", 0.1, 30.0, 7.0,
                               step=0.25)
    term_years = st.number_input("Term (years)", 1, 40, 20)
    down = st.number_input("Down payment (USD)", 0, 1_000_000, 5_000,
                           step=1_000)
    extras_txt = st.text_input("Extra-payment scenarios (USD/mo, comma-sep.)",
                               "0, 500, 1000, 1400, 1500")
    st.divider()
    rent = st.number_input("Alternative rent (USD/month)", 0, 20_000, 700,
                           step=50)
    invest_pct = st.number_input("Investment return (% annual)", 0.0, 30.0,
                                 5.0, step=0.25)
    sell_cost_pct = st.number_input("Selling costs (% of price)", 0.0, 20.0,
                                    5.0, step=0.5)
    max_extra = st.number_input("Monthly budget for prepay-vs-invest (USD)",
                                0, 20_000, 1_400, step=100)

try:
    extras = tuple(sorted({float(x) for x in extras_txt.split(",") if x.strip()}))[:5]
    assert extras
except (ValueError, AssertionError):
    st.sidebar.error("Scenarios must be comma-separated numbers (max 5 used).")
    extras = (0, 500, 1_000, 1_400, 1_500)

params = Params(
    principal=principal, annual_rate=rate_pct / 100,
    term_months=int(term_years * 12), down_payment=down, extras=extras,
    monthly_rent=rent, invest_rate=invest_pct / 100,
    selling_cost_pct=sell_cost_pct / 100, max_extra=max_extra,
    horizon_months=int(term_years * 12),
)
model = Model(params)
labels = [f"+{e:g}/mo" for e in extras]

st.title("Mortgage Decision Model")
c1, c2, c3, c4 = st.columns(4)
c1.metric("Base payment", f"{model.base_payment:,.0f} /mo")
base_interest = model.scenario_rows()[0]["total_interest"] if 0 in extras \
    else model._base_interest()
c2.metric("Total interest (no extras)", f"{base_interest:,.0f}")
crossover = model.rent_crossover()
c3.metric("Buy beats rent from", f"month {crossover}" if crossover else "never")
adv10 = model.wealth_prepay(120) - model.wealth_invest(120)
c4.metric("Prepay advantage @ yr 10", f"{adv10:,.0f}")

st.sidebar.divider()
st.sidebar.download_button(
    "Download .xlsx", workbook_bytes(model), "mortgage_analysis.xlsx",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    width="stretch")

tab1, tab2, tab3, tab4 = st.tabs(
    ["Prepayment scenarios", "Sell analysis", "Buy vs rent",
     "Prepay vs invest"])

# --- Tab 1: prepayment scenarios ---------------------------------------------
with tab1:
    rows = []
    for extra, label in zip(extras, labels):
        for r in model.schedules[extra]:
            rows.append({"Month": r.month, "Scenario": label,
                         "Balance": round(r.balance, 2)})
    st.altair_chart(
        line_chart(pd.DataFrame(rows), "Month:Q", "Balance:Q", "Scenario:N",
                   "Month", "Loan balance (USD)", labels),
        width="stretch")
    summary = pd.DataFrame(model.scenario_rows()).rename(columns={
        "extra": "Extra/mo", "total_payment": "Total payment/mo",
        "payoff_month": "Payoff month", "payoff_years": "Payoff (years)",
        "total_interest": "Total interest", "interest_saved": "Interest saved"})
    st.dataframe(summary.style.format("{:,.0f}").format(
        {"Payoff (years)": "{:.1f}", "Total payment/mo": "{:,.2f}"}),
        hide_index=True, width="stretch")

# --- Tab 2: sell analysis ------------------------------------------------------
with tab2:
    st.caption("Pure-investment view: selling at the purchase price of "
               f"{params.purchase_price:,.0f}, excluding the rent you avoided "
               "by living there.")
    sell = pd.DataFrame(model.sell_rows())
    sell["Scenario"] = sell["extra"].map(
        dict(zip(extras, labels)))
    st.altair_chart(
        line_chart(sell.rename(columns={"year": "Year",
                                        "breakeven_price": "Break-even price"}),
                   "Year:Q", "Break-even price:Q", "Scenario:N",
                   "Year of sale", "Break-even sale price (USD)", labels),
        width="stretch")
    with st.expander("Full table"):
        st.dataframe(sell.rename(columns={
            "year": "Year", "balance": "Balance owed",
            "cash_from_sale": "Cash from sale", "cum_interest": "Cum. interest",
            "net_result": "Net result", "breakeven_price": "Break-even price",
            "required_appreciation": "Required appreciation"})
            .drop(columns=["extra"])
            .style.format("{:,.0f}", subset=["Balance owed", "Cash from sale",
                                             "Cum. interest", "Net result",
                                             "Break-even price"])
            .format({"Required appreciation": "{:.1%}"}),
            hide_index=True, width="stretch")

# --- Tab 3: buy vs rent ---------------------------------------------------------
with tab3:
    rent_df = pd.DataFrame(model.rent_rows())
    long = rent_df.melt(id_vars="month",
                        value_vars=["cum_interest", "cum_rent"],
                        var_name="Series", value_name="USD")
    long["Series"] = long["Series"].map({
        "cum_interest": "Cumulative interest (buying)",
        "cum_rent": f"Cumulative rent @ {rent:,.0f}"})
    series_order = ["Cumulative interest (buying)",
                    f"Cumulative rent @ {rent:,.0f}"]
    st.altair_chart(
        line_chart(long, "month:Q", "USD:Q", "Series:N", "Month",
                   "Cumulative cost (USD)", series_order),
        width="stretch")
    if crossover:
        st.caption(f"Renting becomes cumulatively more expensive than the "
                   f"interest you burn buying at **month {crossover}** "
                   f"(year {crossover / 12:.1f}).")
    else:
        st.caption("At this rent, cumulative rent never catches up with "
                   "cumulative interest within the loan term.")
    with st.expander("Full table"):
        st.dataframe(rent_df.rename(columns={
            "month": "Month", "interest": "Interest this month",
            "cum_interest": "Cum. interest", "cum_rent": "Cum. rent",
            "diff": "Rent − interest"}).style.format("{:,.0f}"),
            hide_index=True, width="stretch")

# --- Tab 4: prepay vs invest -----------------------------------------------------
with tab4:
    st.caption(f"Net financial wealth (investments − remaining debt), house "
               f"excluded. Budget: {max_extra:,.0f}/mo either prepaying "
               f"{rate_pct:.1f}% debt or invested at {invest_pct:.1f}%.")
    wealth = pd.DataFrame(model.wealth_rows())
    long = wealth.melt(id_vars="year",
                       value_vars=["wealth_prepay", "wealth_invest"],
                       var_name="Series", value_name="USD")
    long["Series"] = long["Series"].map({
        "wealth_prepay": "A: prepay the budget",
        "wealth_invest": "B: invest the budget"})
    series_order = ["A: prepay the budget", "B: invest the budget"]
    st.altair_chart(
        line_chart(long, "year:Q", "USD:Q", "Series:N", "Year",
                   "Net wealth (USD)", series_order),
        width="stretch")
    with st.expander("Full table"):
        st.dataframe(wealth.rename(columns={
            "year": "Year", "wealth_prepay": "A: prepay",
            "wealth_invest": "B: invest", "advantage": "A − B"})
            .style.format("{:,.0f}"),
            hide_index=True, width="stretch")
