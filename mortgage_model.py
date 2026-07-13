"""Core mortgage math + Excel workbook builder.

Shared by the CLI (mortgage_analysis.py) and the Streamlit app (app.py).
All functions are pure: they take a Params object and return plain data,
so the same numbers feed the terminal summary, the workbook, and the UI.
"""

from dataclasses import dataclass, field
from io import BytesIO

from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


@dataclass(frozen=True)
class Params:
    principal: float = 115_000.0
    annual_rate: float = 0.07
    term_months: int = 240
    down_payment: float = 5_000.0
    extras: tuple[float, ...] = (0, 500, 1_000, 1_400, 1_500)
    monthly_rent: float = 700.0
    invest_rate: float = 0.05
    selling_cost_pct: float = 0.05
    max_extra: float = 1_400.0          # budget for prepay-vs-invest
    horizon_months: int = 240

    @property
    def purchase_price(self) -> float:
        return self.principal + self.down_payment


@dataclass
class MonthRow:
    month: int
    payment: float
    interest: float
    principal_paid: float
    balance: float
    cum_interest: float


def monthly_payment(principal: float, annual_rate: float, n_months: int) -> float:
    r = annual_rate / 12
    if r == 0:
        return principal / n_months
    return principal * r / (1 - (1 + r) ** -n_months)


def amortize(principal: float, annual_rate: float, n_months: int,
             extra: float = 0.0) -> list[MonthRow]:
    """Full schedule with a constant extra principal payment each month."""
    r = annual_rate / 12
    base = monthly_payment(principal, annual_rate, n_months)
    rows: list[MonthRow] = []
    balance = principal
    cum_int = 0.0
    month = 0
    while balance > 0.005 and month < n_months * 2:
        month += 1
        interest = balance * r
        pay = min(base + extra, balance + interest)
        principal_paid = pay - interest
        balance -= principal_paid
        cum_int += interest
        rows.append(MonthRow(month, pay, interest, principal_paid, balance, cum_int))
    return rows


def row_at(rows: list[MonthRow], month: int) -> MonthRow:
    """State at a given month (loan may already be paid off)."""
    if month <= len(rows):
        return rows[month - 1]
    last = rows[-1]
    return MonthRow(month, 0.0, 0.0, 0.0, 0.0, last.cum_interest)


def invest_stream(monthly: float, months: int, annual_rate: float,
                  initial: float = 0.0) -> float:
    """Future value of an initial sum plus a constant monthly contribution."""
    r = annual_rate / 12
    fv = initial * (1 + r) ** months if r else initial
    if monthly:
        fv += monthly * (((1 + r) ** months - 1) / r) if r else monthly * months
    return fv


# ----------------------------------------------------------------------------
# Scenario computation
# ----------------------------------------------------------------------------
@dataclass
class Model:
    """All schedules and derived analyses for one Params set."""
    params: Params
    base_payment: float = 0.0
    schedules: dict[float, list[MonthRow]] = field(default_factory=dict)

    def __post_init__(self):
        p = self.params
        self.base_payment = monthly_payment(p.principal, p.annual_rate,
                                            p.term_months)
        extras = dict.fromkeys(list(p.extras) + [p.max_extra])
        self.schedules = {e: amortize(p.principal, p.annual_rate,
                                      p.term_months, e) for e in extras}

    # --- prepayment scenario summary ---------------------------------------
    def scenario_rows(self) -> list[dict]:
        base_interest = self.schedules[self.params.extras[0]][-1].cum_interest \
            if 0 in self.params.extras else self._base_interest()
        out = []
        for extra in self.params.extras:
            s = self.schedules[extra]
            out.append({
                "extra": extra,
                "total_payment": self.base_payment + extra,
                "payoff_month": len(s),
                "payoff_years": len(s) / 12,
                "total_interest": s[-1].cum_interest,
                "interest_saved": base_interest - s[-1].cum_interest,
            })
        return out

    def _base_interest(self) -> float:
        p = self.params
        return amortize(p.principal, p.annual_rate, p.term_months)[-1].cum_interest

    # --- sell at purchase price ---------------------------------------------
    def sell_rows(self) -> list[dict]:
        p = self.params
        out = []
        for year in range(1, p.term_months // 12 + 1):
            m = year * 12
            for extra in p.extras:
                st = row_at(self.schedules[extra], m)
                sell_cost = p.purchase_price * p.selling_cost_pct
                be_price = (p.purchase_price + st.cum_interest) / (1 - p.selling_cost_pct)
                out.append({
                    "year": year,
                    "extra": extra,
                    "balance": st.balance,
                    "cash_from_sale": p.purchase_price - st.balance,
                    "cum_interest": st.cum_interest,
                    "net_result": -(st.cum_interest + sell_cost),
                    "breakeven_price": be_price,
                    "required_appreciation": be_price / p.purchase_price - 1,
                })
        return out

    # --- buy vs rent ---------------------------------------------------------
    def rent_rows(self) -> list[dict]:
        p = self.params
        base_sched = self.schedules[p.extras[0]] if 0 in p.extras \
            else amortize(p.principal, p.annual_rate, p.term_months)
        out = []
        for row in base_sched:
            cum_rent = p.monthly_rent * row.month
            out.append({
                "month": row.month,
                "interest": row.interest,
                "cum_interest": row.cum_interest,
                "cum_rent": cum_rent,
                "diff": cum_rent - row.cum_interest,
            })
        return out

    def rent_crossover(self) -> int | None:
        for r in self.rent_rows():
            if r["diff"] >= 0:
                return r["month"]
        return None

    # --- prepay vs invest ----------------------------------------------------
    def wealth_prepay(self, month: int) -> float:
        """Net financial wealth (investments − debt): prepay max_extra."""
        p = self.params
        sched = self.schedules[p.max_extra]
        if month <= len(sched):
            return -row_at(sched, month).balance
        freed = self.base_payment + p.max_extra
        return invest_stream(freed, month - len(sched), p.invest_rate)

    def wealth_invest(self, month: int) -> float:
        """Net financial wealth: never prepay, invest max_extra."""
        p = self.params
        base_sched = self.schedules.get(0) or amortize(
            p.principal, p.annual_rate, p.term_months)
        balance = row_at(base_sched, month).balance
        fv = invest_stream(p.max_extra, min(month, len(base_sched)), p.invest_rate)
        if month > len(base_sched):
            fv = invest_stream(self.base_payment + p.max_extra,
                               month - len(base_sched), p.invest_rate, initial=fv)
        return fv - balance

    def wealth_rows(self) -> list[dict]:
        return [{
            "year": y,
            "wealth_prepay": self.wealth_prepay(y * 12),
            "wealth_invest": self.wealth_invest(y * 12),
            "advantage": self.wealth_prepay(y * 12) - self.wealth_invest(y * 12),
        } for y in range(1, self.params.horizon_months // 12 + 1)]


# ----------------------------------------------------------------------------
# Excel workbook
# ----------------------------------------------------------------------------
HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(color="FFFFFF", bold=True)
TITLE_FONT = Font(bold=True, size=13)
MONEY = '#,##0'
MONEY2 = '#,##0.00'


def _style_sheet(ws, title, headers, header_row, widths):
    ws["A1"] = title
    ws["A1"].font = TITLE_FONT
    for col, h in enumerate(headers, 1):
        c = ws.cell(row=header_row, column=col, value=h)
        c.fill = HEADER_FILL
        c.font = HEADER_FONT
        c.alignment = Alignment(horizontal="center")
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = ws.cell(row=header_row + 1, column=1)


def _fmt_money(ws, first_row, last_row, cols, fmt=MONEY):
    for r in range(first_row, last_row + 1):
        for c in cols:
            ws.cell(row=r, column=c).number_format = fmt


def _make_chart(title, y_title, x_title="Month"):
    ch = LineChart()
    ch.title = title
    ch.style = 12
    ch.y_axis.title = y_title
    ch.x_axis.title = x_title
    ch.width, ch.height = 24, 12
    return ch


def build_workbook(model: Model) -> Workbook:
    p = model.params
    wb = Workbook()

    # Inputs
    ws = wb.active
    ws.title = "Inputs"
    inputs = [
        ("Loan principal (USD)", p.principal),
        ("Annual interest rate", p.annual_rate),
        ("Term (months)", p.term_months),
        ("Down payment (USD)", p.down_payment),
        ("Purchase price (USD)", p.purchase_price),
        ("Base monthly payment (USD)", round(model.base_payment, 2)),
        ("Alternative rent (USD/month)", p.monthly_rent),
        ("Investment return (annual)", p.invest_rate),
        ("Selling costs (% of price)", p.selling_cost_pct),
        ("Monthly budget for prepay-vs-invest (USD)", p.max_extra),
    ]
    _style_sheet(ws, "Model inputs", ["Parameter", "Value"], 3, [42, 16])
    for i, (k, v) in enumerate(inputs, 4):
        ws.cell(row=i, column=1, value=k)
        ws.cell(row=i, column=2, value=v)
    for r in (5, 11, 12):
        ws.cell(row=r, column=2).number_format = "0.00%"
    _fmt_money(ws, 4, 4, [2])
    _fmt_money(ws, 6, 10, [2], MONEY2)
    ws.cell(row=13, column=2).number_format = MONEY

    # Scenarios
    ws = wb.create_sheet("Scenarios")
    _style_sheet(ws, "Prepayment scenarios",
                 ["Extra/month", "Total payment/month", "Payoff month",
                  "Payoff (years)", "Total interest paid",
                  "Interest saved vs base"],
                 3, [14, 18, 14, 14, 18, 20])
    for i, row in enumerate(model.scenario_rows(), 4):
        ws.cell(row=i, column=1, value=row["extra"])
        ws.cell(row=i, column=2, value=round(row["total_payment"], 2))
        ws.cell(row=i, column=3, value=row["payoff_month"])
        ws.cell(row=i, column=4, value=round(row["payoff_years"], 1))
        ws.cell(row=i, column=5, value=round(row["total_interest"]))
        ws.cell(row=i, column=6, value=round(row["interest_saved"]))
    _fmt_money(ws, 4, 3 + len(p.extras), [1, 2, 5, 6])

    # Sell analysis
    ws = wb.create_sheet("Sell analysis")
    _style_sheet(ws, f"Selling at the purchase price ({p.purchase_price:,.0f}) "
                     "in year T — net result excludes avoided rent",
                 ["Year", "Extra/month", "Balance owed",
                  "Cash from sale @ purchase price", "Cum. interest paid",
                  "Net result (pure investment)", "Break-even sale price",
                  "Required appreciation"],
                 3, [8, 12, 14, 26, 16, 22, 18, 18])
    r = 4
    for row in model.sell_rows():
        ws.cell(row=r, column=1, value=row["year"])
        ws.cell(row=r, column=2, value=row["extra"])
        ws.cell(row=r, column=3, value=round(row["balance"]))
        ws.cell(row=r, column=4, value=round(row["cash_from_sale"]))
        ws.cell(row=r, column=5, value=round(row["cum_interest"]))
        ws.cell(row=r, column=6, value=round(row["net_result"]))
        ws.cell(row=r, column=7, value=round(row["breakeven_price"]))
        ws.cell(row=r, column=8, value=row["required_appreciation"])
        ws.cell(row=r, column=8).number_format = "0.0%"
        r += 1
    _fmt_money(ws, 4, r - 1, [2, 3, 4, 5, 6, 7])

    # Buy vs rent
    ws = wb.create_sheet("Buy vs rent")
    rent_rows = model.rent_rows()
    _style_sheet(ws, "Money burned buying (interest) vs renting — base "
                     "schedule, no extra payments",
                 ["Month", "Interest this month", "Cum. interest",
                  f"Cum. rent @ {p.monthly_rent:,.0f}",
                  "Rent − interest (cum.)", "Buying ahead?"],
                 3, [8, 18, 14, 16, 20, 14])
    for i, row in enumerate(rent_rows, 4):
        ws.cell(row=i, column=1, value=row["month"])
        ws.cell(row=i, column=2, value=round(row["interest"], 2))
        ws.cell(row=i, column=3, value=round(row["cum_interest"]))
        ws.cell(row=i, column=4, value=round(row["cum_rent"]))
        ws.cell(row=i, column=5, value=round(row["diff"]))
        ws.cell(row=i, column=6, value="YES" if row["diff"] >= 0 else "no")
    _fmt_money(ws, 4, 3 + len(rent_rows), [2, 3, 4, 5])

    # Prepay vs invest
    ws = wb.create_sheet("Prepay vs invest")
    wealth = model.wealth_rows()
    _style_sheet(ws, f"Prepay {p.max_extra:,.0f}/mo ({p.annual_rate:.0%} debt) "
                     f"vs invest it at {p.invest_rate:.0%} — net financial "
                     "wealth (investments − debt), excludes the house itself",
                 ["Year", "Wealth A: prepay all", "Wealth B: invest all",
                  "A − B (prepay advantage)"],
                 3, [8, 20, 20, 24])
    for i, row in enumerate(wealth, 4):
        ws.cell(row=i, column=1, value=row["year"])
        ws.cell(row=i, column=2, value=round(row["wealth_prepay"]))
        ws.cell(row=i, column=3, value=round(row["wealth_invest"]))
        ws.cell(row=i, column=4, value=round(row["advantage"]))
    _fmt_money(ws, 4, 3 + len(wealth), [2, 3, 4])

    # Amortization schedules
    for extra in p.extras:
        ws = wb.create_sheet(f"Amort +{extra:g}")
        sched = model.schedules[extra]
        _style_sheet(ws, f"Amortization — extra {extra:g}/month "
                         f"(total payment {model.base_payment + extra:,.2f})",
                     ["Month", "Payment", "Interest", "Principal", "Balance",
                      "Cum. interest"],
                     3, [8, 12, 12, 12, 14, 14])
        for i, row in enumerate(sched, 4):
            ws.cell(row=i, column=1, value=row.month)
            ws.cell(row=i, column=2, value=round(row.payment, 2))
            ws.cell(row=i, column=3, value=round(row.interest, 2))
            ws.cell(row=i, column=4, value=round(row.principal_paid, 2))
            ws.cell(row=i, column=5, value=round(row.balance, 2))
            ws.cell(row=i, column=6, value=round(row.cum_interest, 2))
        _fmt_money(ws, 4, 3 + len(sched), [2, 3, 4, 5, 6], MONEY2)

    # Charts
    ws_data = wb.create_sheet("ChartData")
    ws_data.sheet_state = "hidden"
    max_len = max(len(model.schedules[e]) for e in p.extras)
    ws_data.cell(row=1, column=1, value="Month")
    for j, extra in enumerate(p.extras, 2):
        ws_data.cell(row=1, column=j, value=f"+{extra:g}/mo")
    for m in range(1, max_len + 1):
        ws_data.cell(row=m + 1, column=1, value=m)
        for j, extra in enumerate(p.extras, 2):
            s = model.schedules[extra]
            if m <= len(s):
                ws_data.cell(row=m + 1, column=j, value=round(s[m - 1].balance, 2))

    chart = _make_chart("Loan balance over time by prepayment scenario",
                        "Balance (USD)")
    data = Reference(ws_data, min_col=2, max_col=1 + len(p.extras),
                     min_row=1, max_row=max_len + 1)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(Reference(ws_data, min_col=1, min_row=2,
                                   max_row=max_len + 1))
    wb["Scenarios"].add_chart(chart, "A11")

    ws_rent = wb["Buy vs rent"]
    chart = _make_chart("Cumulative interest (buying) vs cumulative rent", "USD")
    data = Reference(ws_rent, min_col=3, max_col=4, min_row=3,
                     max_row=3 + len(rent_rows))
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(Reference(ws_rent, min_col=1, min_row=4,
                                   max_row=3 + len(rent_rows)))
    ws_rent.add_chart(chart, "H4")

    ws_pvi = wb["Prepay vs invest"]
    chart = _make_chart(f"Net wealth: prepay {p.max_extra:,.0f}/mo vs invest "
                        f"at {p.invest_rate:.0%}", "Net wealth (USD)", "Year")
    data = Reference(ws_pvi, min_col=2, max_col=3, min_row=3,
                     max_row=3 + len(wealth))
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(Reference(ws_pvi, min_col=1, min_row=4,
                                   max_row=3 + len(wealth)))
    ws_pvi.add_chart(chart, "F4")

    return wb


def workbook_bytes(model: Model) -> bytes:
    buf = BytesIO()
    build_workbook(model).save(buf)
    return buf.getvalue()
