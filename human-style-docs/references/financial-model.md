# Financial model standard

The house format, with formula discipline from three public standards: the PwC Global Financial Modeling Guidelines, the FAST Standard and the ICAEW Financial Modelling Code. Build with `scripts/model_kit.py`: it lays out the house format, enforces most rules below by construction, recalculates the workbook in LibreOffice and audits it. If the user attaches a model template, copy its tab structure, layout and formats exactly instead.

## Tabs, in this order
1. **Title** - "Financial Model" and the project name in 30 pt bold, the period on one line, "Last update: DD.MM.YYYY" in 20 pt bold. Below it, "How to read this model": purpose, intended users, status, version, scenario switch, integrity checks (OK or ERROR), alerts triggered, a format key and contents with links to every sheet.
2. **Glossary** - terms in bold in column B, plain definitions in column C, grouped under bold group names.
3. **Summary** - key figures by year (customers, ARR, revenue by stream, gross profit and margin, EBITDA and margin, net income, closing cash, valuation) and a scenario comparison block.
4. **Assumptions** - every input lives here and nowhere else. Columns: label, unit, values by year, source ID, comment. Values that do not change over time sit in the first year column. Inputs that differ by scenario get one row per scenario plus a bold "selected scenario" row picked by one scenario switch.
5. **Volumes (monthly)** - customers, new customers by channel, churn, renewals, seats or units. The timing flags sit at the top of this sheet.
6. **Revenue (monthly)** - one block per revenue stream, then total revenue.
7. **Team (monthly)** - headcount by function, loaded cost per head with yearly raises, payroll.
8. **Costs (monthly)** - cost of revenue and operating costs.
9. **Unit economics** - price, direct costs, gross profit per customer, acquisition cost and payback by channel, lifetime value.
10. **Financial statements (monthly)** - P&L, cash flow, fixed assets, working capital and balance sheet on one sheet. The check rows sit at the bottom, with the total of check failures, which must be zero, and the alerts.
11. **Financial statements (Annual)** - the same lines by model year: flows summed with SUMIFS on the year row, balances taken at year end.
12. **Valuation** - value at the chosen revenue or ARR multiple by year; today's value; sensitivity to the discount rate; value before and after the round and the investor's share; comparable companies.
13. **WACC** - risk-free rate, equity risk premium and industry beta, CAPM cost of equity, company-specific premiums one per row with a note on when each falls away, debt to equity, cost of debt, tax rate, the calculated WACC.
14. **Sources** - columns ID, Block, Item, Value, Source, Link, Date, How it is used. IDs C1, C2 for company data and S01, S02 for public sources; the Assumptions sheet cites these IDs.

Drop tabs the model does not need (a model without a round needs no Valuation), never rename the ones it keeps.

## Layout
- Arial 10 on every sheet, black text only, gridlines off. No fills except grey (#D9D9D9) section bars with the section name in bold.
- Column A labels (width about 56), column B the unit ("usd", "%", "FTE", "months"), values from column C (width about 13).
- Monthly sheets: row 1 month end, row 2 model year, row 3 month number; one column per month for the whole forecast. Annual sheets: row 1 year, row 2 model year. Panes frozen under row 3 and right of column B.
- Headings, subheadings and key totals in bold with a thin rule above (total revenue, gross profit, EBITDA, net income, closing cash, ARR, valuation results). Sub-items indented with five spaces.
- Number formats: amounts and counts `#,##0_);(#,##0);-` (negatives in parentheses, zero as a dash); percentages `0.0%`; multiples `0.0"x"`; dates dd.mm.yyyy.
- Inputs are black like everything else and are found by where they live: only on Assumptions. If `brand.md` asks for it, input cells get a pale fill or the banking convention of blue font.
- No hidden rows, columns or sheets; no merged cells.

## Formulas
- One formula per row, copied unchanged across every month or year, with the same logic for actual and forecast periods.
- No numbers typed into formulas except universal constants such as 0, 1, 2, 12 and 365. Every assumption lives on Assumptions with a source ID.
- Each calculation in its own block: ingredients linked in above, the result in the last row. Links point to the original row, never to another link.
- Timing by flags, not by conditions: `= revenue * forecast_flag`, not `= IF(date > start, revenue, 0)`. Flags are calculated once, at the top of the first monthly sheet.
- Balances by corkscrew: opening (the previous closing, plus the opening input in the first month), additions, reductions, closing. Previous-month references are wrapped in N() because the column before the first month holds the unit.
- Short formulas, explainable in about 30 seconds. Split anything with three or more levels of brackets.
- Not allowed: circular references and iterative calculation (charge interest on the opening balance), OFFSET, INDIRECT, nested IF, VLOOKUP and HLOOKUP (use INDEX with MATCH), IFERROR or ISERROR that hide errors, external links, macros, number formats that change units.
- Signs: workings are normally positive, with labels saying the direction ("Operating costs"); statements show inflows positive and outflows negative. Flip signs explicitly with `-1 *`.

## Checks and alerts
- **Checks** must be zero in every month and every scenario: the balance sheet balances, net cash flow equals the change in cash, statement lines equal their source rows. Each check row shows 1 in a month where it fails; the total of check failures feeds the Title.
- **Alerts** flag commercial problems that can legitimately happen in some scenarios: cash below zero, a covenant breach, growth or margins outside a sensible range. They are shown, never hidden, and do not turn the integrity check red.

## Scenarios and sensitivities
- A scenario switch on Assumptions (1 Base, 2 Low, 3 High) and a selected-scenario row for each input that differs.
- The scenario comparison block on Summary is filled by recalculating each scenario (`snapshot_scenarios()`), so all three are visible at once. It is dated; refresh it after changing inputs.
- Sensitivity steps are inputs on Assumptions, not numbers inside formulas.

## Rates and sources
- Risk-free rate: the 10-year government bond yield in the model's currency (for U.S. dollars, the 10-year Treasury from the Federal Reserve H.15 release).
- Equity risk premium, industry betas and country risk premiums: Damodaran's datasets, with the date of the file used.
- Tax rate: the current statutory rate for the company's country, cited from the tax authority or the tax code, never from memory.

## Valuation
- Early-stage company: value at the end of the valuation year = ARR (or revenue) times a sourced multiple, discounted to today at the WACC. Show value before and after the round, the investor's share and a sensitivity to the discount rate.
- A DCF with a terminal value only for a business with stable cash flows. Never show two methods side by side when their results contradict each other; show them as ranges on one football-field chart in the documents.

## Using model_kit
```python
import sys; sys.path.insert(0, "scripts")
from model_kit import Model, audit, recalc, preview
m = Model("Company", start="2026-01-31", periods=36, purpose="...", users="...", lang="en")  # lang="ru" for Russian
S = m.annual_sheet("Summary", front=True)            # created first so it sits before Assumptions
A = m.assumptions
A.section("Opening balances")
A.const("cust_0", "Customers", "#", 140, source="C1")
A.scenario("new", "New customers per month", "#", {"Base": [25, 44, 56], "Low": [15, 25, 30], "High": [32, 55, 70]})
A.annual("price", "Price per customer per month", "usd", [105, 120, 130], source="C4")
V = m.sheet("Volumes (monthly)")
V.lookup("new_m", "New customers", "#", "new", indent=True)
V.corkscrew("cust", "Customers", "#", opening="cust_0", adds=["new_m"])
R = m.sheet("Revenue (monthly)")
R.lookup("price_m", "Price per customer", "usd", "price", indent=True)
R.calc("revenue", "Revenue", "usd", "{cust} * {price_m}", bold=True)
F = m.sheet("Financial statements (monthly)", kind="statements")   # checks go to its bottom
S.flow("s_rev", "revenue", "Revenue", bold=True)
m.check("Balance sheet balances", "{assets} - {equity}")   # rows defined on the statements sheet
m.alert("Cash below zero", "{cash} < 0")
m.glossary([("Terms", [("ARR", "Annual recurring revenue ...")])])
m.source("C1", "Customers", "Customers at start", "140", "Billing system")
m.save("model.xlsx")
m.snapshot_scenarios(["s_rev"])                      # scenario comparison on Summary
```
Tokens in formulas: `{key}` the same period of another row, `{key@prev}` the previous period, `{key:const}` a constant, `{key:row}` a whole annual row, `{key@y=2}` model year 2. Time tokens on monthly sheets: period_end, model_year, period_no, actual_flag, forecast_flag, first_flag, year_end_flag and flags made with `m.flag()`. Single values (valuation, WACC) use `scalar()`. `samples/build_model.py` in the repository is a complete example with all 14 tabs.

## Before delivery
1. `python3 scripts/model_kit.py audit model.xlsx` - no issues. It also works on models not built with the kit.
2. `python3 scripts/model_kit.py recalc model.xlsx` - zero formula errors, zero check failures.
3. Switch every scenario, recalculate, and confirm the checks stay at zero and Summary and Valuation move as expected.
4. `preview()` and look at the Title, Assumptions, Summary and statements pages.
5. `python3 scripts/lint.py model.xlsx` - no service notes or disclaimers in labels and comments.
6. Every number quoted in the documents matches the model.
7. File name: Company_Model_v1.0_YYYY-MM-DD.xlsx.
