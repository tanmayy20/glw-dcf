# Corning (GLW) — Discounted Cash Flow Valuation

A five-year unlevered free cash flow DCF of **Corning Inc. (NYSE: GLW)**. It has bear, base and bull scenarios built around management's Springboard sales targets, a CAPM-based WACC, two terminal-value methods, a reverse DCF and sensitivity tables. This is a companion to my [GLW trading comps](https://github.com/tanmayy20/glw-trading-comps) project.

![DCF scenarios](output/dcf_scenarios.png)

## Results (closing price $118.17, 1 Dec 2026; WACC 9.9%)

| Scenario | Perpetuity growth (3%) | Exit multiple (15x EBITDA) | Blended | vs. current |
|---|---|---|---|---|
| Bear | $42 | $77 | **$60** | –50% |
| **Base** | $63 | $111 | **$87** | **–26%** |
| Bull | $80 | $139 | **$109** | –7% |

**What the price implies (reverse DCF, base case):** to justify $118, you need either **~6.3% perpetual growth after 2031** or a **~16x EBITDA exit multiple**. Neither is impossible, but both assume the growth from AI data centers lasts well beyond the forecast period.

**Takeaways**
- Even the bull case, which assumes Corning hits its internal plan of a $40bn sales run rate by 2030 with 22% margins, gives a value slightly below today's price. The current price needs either growth beyond 2031 or a lower discount rate than 9.9%.
- The interest rate environment matters a lot. The 10-year Treasury is near 5%. At an 8.9% WACC (one point lower), the base case exit-multiple value rises to $116, close to the current price.
- The two terminal-value methods disagree. A 15x exit implies ~6% perpetual growth, while 3% perpetual growth implies only ~8x EBITDA. The gap shows how much of Corning's value depends on how long its growth phase lasts.
- This ties to the comps project. At 1 Dec closes, Corning trades in line with peers on EV/EBITDA (~27x) but at a ~50% premium on P/E. The 15x exit multiple used here is the peer 25th percentile, a deliberately "mature" multiple for 2031.

## Scenario design

| | Revenue path | EBIT margin | Anchor |
|---|---|---|---|
| Bear | FY27 +15%, fading to +4% → $28bn FY31 | 16–17% | Springboard targets missed |
| Base | FY27 = consensus $23.6bn → $35bn FY31 | 18.5% → 20% | Management's high-confidence plan ($27bn run rate end-2028, $35bn end-2030); "at or above 20%" margin target |
| Bull | FY27 +24% → $41bn FY31 | 19.5% → 22% | Internal plan ($30bn run rate end-2028, $40bn end-2030) |

## Key assumptions

| Input | Value | Basis |
|---|---|---|
| Risk-free rate | 5.0% | 10-yr UST, Oct–Nov 2026 range ~4.97–5.13% |
| Beta | 1.25 | Average of published 5-yr betas (1.12–1.33) |
| Equity risk premium | 4.25% | Damodaran implied US ERP, start of 2026 (4.23%) |
| Cost of equity | 10.3% | CAPM |
| Pre-tax cost of debt | 6.0% | Risk-free rate + ~100bp investment-grade spread |
| WACC | 9.9% | 92% equity / 8% debt at market values |
| Tax rate | 18% | Between FY25 effective rate (15.1%) and 5-year average |
| D&A / capex | 8.0% → 7.0% / 9.5% → 7.5% of revenue | Historical levels; capex stays above D&A so the business keeps growing |
| Net working capital | 24% of revenue | FY25 24.8%, LTM 26.2% |
| Terminal growth / exit multiple | 3.0% / 15.0x | Exit multiple = peer 25th percentile (15.1x) from the comps; the peer median is 26.6x |

## Workbook structure — `output/GLW_DCF.xlsx`

| Tab | Contents |
|---|---|
| **Summary** | Implied prices, upside, market-implied growth and multiple, chart |
| **Assumptions** | Market data, **scenario selector (cell B14)**, growth and margin by scenario, reinvestment |
| **WACC** | CAPM cost of equity, cost of debt, market-value weights |
| **Historicals** | FY2021–FY2025 and LTM: revenue, EBIT, EBITDA, capex, FCF, working capital, tax rate |
| **DCF** | FY27–FY31 unlevered FCF, mid-year discounting, both terminal values, equity bridge, reverse DCF |
| **Sensitivity** | Implied price vs. WACC × terminal growth, and WACC × exit multiple |

Every output is a live formula. Change the scenario selector or any blue input and the whole model updates. The sensitivity grids recalculate the full DCF in each cell, so they don't rely on Excel data tables.

## How to rebuild

```bash
pip install openpyxl
python build_dcf.py   # writes output/GLW_DCF.xlsx
```

Open the file in Excel to calculate it. All assumptions are at the top of `build_dcf.py` and on the Assumptions tab.

## Methodology

- **Unlevered FCF** = EBIT × (1 – tax) + D&A – capex – increase in net working capital
- **Discounting:** mid-year convention from a 31-Dec-2026 valuation date. The terminal value is discounted from the end of FY2031.
- **Equity value** = enterprise value – net debt ($6.9bn, 30 Jun 2026) – minority interest ($0.6bn)
- **Reverse DCF:** solves for the perpetuity growth rate (or exit multiple) that makes the DCF equal today's enterprise value

## Limitations

- Stock-based compensation (~$420mm LTM) is treated as a real expense and isn't added back, which is the conservative choice.
- EBIT is on a GAAP-like basis. Management's "core" margins exclude restructuring and FX items, so they run higher.
- The balance sheet is as of 30 Jun 2026, so free cash flow generated in H2 2026 isn't counted.
- Basic share count. Options and RSUs (treasury stock method) and the pension deficit aren't modelled.
- A five-year explicit forecast is short for a company still growing double digits. A 10-year, three-stage DCF would be a natural next step.

## Sources

Corning 10-K FY2025 and Springboard investor materials (May 2026); StockAnalysis.com (historicals and consensus); Nasdaq.com (closing price, 1 Dec 2026); StockAnalysis, CNBC and Motley Fool (beta); Trading Economics (Treasury yields); Aswath Damodaran (equity risk premium).

---
*Built by Tanmay Singh, MSc Applied Finance, Singapore Management University. For educational purposes only; not investment advice.*
