# UBS and the efficiency gap with European peers

UBS reported a cost/income ratio of 81.1% for 2025 and has set an ambition of about 67% by 2028. Large European banks run between 41% and 65%. This project asks how big the gap really is and what closing it requires.

Delivered as an **Excel model** with live formulas and a **five-slide presentation**.

| File | What it is |
| --- | --- |
| `model.xlsx` | Inputs with sources, analysis, and a scenario grid for UBS. Every result is a formula. |
| `slides.pptx` | Five slides with editable charts and speaker notes |
| `tools/build_model.py` | Script that builds the workbook |

## Findings

1. **UBS is 17 to 20 points above Deutsche Bank, BNP Paribas and Barclays** on cost/income (81.1% against 64.5%, 61.2% and 60.8%). Santander, a retail bank, is at 41.2%.
2. **Two thirds of the distance to UBS's own target is the Credit Suisse integration.** UBS booked USD 4.6bn of integration-related and one-off items in 2025. Without them the ratio is 71.8%, which explains 9.3 of the 14.1 points to 67%.
3. **The remaining task is the same size as its peers'.** Without those items UBS needs costs to grow 2.3 points a year slower than revenues until 2028. Deutsche Bank needs 2.4 and BNP Paribas 2.9 to reach their own targets.

| Bank | Cost/income 2025 | Target 2028 | Required jaws per year |
| --- | --- | --- | --- |
| UBS, reported | 81.1% | ~67% | 6.2 points |
| UBS, without integration items | 71.8% | ~67% | 2.3 |
| Barclays | 60.8% | low 50s (53% assumed) | 4.5 |
| BNP Paribas | 61.2% | below 56% | 2.9 |
| Deutsche Bank | 64.5% | below 60% | 2.4 |
| Santander | 41.2% | not used | |

Required jaws = how much slower costs must grow than revenues each year: `1 - (target / current)^(1/3)`.

## The model

- **Inputs.** Revenue, operating costs, prior-year ratio and 2028 target for each bank, each with its source. Blue cells are published figures, yellow cells are assumptions.
- **Analysis.** Ratios, gaps, the cost cut or revenue growth each target implies, and the split of UBS's gap into integration and the rest.
- **UBS scenarios.** The 2028 ratio for each combination of annual revenue and cost growth. Cells that reach the target turn green.

## Sources

Full-year 2025 results as published by each bank between January and March 2026: UBS fourth-quarter 2025 report and Annual Report 2025; Deutsche Bank media releases of 29 January and 12 March 2026; BNP Paribas press release of 5 February 2026; Barclays 2025 Results Announcement of 10 February 2026; Santander fourth-quarter 2025 shareholder report.

## Limits

- One year of group-level figures, without divisional detail.
- Banks define operating costs and adjustments differently, so the ratios are only roughly comparable. Business mix explains part of the differences.
- The 71.8% removes UBS's integration-related cost items and keeps reported revenue. UBS's own underlying ratio (75.2%) also adjusts revenue.
- BNP Paribas's 2024 ratio is derived from published growth rates. Barclays's 2028 target is an assumption within its "low 50s" guidance.
- Targets are the banks' own ambitions and not forecasts. Nothing here is investment advice.

Author: Miguel Requena Micó
