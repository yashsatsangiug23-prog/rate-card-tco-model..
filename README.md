# IT Services Rate-Card Benchmark & Bid Evaluation (TCO) Model

An Excel model for a 3-year **Application Development & Maintenance (ADM)** outsourcing deal with 15 FTEs. It works in three steps:

1. Benchmarks IT labour rates using public data.
2. Evaluates three vendor bids on 3-year total cost of ownership (TCO) and quality.
3. Recommends a vendor and sizes the negotiation levers.

Every result is a live Excel formula. Change a blue input cell and the whole model recalculates.

## Files

| File | What it is |
|---|---|
| `IT_Rate_Card_Benchmark_TCO_Model.xlsx` | The model, with 8 sheets (listed below) |
| `One_Page_Note_Rate_Card_TCO.pdf` | One-page client-style note: recommendation, results, insights and levers |
| `data/gsa_calc_it_rates_clean.csv` | 24,635 cleaned rate records used for the benchmark |
| `scripts/clean_gsa.py` | Filters and de-duplicates the raw GSA CALC+ pull and assigns experience bands |
| `scripts/build_model.py` | Builds the workbook (openpyxl), with all formulas, formats and charts |

## Model structure

`Cover` > `Assumptions` > `Rate_Data` > `Rate_Benchmark` > `Bids` > `TCO_Model` > `Evaluation` > `Sensitivity`

- **Rate_Benchmark** shows P25 / P50 / P75 hourly rates for 5 roles × 3 experience bands. The percentiles are calculated in Excel straight from the raw records (`PERCENTILE` over each band's block of rows). Offshore rates are onshore × an assumed offshore ratio.
- **TCO_Model** costs each bid and the P50 / P25 benchmarks as FTEs × blended rate × billable hours:
  - Blended rate = onshore × (1 − offshore mix) + offshore × offshore mix.
  - Rates rise by COLA each year, and FTEs fall by the productivity commitment.
  - The one-time transition fee is added in Year 1.
  - A check column re-derives each TCO a second way.
- **Evaluation** scores each bid 60% on cost and 40% on quality, ranks the vendors, recommends one, and estimates four negotiation levers:
  - Cap each rate at P50.
  - Cap COLA.
  - Raise the offshore mix to the target.
  - Raise the productivity commitment to the target.
- **Sensitivity** shows 3-year TCO across offshore mix (50–85%) × COLA (2–6%) for any vendor picked from a dropdown.

## Headline results (base case)

| | Vendor A | Vendor B | Vendor C | P50 (fair) | P25 (aggressive) |
|---|---|---|---|---|---|
| 3-year TCO | $7.89M | $5.75M | $5.04M | $5.56M | $4.67M |
| vs. P50 | +41.9% | +3.4% | −9.3% | – | −15.9% |
| Weighted score (rank) | 73.6 (3) | **84.6 (1)** | 84.0 (2) | | |

**Recommendation: Vendor B.** It sits 3.4% above fair market. Capping rates at P50 ($131k) and COLA at 3% ($79k) saves **$0.21M (3.7%)** and brings it to about fair market.

## Data source and caveats

- **Rates:** U.S. General Services Administration **CALC+** ceiling rates (`api.gsa.gov/acquisition/calc/v3`), pulled 13 Dec 2026.
  - Filtered to 5 IT roles, no security clearance, $20–$350/hr, and de-duplicated.
  - Experience bands: Junior 0–3, Mid 4–7, Senior 8+ minimum years.
- GSA figures are US federal **ceiling** prices, so they sit above typical commercial rates. Use them for relative comparison.
- The **offshore ratio (30%)** and all target levels are stated assumptions, not observed data. They are marked in yellow on `Assumptions`.
- **The vendors and bids are hypothetical.** They were built for this exercise and are not real companies or real proposals.
- Lever savings are estimated one at a time and then added, so overlaps between levers are ignored.
