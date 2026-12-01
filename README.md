# Demand & Purchase Planning — set-top boxes (Excel model)

From a sales forecast to purchase orders: a planning model for a set-top box producer with two models (HD and 4K). It forecasts demand, explodes it into components, plans purchase orders for each component with MOQ, order multiples, lead times and safety stock, and tests the response to a chipset shortage.

> **Data note.** All data is synthetic (NDA-safe). The case is set in **2018–2021**, the years when I planned purchasing of set-top box components; 2021 is the year of the global chip shortage. Same company as my other procurement cases ([Kraljic](https://github.com/JuliaVMosina/spend-analysis-kraljic), [TCO](https://github.com/JuliaVMosina/tco-quote-comparison), [Scorecard](https://github.com/JuliaVMosina/supplier-scorecard-dashboard)).

![Forecast](assets/forecast.png)

## Key results (plan for 2021)
| | |
|---|---|
| Forecast 2021 | **640,000 boxes** (+5%): 4K +15% to 407k, HD −8% to 233k |
| Forecast accuracy | **MAPE 6.5–6.6%** in a backtest (model fitted on 2018–2019, tested on actual 2020) |
| Purchase orders to release | **€11.9M** for 10 components |
| Average stock value | **€0.55M** at month end |
| Past-due orders | **1 component** (power adapters) needs expediting at the start of the year |
| Chipset shortage (70% allocation, lead time 16 → 30 weeks) | **Pre-buying the gap costs ~€34k vs ~€792k lost margin** — saving ~€758k |

![Summary](assets/sheet-summary.png)

## How the model works
1. **Forecast** — classical decomposition: seasonal index per month (Q4 peak) × linear trend on deseasonalised units, separately for HD and 4K. Backtest on the last year gives the forecast error.
2. **Bill of materials** — one of each component per box: main board PCBA, SoC chipset, power adapter, remote control, enclosure, HDMI cable, packaging. Shared parts follow total demand, model-specific parts follow their model.
3. **Safety stock** — z × σ × average monthly requirement × √(lead time in months); σ comes from the backtest error.
4. **Purchase plan (MRP logic)** — requirement = next month's forecast (one month for assembly); a receipt is planned when stock would fall below safety stock, at least the MOQ and rounded to the order multiple; the order is released lead-time months earlier. Receipts needed inside the lead time are flagged as past due.
5. **Shortage scenario** — four responses compared: do nothing, pre-buy the gap, move 30% of volume to the second source, or both.

![Purchase plan](assets/sheet-purchase-plan.png)

![Shortage scenario](assets/sheet-shortage-scenario.png)

## Workbook
| Sheet | Content |
|---|---|
| Summary | Key numbers and recommendations |
| Assumptions | Service level, holding cost, shortage parameters, second-source terms (blue = editable) |
| Sales History | Monthly units 2018–2020 and forecast helper columns |
| Forecast | Seasonal indices, trend, 2021 forecast, 2020 backtest, chart |
| Components | Bill of materials with cost, lead time, MOQ, order multiple, stock, open POs, safety stock |
| Purchase Plan | Month-by-month plan for 10 components, order values, stock value |
| Shortage Scenario | Chipset allocation: four options and the cheapest response |

All results are live formulas: change a lead time, an MOQ, the service level or the allocation and the plan updates.

## Repository
```
Demand_Purchase_Planning.xlsx   the model
python/generate_data.py         synthetic sales history and component master data (seed 11)
python/build_model.py           builds the workbook with formulas (openpyxl)
data/*.csv                      source tables
assets/                         chart and sheet images
```

**Tools:** Excel (forecasting, MRP logic, scenarios) · Python (pandas, openpyxl) · Julia Mosina · 2026
