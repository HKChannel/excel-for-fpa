# Excel for FP&A — Companion Model Pack (`FPA_Northstar_Model_Pack.zip`)

Companion workbooks, VBA source code, public peer comps, CapEx guidance PDF, and AI governance prompts for ***Excel for FP&A: Driver-Based Budgeting, Rolling Forecasts, Variance Analysis & Valuation Modeling*** (*The Practical Excel Workplace Series*).

## Direct Download

Download the complete verified archive from Releases:
**[FPA_Northstar_Model_Pack.zip](https://github.com/HKChannel/excel-for-fpa/releases/latest/download/FPA_Northstar_Model_Pack.zip)**

## Included Assets (`36/36 PASS` Across Base, Upside & Downside)

- `starter/FPA_01_Historical_Actuals_And_Drivers.xlsx` — Audited FY 2026 actuals handoff, `Scenario_Drivers`, `12` *Auto-Replenish* ARR cohorts
- `starter/FPA_02_Headcount_OpEx_And_WC.xlsx` — `16`-role roster (`18%` burden), non-payroll OpEx, WC/debt terms
- `starter/FPA_03_Rolling_13Week_And_PVM.xlsx` — Rolling 12M inputs, 13-week direct cash inputs, `12`-SKU Q1 PVM data
- `starter/FPA_04_Valuation_And_AI_Kit/` — `Public_Comps_Dataset.xlsx` (`8` peers), `Northstar_Board_Guidance.pdf` (`$385,000.00`), `FPA_AI_Prompt_Library.md`
- `starter/FPA_05_Board_Packet_Tools.xlsm` — `Board_Summary` (`B3` scenario switcher), `modFPAPackets.bas`
- `solution/FPA_06_Completed_FPA_Master.xlsx` — `12` live zero-circularity tabs (`Master_Model_Control` `12/12 PASS`, 3-Statement Forecast, Rolling 12M, 13-Week Cash, PVM Bridge + Chart, 5x5 Sensitivity & `1,000`-run Monte Carlo, DCF & 3-Year LBO, CFO Board Dashboard + Chart)
- `vba_src/modFPAPackets.bas` — `Option Explicit` batch scenario PDF exporter & clean `.xlsx` copier

## Verified Key Checkpoints (`seed=2027`)

| Scenario (`B3`) | FY29E Revenue | FY29E EBITDA | DCF EV | 3-Yr LBO IRR | Checks |
| :--- | ---: | ---: | ---: | ---: | :---: |
| **Base (`1`)** | `$3,144,962.60` | `$577,819.51` | `$5,410,037.28` | `43.59%` | `12/12 PASS` |
| **Upside (`2`)** | `$3,819,728.06` | `$1,111,910.25` | `$10,128,763.16` | `76.96%` | `12/12 PASS` |
| **Downside (`3`)** | `$2,546,899.85` | `$82,108.93` | `$957,367.55` | `-20.01%` | `12/12 PASS` |

- **Q1 PVM Bridge:** Budget `$148,690.00` -> Actual `$155,914.00` (`Price +$2,764.00`, `Vol +$3,679.70`, `Mix +$780.30`, Residual `$0.0000`)
- **Monte Carlo (`1,000` runs):** `P10 $456,509.75` | `P50 $556,397.47` | `P90 $656,005.55`
- **13-Week Min Cash:** `$385,677.76` (`0` breaches below `$250,000.00` floor)

## Security & Companion Note

- Right-click `FPA_05_Board_Packet_Tools.xlsm` -> **Properties** -> check **Unblock** after reviewing `vba_src/modFPAPackets.bas`.
- Pairs directly with **[Excel for Accountants](https://github.com/HKChannel/excel-for-accountants)**.
- Report issues or errata in [GitHub Issues](https://github.com/HKChannel/excel-for-fpa/issues).