# Competitive Customer Engagement & Promotional ROI Optimisation
Independent ride-hailing analytics case study | Sebast Fock | Version 1.0

This project investigates how observable customer behaviour and quotation conditions can guide promotional targeting while protecting incremental financial contribution. Grab is the illustrative business context; this project is not commissioned, endorsed or based on proprietary Grab data.

## Executive findings
- 1,000 synthetic customers, 30,342 ride opportunities over 90 days, 21 promotional scenarios and 214,074 counterfactual records.
- Untreated Grab conversion: 46.58%; share of selected rides: 64.60% (not actual market share).
- S$1 contextual targeting improved simulated ROI by 17.11 percentage points relative to blanket targeting, but both remained unprofitable.
- At the assumed 15% contribution margin, no promotion maximised net incremental contribution. The S$1 contextual campaign breaks even at approximately 32.56% margin.
- Behavioural price-response signals showed weak separation of latent price sensitivity; targeting effectiveness must be evaluated independently.

## Deliverables
- `Competitive_Customer_Engagement_Model_v1.xlsx`: Excel model and interactive dashboard.
- `docs/Executive_Report.pdf`: commercial findings.
- `docs/Methodology.md`, `docs/Data_Dictionary.md`, `docs/UAT_Report.md`: technical documentation.
- Python scripts in the repository root; complete promotional detail is generated as a CSV locally.
- Executive dashboard screenshots (three sections).

## Executive Dashboard

### Section 1

![Executive Dashboard - Section 1](images/Executive_Dashboard01.png)

### Section 2

![Executive Dashboard - Section 2](images/Executive_Dashboard02.png)

### Section 3

![Executive Dashboard - Section 3](images/Executive_Dashboard03.png)

## Reproduce locally
Use Python 3.12 (development version 3.12.1). Keep the workbook and scripts together in the repository root. Close Excel before running scripts. In PowerShell:

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```
Run the following scripts in order using `.\.venv\Scripts\python.exe .\<filename>`:

1. `01_generate_customers.py`
2. `02a_generate_locations.py`
3. `02b_generate_travel_profiles.py`
4. `02c_validate_journey_rules.py`
5. `02_generate_opportunities.py`
6. `03_generate_marketplace.py`
7. `04_generate_quotations.py`
8. `05_generate_customer_decisions.py`
9. `06_generate_behavioural_segmentation.py`
10. `07_generate_promotion_experiment.py`
11. `08_generate_dashboard.py`

Scripts use the supplied workbook's assumptions and reference tables; they do not build the workbook from scratch. Generation replaces dedicated outputs after verification and retains backups. Rerunning the dashboard generator overwrites manual chart refinements. Open Excel to recalculate formulas. End-to-end reproducibility was verified on 6 December 2026 using a fresh copy of the publication workbook and an isolated Python environment. All 11 modules passed uninterrupted execution and internal validation. See the UAT report for regression evidence and limitations.

The supplied workbook contains the model structure, assumptions and reference tables required for regeneration. Execute the Python scripts in the documented dependency order. The analytical outputs have been reproduced in an isolated Python environment. Manual dashboard presentation refinements are retained in the distributed workbook but may differ following regeneration.

See [UAT Report](docs/UAT_Report.md) for validation results, reproducibility testing, defect management and known limitations.

## Interactive decision support
On `13_Dashboard`, change D5 (revenue rate), D6 (variable cost rate), J6 (budget), J7 (minimum ROI). At 38% revenue and 5% cost, with S$5,000 budget and 0% ROI threshold, PS05_D1 is recommended. Restore defaults of 20%, 5%, S$5,000 and 0% after testing.

## Limitations
Synthetic assumptions are not empirical estimates. Journey urgency and competitor choices are latent simulation variables, not directly observed platform data. All generated Grab quotations are treated as observable engagement. Counterfactual comparisons hold random utilities constant; they are not field experiments. Budget feasibility uses realised simulated spend. Long-term retention and lifetime value are not modelled. Financial sensitivity holds behaviour and campaign costs fixed. No claim is made about actual Grab profitability or market share.

## Licence

The Python source code is licensed under the MIT License.

The Excel analytical model, executive report, technical
documentation and dashboard images are all rights reserved.

Copyright (c) 2026 Sebast Fock.

See [LICENSE](LICENSE) for details.

## Author

Sebast Fock — independent business analytics portfolio project. This case study demonstrates analytical modelling, Python automation, financial optimisation, decision-support design and user acceptance testing.

Licensing terms are provided in the repository's LICENSE file.
