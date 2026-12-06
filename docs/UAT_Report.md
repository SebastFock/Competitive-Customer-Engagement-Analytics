# User acceptance testing — reported results

Status: accepted by project author. This is a consolidated record of reported execution and manual checks, not an independent audit or a fresh test run.

| Module | Reported acceptance evidence |
|---|---|
| Customers | 1,000 rows; 10 manual checks passed |
| Locations | 251 eligible locations; reference preservation and 10 manual checks passed; rerun passed |
| Travel profiles | 1,000 rows; 11 export checks, 13 manual checks and rerun regression passed |
| Journey rules | 17 validation criteria passed |
| Ride opportunities | 30,342 rows; 12 validation, 13 export and 15 manual checks passed |
| Marketplace | 10,800 rows; 100% opportunity linkage; 18 export and 16 manual checks passed |
| Quotations | 91,026 rows; 29 validation and 9 manual checks passed; array formula comparison recovery verified |
| Decisions | 30,342 rows; 15 validation and 9 manual checks passed |
| Segmentation | 1,000 rows; 18 validation and 11 manual checks passed |
| Promotions and ROI | 21 scenarios, 214,074 CSV rows; 15 upstream tables and 27 formulas preserved; 14 manual checks passed |
| Dashboard | 17 upstream tables, 27 upstream formulas, 318 dashboard formulas and 3 charts verified; manual visual and functional acceptance reported |

## Dashboard regression cases
| Revenue | Cost | Budget SGD | Minimum ROI | Expected and reported accepted result |
|---|---|---|---|---|
| 20% | 5% | 5000 | 0% | PS01_D0 |
| 38% | 5% | 5000 | 0% | PS05_D1; 133 incremental bookings, S$821 cost, S$11.09 net, 1.35% ROI |
| 38% | 5% | 800 | 0% | PS01_D0 |
| 38% | 5% | 5000 | 5% | PS01_D0 |
| 4% | 5% | 5000 | 5% | Invalid input handled |
| 20% | 5% | 5000 | 0% | Defaults restored |

## Resolved issues
ArrayFormula object identity caused a false preservation failure; comparison normalised formula attributes and verified recovery. Customer decision script corrected the informal consideration field name. Segmentation worksheet display issue resolved without data regeneration. Dashboard axis labels and formatting manually refined and saved.

## Release gate
Verify final workbook opens, screenshots match saved dashboard, no private data or secrets, dependency versions recorded, all scripts present and clean-clone reproduction tested. Manual chart refinements are not reproduced by the current generator.

## Reproducibility Testing

**Test date:** 6 December 2026

**Objective:** Verify that the distributed Excel workbook, Python scripts and documented dependencies are sufficient to regenerate the analytical outputs.

### Test environment

- Operating system: Windows
- Python version: 3.12.1
- Isolated Python virtual environment
- Dependencies installed from requirements.txt
- Separate copy of the publication workbook

### Execution results

| Module | Result |
|---|---|
| Customer generation | PASS |
| Location generation | PASS |
| Customer travel profiles | PASS |
| Journey rules validation | PASS after corrective action |
| Ride opportunity generation | PASS |
| Marketplace conditions | PASS |
| Platform quotations | PASS |
| Customer decision engine | PASS |
| Behavioural segmentation | PASS |
| Promotional experimentation and ROI | PASS |
| Executive dashboard | PASS |

All 11 modules successfully executed following corrective action. The regenerated dataset counts, promotional experiment results and selected dashboard financial outputs matched the original accepted reference values.

### Defect and corrective action record

**Defect ID:** REP-001

**Classification:** Input data integrity

**Severity:** Blocking

**Description:** The journey rules validation module retrieved 160 assumption records instead of the expected 159 and terminated with a missing-values validation error.

**Root cause:** The Excel assumptions table included an additional empty row below parameter P159.

**Corrective action:** Removed the empty table row and corrected the affected workbook copies.

**Code changes:** None. Existing schema validation controls were retained.

**Retest result:** PASS.

**Downstream verification:** All seven remaining analytical modules executed successfully after the correction.

**Status:** Closed. Corrective action verified through
successful retesting and uninterrupted end-to-end regression.

### Reproducibility limitations

- Testing starts from the distributed Excel workbook rather than an empty workbook.
- Testing was conducted on the development computer using an isolated Python environment.
- Manual dashboard presentation adjustments are not reproduced by the dashboard generation script.
- Verification covers module execution, internal validation controls, dataset counts and selected analytical reference values rather than exhaustive cell-by-cell equivalence.
- All analytical findings are based on synthetic data and do not constitute empirical validation of actual ride-hailing customer behaviour.

## Final End-to-End Regression Testing

**Test date:** 6 December 2026

**Objective:** Verify uninterrupted execution of the complete analytical pipeline using a fresh copy of the corrected publication workbook.

### Final execution results

| Module | Duration (seconds) | Exit code | Result |
|---|---:|---:|---|
| Customer generation | 96.72 | 0 | PASS |
| Location generation | 121.68 | 0 | PASS |
| Customer travel profiles | 91.48 | 0 | PASS |
| Journey rules validation | 24.77 | 0 | PASS |
| Ride opportunity generation | 100.29 | 0 | PASS |
| Marketplace conditions | 117.85 | 0 | PASS |
| Platform quotations | 121.61 | 0 | PASS |
| Customer decision engine | 118.22 | 0 | PASS |
| Behavioural segmentation | 117.73 | 0 | PASS |
| Promotional experimentation and ROI | 123.64 | 0 | PASS |
| Executive dashboard | 101.74 | 0 | PASS |

**Total execution duration:** 18.93 minutes.

**Module execution success rate:** 100% (11/11).

**Unresolved execution defects:** 0.

### Analytical and integrity verification

- Full promotional experiment: 214,074 records.
- Promotional scenarios: 21.
- Default recommended scenario: PS01_D0.
- Recommended scenario at 33% contribution margin: PS05_D1.
- Upstream table and formula preservation: PASS.
- Dashboard generation: 318 formulas and three charts.
- Workbook replacement and backup retention: PASS.

### Final acceptance

The corrected publication workbook successfully completed the entire analytical pipeline without manual intervention.

Defect REP-001 is closed following successful corrective action, retesting and full regression verification.

The project has satisfied its defined technical and analytical acceptance criteria for Version 1.0 portfolio publication.

These results establish reproducibility within the tested environment and scope. They do not constitute production certification, independent auditing or empirical validation of actual ride-hailing operations.

**Final regression status: PASS.**