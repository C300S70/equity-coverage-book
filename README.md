# equity-coverage-book

The book object: a concept-level data model that turns a firm's existing valuation workbooks into a queryable, replayable system.

Status: schema v0.3, 29 December 2026. Instantiated on two gold-set models, one generated model and one course model (kept private): NVIDIA, 15-sheet hand-built workbook (versions 1 and 2); SPCX, 31-sheet scenario/SOTP workbook over a CapitalIQ export (heterogeneity test 1); UBTech, 19-sheet CNY coursework model over a CapitalIQ export (heterogeneity test 2); Costco, 12-sheet generated model built from SEC XBRL (first end-to-end run).

## What is in this repository

- `schema/schema_v0.sql`: eighteen tables in four layers.
  - Dictionary: `concept`
  - Source: `issuer`, `filing`, `fact`, `fact_check`
  - Model and judgment: `model`, `scenario`, `binding`, `assumption`, `estimate`, `valuation`, `peer`, `sotp_component`, `consensus`, `decision`, `catalyst`
  - Trust and queries: `version`, `exposure`
- `scripts/extract_cost.py`, `scripts/build_cost_model.py`: SEC companyfacts to XBRL facts, then the generated Costco workbook.
- `scripts/load_nvda.py`, `scripts/load_spcx.py`, `scripts/load_ubtech.py`, `scripts/load_cost.py`: load one workbook into the schema.
- `scripts/verify_nvda.py`, `scripts/verify_spcx.py`, `scripts/verify_ubtech.py`, `scripts/verify_cost.py`: check a load: facts against the workbook cells, the invariants, the WACC build, the deterministic DCF recalculation, the file hash.

Changes found by loading the workbooks: v0.1 adds `decision` and `catalyst` (the Decision tab had nowhere to go); v0.2 adds `peer` (the Beta tab's peer detail had nowhere to go); v0.3 adds `sotp_component` and `consensus`, and allows a fact without a filing when the source is a vendor export.

## What stays out

- the gold set of hand-validated reference models (workbooks, XBRL extraction, SQLite database)
- evaluation data and pricing data

## License

Code and schema: GNU Affero General Public License v3.0, see LICENSE.
Documentation: CC BY 4.0.
