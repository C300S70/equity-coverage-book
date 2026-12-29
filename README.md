# equity-coverage-book

The book object: a concept-level data model that turns a firm's existing valuation workbooks into a queryable, replayable system.

Status: schema v0.2, 29 December 2026. Two instantiations done on one gold-set model (15-sheet hand-built NVIDIA workbook, kept private): version 1 (statements, forecast, DCF) and version 2 (WACC build, peer betas).

## What is in this repository

- `schema/schema_v0.sql`: sixteen tables in four layers.
  - Dictionary: `concept`
  - Source: `issuer`, `filing`, `fact`, `fact_check`
  - Model and judgment: `model`, `scenario`, `binding`, `assumption`, `estimate`, `valuation`, `peer`, `decision`, `catalyst`
  - Trust and queries: `version`, `exposure`
- `scripts/load_nvda.py`: loads one workbook plus its 10-K XBRL facts into the schema (facts, bindings, assumptions, estimates, valuation, peer, decision, version).
- `scripts/verify_nvda.py`: checks the load: facts against the workbook cells, the three invariants, the WACC build, the deterministic DCF recalculation, the file hash.

Changes found by loading the workbooks: v0.1 adds `decision` and `catalyst` (the Decision tab had nowhere to go); v0.2 adds `peer` (the Beta tab's peer detail and the Peers tab had nowhere to go).

## What stays out

- the gold set of hand-validated reference models (workbooks, XBRL extraction, SQLite database)
- evaluation data and pricing data

## License

Code and schema: GNU Affero General Public License v3.0, see LICENSE.
Documentation: CC BY 4.0.
