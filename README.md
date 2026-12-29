# equity-coverage-book

The book object: a concept-level data model that turns a firm's existing valuation workbooks into a queryable, replayable system.

Status: schema v0, 29 December 2026. A draft derived from eight real buy-side workbooks and two own models (a 12-sheet hand-built workbook and a 29-sheet scenario/SOTP workbook).

## What is in this repository

- `schema/schema_v0.sql`: thirteen tables in four layers.
  - Dictionary: `concept`
  - Source: `issuer`, `filing`, `fact`, `fact_check`
  - Model and judgment: `model`, `scenario`, `binding`, `assumption`, `estimate`, `valuation`
  - Trust and queries: `version`, `exposure`

## What stays out

- the gold set of hand-validated reference models
- evaluation data and pricing data

## License

Code and schema: GNU Affero General Public License v3.0, see LICENSE.
Documentation: CC BY 4.0.
