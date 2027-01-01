# equity-coverage-book

The book object: a concept-level data model that turns a firm's existing valuation workbooks into a queryable, replayable system.

Status: schema v0.4, 30 December 2026. Reference set complete at ten names: NVIDIA, SPCX, Costco (US) and UCB, Solvay, ArcelorMittal, Proximus, Thales (ESEF) plus Delta Air Lines and JPMorgan, three model families in one database (free cash flow to the firm, vendor export with sum of the parts, equity-side excess return). All ten models now carry three scenarios, a reverse DCF (what the price implies) and street consensus, and eight more institutional driver-tree versions were loaded on 30 Dec 2026 (NVDA, COST, UCB, SOL, MT, PROX, HO as free-cash-flow models; JPM as an equity-side excess-return bank model). Delta carries version 1 the generated template and version 2 the driver-tree model with operating statistics from the 10-Ks and the roll to FY2026E; SPCX stays the vendor export with weighted scenarios and sum of the parts. The eight new workbooks follow the Quatremille exhibit charte (navy band, gold rule, grey section bands, Arial 9, 5 pt margins).
Dual discount convention: every institutional DCF tab prints the value under the mid-year convention (the book convention) and, on a dedicated sensitivity row, the value of the same forecast discounted end-of-year; the database stores the mid-year `share_value` and the end-of-year `share_value_eoy`. Delta was aligned to the book convention as version 3 (`scripts/build_dal_model_v3.py`, `scripts/load_dal_v3.py`, `scripts/verify_dal_v3.py`; v2 kept as version 2).

## What is in this repository

- `schema/schema_v0.sql`: eighteen tables in four layers.
  - Dictionary: `concept`
  - Source: `issuer`, `filing`, `fact`, `fact_check`
  - Model and judgment: `model`, `scenario`, `binding`, `assumption`, `estimate`, `valuation`, `peer`, `sotp_component`, `consensus`, `decision`, `catalyst`
  - Trust and queries: `version`, `exposure`
- `scripts/extract_cost.py`, `scripts/build_cost_model.py`: SEC companyfacts to XBRL facts, then the generated Costco workbook.
- `scripts/extract_dal.py`, `scripts/build_dal_model.py`, `scripts/load_dal.py`, `scripts/verify_dal.py`: Delta Air Lines, first airline, version 1 (generated template). `scripts/build_dal_model_v2.py` builds the institutional reference model (operating statistics from the 10-Ks, driver build, scenarios, reverse DCF, multiples, free street consensus, roll to FY2026E from nine months reported plus a quarter stub); `scripts/load_dal_v2.py` and `scripts/verify_dal_v2.py` load it as version 2 of DAL-2025 with a change_log (v1 facts and version row kept, 45 operating-statistics facts from the 10-K and 28 nine-month and Q3 facts from the 10-Q XBRL added).
- `scripts/extract_jpm.py`, `scripts/build_jpm_model.py`, `scripts/load_jpm.py`, `scripts/verify_jpm.py`: JPMorgan, first bank and first equity-side model (no enterprise value, no WACC; excess return over book value; published net interest income rate sensitivity).
- `scripts/esef_spec_mt.py`, `scripts/esef_spec_prox.py`, `scripts/esef_spec_ho.py` and their builders, loaders and verifiers: ArcelorMittal, Proximus, Thales (tag maps for a filer, never a forked extractor).
- `scripts/extract_esef.py`, `scripts/build_ucb_model.py`: ESEF iXBRL package to facts, then the generated UCB workbook (IFRS, 5-year grid). `--spec <filer>` selects a filer tag map (`scripts/esef_spec_<filer>.py`), so a second issuer does not fork the extractor.
- `scripts/esef_spec_sol.py`, `scripts/build_sol_model.py`, `scripts/load_sol.py`, `scripts/verify_sol.py`: Solvay, second ESEF name. Same structure, three-year history (FY2023-FY2025; the Syensqo demerger leaves the earlier perimeter unusable), D&A split out of the tagged combined D&A-and-impairment line into a manual fact from the note.
- `scripts/esef_probe.py`: tag probe run on an ESEF package before building anything from it. Prints the report size, the ix:nonFraction count (dimensionless vs dimensioned), the monetary unit of the reporting currency, which of the five primary statements carry anchor tags (equity statement through dimensioned facts), and whether D&A is tagged or only displayed in the cash-flow note. One package is worth probing before it is trusted: the same filing year can be published twice on a filing aggregator and only one of the two files carries tags.
- `scripts/quatremille_style.py`: the Quatremille exhibit style helpers (Desk charte of 30 Dec 2026).
- `scripts/institutional_specs.py`, `scripts/build_institutional_model.py`, `scripts/build_jpm_institutional.py`: generic institutional driver-tree builder (Quatremille look, scenarios valued bear/base/bull, DCF and reverse DCF, multiples cross-check, consensus, peers) for the FCFF names and the bank model.
- `scripts/load_institutional_v2.py`, `scripts/verify_institutional_v2.py`: load the manifest as a new version of the model (v1 facts and version row kept, change_log, rate exposure replayed) and verify it.
- `scripts/load_nvda.py`, `scripts/load_spcx.py`, `scripts/load_ubtech.py`, `scripts/load_cost.py`: load one workbook into the schema.
- `scripts/verify_nvda.py`, `scripts/verify_spcx.py`, `scripts/verify_ubtech.py`, `scripts/verify_cost.py`, `scripts/verify_ucb.py`, `scripts/verify_sol.py`: check a load: facts against the workbook cells, the invariants, the WACC build, the deterministic DCF recalculation, the file hash.
- `scripts/migrate_v04.py`: schema v0.4 migration (model.market_snapshot_date; exposure.method and exposure.status) and lineage repair (as_of_date is the accounting cut, file_ref names the loaded workbook, version parents restored).
- `scripts/seed_exposure.py`: writes the exposure panel of every model. The rate row is quantified by replaying the stored FCFF series at WACC + 100 bp; FX and commodity rows are written even when nothing is quantified, with sensitivity NULL and status not_assessed, so a query returns coverage instead of silence.
- `scripts/audit_book.py`: the book audit. Lineage chain, the three invariants, the frozen convention (one ERP, one snapshot date), the exposure coverage, and the cross-model query (value, price, rate sensitivity). Exit gate: zero models failing.

Changes found by loading the workbooks: v0.1 adds `decision` and `catalyst` (the Decision tab had nowhere to go); v0.2 adds `peer` (the Beta tab's peer detail had nowhere to go); v0.3 adds `sotp_component` and `consensus`, and allows a fact without a filing when the source is a vendor export; v0.4 adds `model.market_snapshot_date` (the market slice is not the accounting cut) and `exposure.method` / `exposure.status` (an unassessed exposure is an explicit row, not a missing one).

## What stays out

- the gold set of hand-validated reference models (workbooks, XBRL extraction, SQLite database)
- evaluation data and pricing data

## License

Code and schema: GNU Affero General Public License v3.0, see LICENSE.
Documentation: CC BY 4.0.

## Red-team review fixes (1 Jan 2027)

An independent adversarial review (DeepSeek V4 Pro) of the code, the books and the workbooks produced 21 findings. Fixed in the code and reloaded as new versions of the single-session models:

- FCFF workbooks: the consensus row "target less our price target" now points at the Multiples tab (it was off by the price target); the scenario EBIT lever is proportional to each name's base margin (+/- 10 pct of the margin) instead of a flat +/- 2 points that crushed low-margin names; the peer multiple cross-check uses trailing FY EBITDA against trailing peer multiples (not forward EBITDA); the DCF tab adds a reading flag for an implied growth below -2 pct, a terminal growth sensitivity (+/- 0.5 pt), terminal value as a share of EV and the year-5 reinvestment rate with the implied incremental return on capital.
- JPM: historical diluted EPS and book value per share now use each year's diluted and outstanding share counts from the facts layer (they were computed on the current 2,696.2 m share count); the buyback driver is restored (total payout 84.5 pct of net income, shares retired at the snapshot price, book equity rolled accordingly); the excess-return terminal value keeps the book convention and a fade sensitivity (excess return fading linearly to zero over years 6 to 10) sits beside it; the rate sensitivity replay is mid-year like the stored value; the implied growth row is relabelled as the growth of the terminal excess return; the trailing peer P/E cross-check uses FY2025A diluted EPS; the consensus EPS gap is labelled adjusted against GAAP (indicative only).
- Book: assumption provenance restored (beta basis damodaran_industry, erp and terminal growth convention, formula vs market); the audit now gates scenario weights, change_log JSON, beta provenance and a deterministic replay (free-cash-flow series for FCFF models, excess-return model for the bank).

Open decisions after the review, not changed unilaterally: uniform terminal growth policy by currency (today 3.5 / 2.5 / 2.0 pct across names); anchor the year-1 forecast on the next unreported fiscal year for calendar-year reporters (the free consensus snapshot read on 29 Dec 2026 labelled FY2026, almost closed); make the JPM fade variant the base or keep the perpetual excess-return convention; archive each consensus read with a URL and a snapshot (the tab cites source and date only).
