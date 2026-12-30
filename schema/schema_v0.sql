-- Book object schema, v0.4. 30 December 2026.
-- v0.4 from the book audit: model.market_snapshot_date separates the market
-- slice from the accounting cut (as_of_date = fiscal year end); exposure.method
-- and exposure.status make an unassessed exposure an explicit row, not a gap.
-- v0.1 adds decision and catalyst, found missing on the first instantiation
-- (NVIDIA gold-set model has a Decision tab that had nowhere to go).
-- v0.2 adds peer, found missing when the Beta tab's peer detail was loaded.
-- v0.3 from the SPCX heterogeneity test: fact.filing_id may be NULL for
-- vendor-export facts; adds sotp_component and consensus.
-- One SQLite/DuckDB file per book. concept_id is the join key across models.
-- Layers: dictionary (concept), source (issuer, filing, fact, fact_check),
--         model (model, scenario, binding, assumption, estimate, valuation,
--         decision, catalyst), trust and queries (version, exposure).

PRAGMA foreign_keys = ON;

-- Dictionary: the stable conceptual vocabulary shared by every model
-- (DCF, FCFF, NWC, WACC, ERP, Beta, Peers, three statements).
CREATE TABLE concept (
  concept_id      TEXT PRIMARY KEY,  -- 'revenue', 'ebit', 'wacc', 'dso', 'share_value'
  label           TEXT NOT NULL,
  domain          TEXT NOT NULL,     -- statement | driver | valuation
  statement       TEXT,              -- income | balance | cash | NULL
  unit_type       TEXT NOT NULL,     -- currency | ratio | years | count | per_share
  sign_convention TEXT,              -- positive_inflow | positive_outflow
  parent_id       TEXT REFERENCES concept(concept_id),
  definition      TEXT,
  xbrl_tags       TEXT,              -- JSON {"us-gaap":["Revenues"],"ifrs-full":["Revenue"]}
  aliases         TEXT               -- JSON, labels seen in models ("Income Statment" typo included)
);

CREATE TABLE issuer (
  issuer_id          TEXT PRIMARY KEY,  -- ticker slug, e.g. 'NVDA'
  legal_name         TEXT NOT NULL,
  ticker             TEXT,
  exchange           TEXT,
  cik                TEXT,
  lei                TEXT,
  country            TEXT,
  reporting_currency TEXT,
  sector             TEXT
);

CREATE TABLE filing (
  filing_id   TEXT PRIMARY KEY,
  issuer_id   TEXT NOT NULL REFERENCES issuer(issuer_id),
  form        TEXT NOT NULL,   -- 10-K | 10-Q | 20-F | ESEF-AR
  taxonomy    TEXT,            -- us-gaap | ifrs-full | esef
  period_end  TEXT NOT NULL,
  fiscal_year INTEGER,
  filed_date  TEXT,
  accession   TEXT,
  url         TEXT,
  is_annual   INTEGER NOT NULL DEFAULT 0
);

CREATE TABLE fact (
  fact_id      TEXT PRIMARY KEY,
  filing_id    TEXT REFERENCES filing(filing_id),  -- NULL when method = vendor_export
  concept_id   TEXT NOT NULL REFERENCES concept(concept_id),
  period_start TEXT,
  period_end   TEXT NOT NULL,
  period_type  TEXT NOT NULL,  -- duration | instant
  value        REAL,
  unit         TEXT,
  decimals     INTEGER,
  xbrl_tag     TEXT,           -- source tag, e.g. us-gaap:Revenues
  locator      TEXT,           -- page / table / note when not XBRL
  method       TEXT NOT NULL,  -- xbrl | manual | vendor_export
  confidence   TEXT            -- confirmed | unconfirmed
);

-- The 10-K vs vendor check has two sides; both are stored.
CREATE TABLE fact_check (
  check_id     TEXT PRIMARY KEY,
  fact_id      TEXT NOT NULL REFERENCES fact(fact_id),
  vendor       TEXT NOT NULL,  -- Finbox | CapitalIQ
  vendor_value REAL,
  abs_diff     REAL,
  pct_diff     REAL,
  status       TEXT NOT NULL   -- match | mismatch | vendor_missing
);

CREATE TABLE model (
  model_id        TEXT PRIMARY KEY,
  issuer_id       TEXT NOT NULL REFERENCES issuer(issuer_id),
  author          TEXT,
  family          TEXT NOT NULL,  -- hand_built | export_plus_valuation | scenario_sotp | qualitative
  as_of_date      TEXT,           -- accounting cut: the fiscal year end the history ends on
  market_snapshot_date TEXT,      -- date of every market input (price, rf, beta, ERP)
  fiscal_year_end TEXT,
  currency        TEXT,
  scale           TEXT,           -- units | thousands | millions
  base_year       INTEGER,
  horizon_years   INTEGER,
  file_ref        TEXT,           -- Drive id or path
  file_hash       TEXT,
  status          TEXT NOT NULL   -- draft | hand_validated
);

CREATE TABLE scenario (
  scenario_id TEXT PRIMARY KEY,
  model_id    TEXT NOT NULL REFERENCES model(model_id),
  code        TEXT NOT NULL,  -- single | base | bull | bear
  label       TEXT,
  weight      REAL,
  thesis      TEXT
);

-- The last mile: concept to the sheet and cell of one model.
CREATE TABLE binding (
  binding_id     TEXT PRIMARY KEY,
  model_id       TEXT NOT NULL REFERENCES model(model_id),
  concept_id     TEXT NOT NULL REFERENCES concept(concept_id),
  role           TEXT NOT NULL,  -- history | forecast | assumption | output
  variant        TEXT,           -- e.g. '10Y monthly' for the nine beta sheets
  sheet          TEXT NOT NULL,
  cell           TEXT NOT NULL,  -- A1 cell or range
  label_observed TEXT,           -- exact label in the sheet, typo included
  formula        TEXT,           -- raw formula if any
  period_axis    TEXT,           -- how columns map to years
  method         TEXT NOT NULL,  -- manual | rule | llm_assisted
  validated_by   TEXT,
  validated_at   TEXT
);

CREATE TABLE assumption (
  assumption_id TEXT PRIMARY KEY,
  model_id      TEXT NOT NULL REFERENCES model(model_id),
  scenario_id   TEXT REFERENCES scenario(scenario_id),
  concept_id    TEXT NOT NULL REFERENCES concept(concept_id),
  value         REAL NOT NULL,
  unit          TEXT,
  basis         TEXT,           -- historical_median | last | guidance | analyst
  from_year     INTEGER,
  to_year       INTEGER,
  source_note   TEXT,
  binding_id    TEXT REFERENCES binding(binding_id)
);

CREATE TABLE estimate (
  estimate_id TEXT PRIMARY KEY,
  model_id    TEXT NOT NULL REFERENCES model(model_id),
  scenario_id TEXT REFERENCES scenario(scenario_id),
  concept_id  TEXT NOT NULL REFERENCES concept(concept_id),
  year        INTEGER NOT NULL,
  value       REAL,
  unit        TEXT,
  formula     TEXT,
  binding_id  TEXT REFERENCES binding(binding_id)
);

CREATE TABLE valuation (
  valuation_id TEXT PRIMARY KEY,
  model_id     TEXT NOT NULL REFERENCES model(model_id),
  scenario_id  TEXT REFERENCES scenario(scenario_id),
  method       TEXT NOT NULL,  -- dcf | multiples | sotp | reverse_dcf
  metric       TEXT NOT NULL,  -- ev | equity_value | value_per_share | implied_growth | upside_pct
  value        REAL,
  currency     TEXT,
  weight       REAL,           -- synthesis weight or scenario weight
  formula      TEXT,
  binding_id   TEXT REFERENCES binding(binding_id)
);

CREATE TABLE peer (
  peer_id      TEXT PRIMARY KEY,
  model_id     TEXT NOT NULL REFERENCES model(model_id),
  name         TEXT NOT NULL,
  ticker       TEXT,
  beta_levered REAL,
  tax_rate     REAL,
  total_debt   REAL,
  market_cap   REAL,
  debt_equity  REAL,
  beta_unlevered REAL,
  as_of_date   TEXT,
  source       TEXT
);

CREATE TABLE sotp_component (
  sotp_id       TEXT PRIMARY KEY,
  model_id      TEXT NOT NULL REFERENCES model(model_id),
  segment       TEXT NOT NULL,
  method        TEXT,           -- ev_sales_multiple | ev_ebitda_multiple
  revenue       REAL,           -- forward revenue the multiple is applied to
  multiple      REAL,
  value         REAL,           -- USD millions
  weight        REAL,           -- share of enterprise value
  value_per_share REAL
);

CREATE TABLE consensus (
  consensus_id TEXT PRIMARY KEY,
  model_id     TEXT NOT NULL REFERENCES model(model_id),
  kind         TEXT NOT NULL,   -- analyst | average | median | low | high | summary
  firm         TEXT,
  rating       TEXT,
  price_target REAL,
  n_analysts   INTEGER
);

CREATE TABLE decision (
  decision_id          TEXT PRIMARY KEY,
  model_id             TEXT NOT NULL REFERENCES model(model_id),
  scenario_id          TEXT REFERENCES scenario(scenario_id),
  as_of_date           TEXT,
  rating               TEXT,   -- OVERWEIGHT | NEUTRAL | UNDERWEIGHT
  price_target         REAL,
  expected_return      REAL,
  dcf_value_per_share  REAL,
  dcf_verdict          TEXT,   -- BUY | HOLD | SELL from the DCF rule
  synthesis_note       TEXT,   -- weights and methods behind the target
  kill_criteria        TEXT
);

CREATE TABLE catalyst (
  catalyst_id TEXT PRIMARY KEY,
  decision_id TEXT NOT NULL REFERENCES decision(decision_id),
  rank        INTEGER,
  description TEXT,
  window      TEXT
);

CREATE TABLE version (
  version_id        TEXT PRIMARY KEY,
  model_id          TEXT NOT NULL REFERENCES model(model_id),
  version_no        INTEGER NOT NULL,
  created_at        TEXT NOT NULL,
  author            TEXT,
  parent_version_id TEXT REFERENCES version(version_id),
  change_log        TEXT,  -- JSON [{concept_id, year, old, new, reason}]
  facts_hash        TEXT,
  assumptions_hash  TEXT,
  bindings_hash     TEXT
);

CREATE TABLE exposure (
  exposure_id    TEXT PRIMARY KEY,
  model_id       TEXT NOT NULL REFERENCES model(model_id),
  factor_class   TEXT NOT NULL,  -- rate | fx | commodity
  factor_id      TEXT NOT NULL,  -- eur_usd | oil_brent | ust_10y
  channel        TEXT NOT NULL,  -- revenue | cost | discount_rate | terminal_growth | multiple
  direction      TEXT,           -- positive | negative
  sensitivity    REAL,           -- d(value) per unit of factor, or elasticity if unit = pct
  unit           TEXT,
  basis_concept  TEXT REFERENCES concept(concept_id),
  basis_evidence TEXT,           -- assumption_id or xbrl tag
  confidence     TEXT,
  method         TEXT,           -- dcf_replay | disclosed | proxy | none
  status         TEXT            -- quantified | material_unquantified | immaterial | not_assessed
);

-- Invariant 1, no orphan number: every estimate and valuation row points via
-- binding_id to a cell which is a fact, an assumption, or a formula over bound cells.
-- Invariant 2, a forecast is never typed: role = forecast requires formula not null
-- (enforced by the binder, checked by the Checks tab of the gold set).
-- Invariant 3, a change is a version: updating an assumption appends a version row
-- with change_log; the old version stays readable and replayable.
