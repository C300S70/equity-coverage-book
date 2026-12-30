#!/usr/bin/env python3
"""Load the institutional driver-tree model (v2) into a v1 book database.

Keeps v1 facts and the v1 version row, replaces the model layer from the
manifest produced by build_institutional_model.py and appends version 2 with a
change_log. Usage:
  python scripts/load_institutional_v2.py --db goldset/NVDA/nvda_book.db \
      --backup goldset/NVDA/nvda_book_v1_backup.db \
      --manifest goldset/NVDA/NVDA_institutional_v2_manifest.json \
      --workbook goldset/NVDA/recalc_v2/NVDA_institutional_v2.xlsx
"""
import argparse
import hashlib
import json
import os
import shutil
import sqlite3
from datetime import datetime, timezone

import openpyxl


def sha256_text(t):
    return hashlib.sha256(t.encode("utf-8")).hexdigest()


EXTRA_CONCEPTS = [
    ("shares_outstanding", "Shares outstanding (m)", "valuation", None, "count", None, None,
     "Shares used in the DCF, millions", [], []),
    ("net_debt", "Net debt", "valuation", None, "currency", None, None,
     "Debt less cash at the valuation date", [], []),
    ("minority_interest", "Minority interest", "valuation", None, "currency", None, None,
     "Non-controlling interests", [], []),
    ("weighted_share_value", "Probability-weighted value per share", "valuation", None,
     "per_share", None, None, "Scenario-weighted value per share", [], []),
    ("price_target", "Price target", "valuation", None, "per_share", None, None,
     "Average of DCF value and multiple value", [], []),
    ("share_value_eoy", "Value per share, end-of-year convention", "valuation", None, "per_share",
     None, None, "Same forecast discounted end-of-year (sensitivity)", [], []),
    ("implied_terminal_roe", "Implied terminal ROE at the market price", "valuation", None,
     "ratio", None, None, "Reverse DCF: terminal ROE implied by the price", [], []),
    ("implied_terminal_growth", "Implied terminal growth at the market price", "valuation",
     None, "ratio", None, None, "Reverse DCF: growth implied by the price", [], []),
    ("nwc_pct_revenue", "Net working capital % of revenue", "driver", None, "ratio", None, None,
     "Net working capital over revenue", [], []),
    ("other_operating_net", "Other operating income/(expense), net", "model", "income",
     "currency", "positive_outflow", None,
     "Residual operating items between the core EBIT build and reported operating income", [], []),
]
NEW_CONCEPT_DEFAULTS = dict(domain="driver", statement=None, unit_type="ratio",
                            sign_convention=None, parent_id=None, definition=None,
                            xbrl_tags="[]", aliases="[]")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--db", required=True)
    ap.add_argument("--backup", required=True)
    ap.add_argument("--manifest", required=True)
    ap.add_argument("--workbook", required=True)
    a = ap.parse_args()
    if not os.path.exists(a.backup):
        shutil.copy(a.db, a.backup)
    shutil.copy(a.backup, a.db)
    m = json.load(open(a.manifest))
    ticker = m["ticker"]
    model_id = m["model_id"]
    wf = openpyxl.load_workbook(a.workbook, data_only=False)
    wv = openpyxl.load_workbook(a.workbook, data_only=True)

    con = sqlite3.connect(a.db)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA foreign_keys = OFF")

    v1_version = con.execute("SELECT version_id, version_no, created_at, author, facts_hash, "
                             "assumptions_hash, bindings_hash FROM version ORDER BY version_no "
                             "DESC LIMIT 1").fetchone()
    new_no = int(v1_version["version_no"]) + 1
    old_assumptions = {(r["concept_id"], r["from_year"]): r["value"] for r in
                       con.execute("SELECT concept_id, from_year, value FROM assumption")}
    old_exposure = [dict(r) for r in con.execute("SELECT * FROM exposure")]

    for t in ("catalyst", "decision", "sotp_component", "consensus", "peer", "exposure",
              "valuation", "estimate", "assumption", "binding", "scenario"):
        con.execute(f"DELETE FROM {t}")

    # concepts
    concepts = []
    for c in EXTRA_CONCEPTS:
        concepts.append(dict(concept_id=c[0], label=c[1], domain=c[2], statement=c[3],
                             unit_type=c[4], sign_convention=c[5], definition=c[7]))
    for c in m.get("new_concepts", []):
        d = dict(NEW_CONCEPT_DEFAULTS)
        d.update(c)
        concepts.append(d)
    for c in concepts:
        con.execute("INSERT OR IGNORE INTO concept(concept_id,label,domain,statement,unit_type,"
                    "sign_convention,parent_id,definition,xbrl_tags,aliases) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?)",
                    (c["concept_id"], c["label"], c.get("domain", "driver"), c.get("statement"),
                     c.get("unit_type", "ratio"), c.get("sign_convention"), None,
                     c.get("definition"), "[]", "[]"))

    h = hashlib.sha256(open(a.workbook, "rb").read()).hexdigest()
    ref = a.workbook[a.workbook.find("goldset/"):] if "goldset/" in a.workbook else a.workbook
    con.execute("UPDATE model SET author=?, file_ref=?, file_hash=? WHERE model_id=?",
                ("Institutional driver-tree build (book tool)", ref, h, model_id))

    weights = dict(bear=0.25, base=0.50, bull=0.25)
    for code, wt in weights.items():
        con.execute("INSERT INTO scenario(scenario_id,model_id,code,label,weight,thesis) "
                    "VALUES (?,?,?,?,?,?)",
                    (f"{model_id}-{code}", model_id, code,
                     {"base": "Base: street year-1 revenue growth fading to the terminal rate, "
                              "cost-line ratios at the last reported year",
                      "bear": "Bear: revenue path 10 pct lower by year 5, EBIT margin 2 pts lower",
                      "bull": "Bull: revenue path 10 pct higher by year 5, EBIT margin 2 pts higher"}[code],
                     wt, None))

    bid_map = {}
    for i, b in enumerate(m["bindings"], 1):
        bid = f"B-{i:03d}"
        fml = None
        if b.get("formula_cell"):
            v = wf[b["sheet"]][b["formula_cell"]].value
            if isinstance(v, str) and v.startswith("="):
                fml = v
        con.execute("INSERT INTO binding(binding_id,model_id,concept_id,role,variant,sheet,cell,"
                    "label_observed,formula,period_axis,method,validated_by,validated_at) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
                    (bid, model_id, b["concept"], b["role"], None, b["sheet"], b["cell"],
                     b.get("label"), fml, b.get("axis"), "rule", None, "2026-12-30"))
        bid_map[(b["concept"], b["role"], b["sheet"])] = bid

    for i, x in enumerate(m["assumptions"], 1):
        sc = f"{model_id}-{x['scenario']}"
        key = tuple(x["binding_key"])
        con.execute("INSERT INTO assumption(assumption_id,model_id,scenario_id,concept_id,"
                    "value,unit,basis,from_year,to_year,source_note,binding_id) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?,?)",
                    (f"A-{i:04d}", model_id, sc, x["concept"], float(x["value"]), x["unit"],
                     x["basis"], x["from_year"], x["to_year"], x["source_note"],
                     bid_map.get(key)))

    for i, e in enumerate(m["estimates"], 1):
        key = tuple(e["binding_key"])
        con.execute("INSERT INTO estimate(estimate_id,model_id,scenario_id,concept_id,year,"
                    "value,unit,formula,binding_id) VALUES (?,?,?,?,?,?,?,?,?)",
                    (f"E-{i:04d}", model_id, f"{model_id}-{e['scenario']}", e["concept"],
                     e["year"], float(e["value"]), e.get("unit"), e.get("formula"),
                     bid_map.get(key)))

    for i, v in enumerate(m["valuations"], 1):
        key = tuple(v["binding_key"])
        cur = None if v["method"] == "reverse_dcf" else m["currency"]
        con.execute("INSERT INTO valuation(valuation_id,model_id,scenario_id,method,metric,"
                    "value,currency,weight,formula,binding_id) VALUES (?,?,?,?,?,?,?,?,?,?)",
                    (f"V-{i:04d}", model_id, f"{model_id}-{v['scenario']}", v["method"],
                     v["metric"], float(v["value"]), cur, None, None, bid_map.get(key)))

    for i, c in enumerate(m["consensus"], 1):
        con.execute("INSERT INTO consensus(consensus_id,model_id,kind,firm,rating,price_target,"
                    "n_analysts) VALUES (?,?,?,?,?,?,?)",
                    (f"{ticker}-C-{i:03d}", model_id, c["kind"], "stockanalysis.com",
                     c["rating"], c["price_target"], c["n_analysts"]))

    # exposure: keep non-rate rows from v1, recompute the rate row on the v2 series
    for row in old_exposure:
        if row["factor_class"] == "rate":
            continue
        con.execute("INSERT OR REPLACE INTO exposure(exposure_id,model_id,factor_class,"
                    "factor_id,channel,direction,sensitivity,unit,basis_concept,basis_evidence,"
                    "confidence,method,status) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
                    (row["exposure_id"], model_id, row["factor_class"], row["factor_id"],
                     row["channel"], row["direction"], row["sensitivity"], row["unit"],
                     row["basis_concept"], row["basis_evidence"], row["confidence"],
                     row["method"], row["status"]))
    override = m.get("rate_sensitivity_override")
    if override:
        con.execute("INSERT INTO exposure(exposure_id,model_id,factor_class,factor_id,channel,"
                    "direction,sensitivity,unit,basis_concept,basis_evidence,confidence,method,"
                    "status) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
                    (f"{model_id}-X-rate", model_id, "rate",
                     "ust_10y" if m["currency"] == "USD" else "eur_10y", "discount_rate",
                     "negative", override["sensitivity"], "pct_share_value_per_100bp",
                     "cost_of_equity", override["note"], "high", "dcf_replay", "quantified"))
        print(f"{model_id}: v2 loaded; rate sensitivity override {override['sensitivity']} pct")
    else:
        fcff = [r[0] for r in con.execute(
            "SELECT value FROM estimate WHERE scenario_id=? AND concept_id='fcff' ORDER BY year",
            (f"{model_id}-base",))]
        w = con.execute("SELECT value FROM assumption WHERE concept_id='wacc' AND scenario_id=?",
                        (f"{model_id}-base",)).fetchone()[0]
        g = con.execute("SELECT value FROM assumption WHERE concept_id='terminal_growth' "
                        "AND scenario_id=?", (f"{model_id}-base",)).fetchone()[0]
        sh = con.execute("SELECT value FROM assumption WHERE concept_id='shares_outstanding' "
                         "AND scenario_id=?", (f"{model_id}-base",)).fetchone()[0]
        nd = con.execute("SELECT value FROM valuation WHERE metric='net_debt' AND scenario_id=?",
                         (f"{model_id}-base",)).fetchone()[0]
        mi = con.execute("SELECT value FROM valuation WHERE metric='minority_interest' "
                         "AND scenario_id=?", (f"{model_id}-base",)).fetchone()[0]
        stored = con.execute("SELECT value FROM valuation WHERE metric='share_value' "
                             "AND method='dcf' AND scenario_id=?", (f"{model_id}-base",)).fetchone()[0]

        def replay(series, wacc):
            n = len(series)
            pv = sum(cf / (1 + wacc) ** (0.5 + i) for i, cf in enumerate(series))
            tv = series[-1] * (1 + g) / (wacc - g)
            return (pv + tv / (1 + wacc) ** n - nd - mi) / sh

        v0 = replay(fcff, w)
        v1 = replay(fcff, w + 0.01)
        sens = (v1 / v0 - 1) * 100
        conf = "high" if abs(v0 / stored - 1) < 0.02 else "medium"
        con.execute("INSERT INTO exposure(exposure_id,model_id,factor_class,factor_id,channel,"
                    "direction,sensitivity,unit,basis_concept,basis_evidence,confidence,method,"
                    "status) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
                    (f"{model_id}-X-rate", model_id, "rate", "ust_10y" if m["currency"] == "USD"
                     else "eur_10y", "discount_rate", "negative", round(sens, 3),
                     "pct_share_value_per_100bp", "wacc",
                     f"replay of the stored FCFF series at WACC +100 bp (wacc {w:.4f}, mid-year)",
                     conf, "dcf_replay", "quantified"))
        print(f"{model_id}: v2 loaded; replay {v0:.2f} vs stored {stored:.2f}; rate sens {sens:.1f} pct")

    # version 2
    def collect(sql):
        return [str(r[0]) for r in con.execute(sql).fetchall()]

    fh = sha256_text("\n".join(collect("SELECT fact_id||'|'||value FROM fact ORDER BY fact_id")))
    ah = sha256_text("\n".join(collect(
        "SELECT assumption_id||'|'||value FROM assumption ORDER BY assumption_id")))
    bh = sha256_text("\n".join(collect(
        "SELECT binding_id||'|'||sheet||'|'||cell FROM binding ORDER BY binding_id")))
    log = [{"concept_id": "model", "year": None,
            "old": f"v1 generated template ({v1_version['version_id']})",
            "new": "v2 institutional driver-tree model: revenue drivers, cost-line ratios, "
                   "scenarios, DCF with reverse DCF, multiples cross-check and street consensus",
            "reason": "generalisation of the Delta v2 institutional model to the whole gold set"}]
    new_ass = {(r["concept_id"], r["from_year"]): r["value"] for r in con.execute(
        "SELECT concept_id, from_year, value FROM assumption")}
    for (concept, year), val in sorted(new_ass.items(), key=lambda x: (x[0][0], x[0][1] or 0)):
        old = old_assumptions.get((concept, year))
        if old is None or abs(old - val) > 1e-12:
            log.append({"concept_id": concept, "year": year, "old": old, "new": val,
                        "reason": "new in v2" if old is None else "v2 driver tree"})
    log.extend(m.get("extra_change_log", []))
    for (concept, year), val in sorted(old_assumptions.items(), key=lambda x: x[0][0]):
        if (concept, year) not in new_ass:
            log.append({"concept_id": concept, "year": year if year is not None else "all",
                        "old": val, "new": None,
                        "reason": "removed: v1 template driver replaced by the driver tree"})
    now = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    con.execute("INSERT INTO version(version_id,model_id,version_no,created_at,author,"
                "parent_version_id,change_log,facts_hash,assumptions_hash,bindings_hash) "
                "VALUES (?,?,?,?,?,?,?,?,?,?)",
                (f"{model_id}-v{new_no}", model_id, new_no, now,
                 "Gregoire Defawe with the book tool", v1_version["version_id"],
                 json.dumps(log), fh, ah, bh))
    con.commit()
    con.execute("PRAGMA foreign_keys = ON")
    bad = con.execute("PRAGMA foreign_key_check").fetchall()
    if bad:
        print("FK problems:", bad[:5])
    for t in ["concept", "filing", "fact", "scenario", "binding", "assumption", "estimate",
              "valuation", "consensus", "exposure", "version"]:
        print(" ", t, con.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0])
    con.close()


if __name__ == "__main__":
    main()
