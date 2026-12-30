#!/usr/bin/env python3
"""Schema v0.4 migration and lineage repair on the private book databases.

Additive only: model.market_snapshot_date, exposure.method, exposure.status.
Then the repairs the audit asked for, applied to every database given:
  - as_of_date becomes the accounting cut (fiscal year end) and
    market_snapshot_date carries the market slice (29 Dec 2026);
  - file_ref points at the workbook of the active version;
  - version.parent_version_id is restored from the version order where it was
    left NULL at load time.

Usage:
  python scripts/migrate_v04.py --db a.db b.db ... --snapshot 2026-12-29
"""
import argparse
import os
import sqlite3

# workbook actually loaded for the active version of each model
FILE_REF = {
    "NVDA-2026": "goldset/NVDA/recalc3/NVIDIA_model_v3.xlsx",
    "COST-2026": "goldset/COST/recalc4/COST_model_v4.xlsx",
    "UCB-2025": "goldset/UCB/recalc5/UCB_model_v5.xlsx",
    "SOL-2025": "goldset/SOL/recalc2/SOL_model_v2.xlsx",
    "SPCX-2026": "goldset/SPCX/recalc2/SPCX_valuation_model_v2.xlsx",
}


def cols(con, table):
    return [r[1] for r in con.execute(f"PRAGMA table_info({table})")]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--db", nargs="+", required=True)
    ap.add_argument("--snapshot", default="2026-12-29")
    a = ap.parse_args()
    for path in a.db:
        con = sqlite3.connect(path)
        con.execute("PRAGMA foreign_keys = ON")
        mcols = cols(con, "model")
        if "market_snapshot_date" not in mcols:
            con.execute("ALTER TABLE model ADD COLUMN market_snapshot_date TEXT")
        ecols = cols(con, "exposure")
        if "method" not in ecols:
            con.execute("ALTER TABLE exposure ADD COLUMN method TEXT")
        if "status" not in ecols:
            con.execute("ALTER TABLE exposure ADD COLUMN status TEXT")

        mid, fye = con.execute("SELECT model_id, fiscal_year_end FROM model").fetchone()
        con.execute("UPDATE model SET as_of_date=?, market_snapshot_date=? WHERE model_id=?",
                    (fye, a.snapshot, mid))
        if mid in FILE_REF:
            con.execute("UPDATE model SET file_ref=? WHERE model_id=?", (FILE_REF[mid], mid))

        # lineage: every version after the first links to the one before it
        vs = con.execute("SELECT version_id, version_no, parent_version_id FROM version "
                         "ORDER BY version_no").fetchall()
        fixed = 0
        for i, (vid, vno, parent) in enumerate(vs):
            want = vs[i - 1][0] if i > 0 else None
            if parent != want:
                con.execute("UPDATE version SET parent_version_id=? WHERE version_id=?",
                            (want, vid))
                fixed += 1
        con.commit()
        print(f"{os.path.basename(path):16s} {mid:10s} as_of={fye} snapshot={a.snapshot} "
              f"versions={len(vs)} parents_fixed={fixed}")
        con.close()


if __name__ == "__main__":
    main()
