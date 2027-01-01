"""
Monthly update of combined_df_slim.csv.gz, run by GitHub Actions
(.github/workflows/update-data.yml). It needs no local files: the slim file in
this repo is the starting point and pbs.gov.au is the source.

    python cloud_update.py                   # add new months, re-check the newest 2
    python cloud_update.py --from 2026-07    # re-download this month and every later one
    python cloud_update.py --dry-run         # report only, write nothing

Months are always REPLACED, never appended, so running it twice cannot load a
month twice. Nothing is written unless every check in validate() passes.

Exit codes: 0 = fine (updated or already current), 1 = a check or download failed.
"""
import argparse
import gzip
import io
import json
import os
import sys
from datetime import date, datetime, timezone
from pathlib import Path

import pandas as pd

import update_pbs_data as pbs

HERE = Path(__file__).resolve().parent
SLIM = HERE / "combined_df_slim.csv.gz"
STATUS = HERE / "data_status.json"

COLS = ["price_date", "item_code", "drug_name", "brand_name", "form", "formulary",
        "aemp", "dpmq_dpma", "atc", "source", "aemp_source", "dispensing_setting", "scheme"]
SPLIT_DATE = "2013-08-01"            # before this PBS published one combined file
FIRST_SETTING_MONTH = "2026-07-01"   # PBS files list one row per dispensing setting from here


class CheckFailed(Exception):
    pass


def load_slim(path):
    df = pd.read_csv(path, low_memory=False, dtype={c: str for c in COLS if c not in ("aemp", "dpmq_dpma")})
    for c in COLS:
        if c not in df.columns:
            df[c] = pd.NA
    return df[COLS]


def tidy(raw, source, month):
    """One PBS spreadsheet -> rows in the slim layout (same rules as export_slim_parquet.py)."""
    rename = pbs.EFC_RENAME if source == "efc" else pbs.NON_EFC_RENAME
    df = raw.rename(columns={**rename, "Dispensing setting": "dispensing_setting"})
    need = ["item_code", "drug_name", "brand_name", "form", "formulary", "aemp", "dpmq_dpma"]
    if month >= FIRST_SETTING_MONTH:
        need.append("dispensing_setting")
    missing = [c for c in need if c not in df.columns]
    if missing:
        raise CheckFailed(f"{month} {source}: PBS changed its spreadsheet, no column for {missing}. "
                          f"Columns found: {list(raw.columns)}")
    df = df.dropna(subset=["item_code"]).copy()
    df["price_date"], df["source"] = month, source
    for c in ("aemp", "dpmq_dpma"):
        df[c] = pd.to_numeric(df[c], errors="coerce")
    for c in ("drug_name", "brand_name"):
        df[c] = df[c].str.strip().str.title()
    df["aemp_source"] = df["aemp"].notna().map({True: "published", False: "still_missing"})
    for c in COLS:
        if c not in df.columns:
            df[c] = pd.NA
    return df[COLS].drop_duplicates()


def fetch_month(month, files):
    frames = []
    for source in ("efc", "non_efc"):
        hit = [f for f in files if f["source"] == source]
        if not hit:
            raise CheckFailed(f"{month}: the PBS page lists no {source} file yet")
        raw = pbs.try_download(hit[0]["url"])
        if raw is None:
            raise CheckFailed(f"{month} {source}: download failed ({hit[0]['url']})")
        sheet = pbs.read_xlsx(raw)
        if sheet is None:
            raise CheckFailed(f"{month} {source}: could not read the spreadsheet")
        frames.append(tidy(sheet, source, month))
    return pd.concat(frames, ignore_index=True)


def items(df):
    return df["item_code"].nunique()


def validate(month, new, previous):
    """previous = the month before, whether already held or fetched in this run."""
    if new["aemp"].isna().mean() > 0.02:
        raise CheckFailed(f"{month}: {new['aemp'].isna().mean():.0%} of rows have no AEMP")
    if (new["aemp"] < 0).any():
        raise CheckFailed(f"{month}: negative AEMP found")
    if previous is not None and len(previous):
        ratio = items(new) / items(previous)
        if not 0.85 <= ratio <= 1.15:
            raise CheckFailed(f"{month}: {items(new):,} PBS items against {items(previous):,} the month before")


def same(a, b):
    def canon(d):
        d = d[COLS].copy()
        for c in ("aemp", "dpmq_dpma"):
            d[c] = d[c].astype(float).round(4).astype(str)
        return d.fillna("").astype(str).sort_values(COLS).reset_index(drop=True)
    return len(a) == len(b) and canon(a).equals(canon(b))


def write_slim(df, path):
    # Grouping each product's rows together roughly halves the compressed size.
    df = df.sort_values(["item_code", "brand_name", "form", "dispensing_setting", "price_date"],
                        kind="stable", na_position="first")
    buf = io.StringIO()
    df.to_csv(buf, index=False, lineterminator="\n")
    tmp = path.with_suffix(".tmp")
    with open(tmp, "wb") as f, gzip.GzipFile(filename="", fileobj=f, mode="wb", compresslevel=9, mtime=0) as z:
        z.write(buf.getvalue().encode("utf-8"))
    os.replace(tmp, path)


def summary(text):
    print(text)
    if os.getenv("GITHUB_STEP_SUMMARY"):
        with open(os.environ["GITHUB_STEP_SUMMARY"], "a", encoding="utf-8") as f:
            f.write(text + "\n")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--from", dest="start", metavar="YYYY-MM")
    ap.add_argument("--recheck", type=int, default=2, help="newest months to compare with PBS again (default 2)")
    ap.add_argument("--dry-run", action="store_true")
    a = ap.parse_args()

    df = load_slim(SLIM)
    before = len(df)
    df = df.drop_duplicates()
    duplicates = before - len(df)
    held = sorted(df["price_date"].unique())
    latest = held[-1]

    available = {}
    for f in pbs.scrape_available_files():
        available.setdefault(f["date"].isoformat(), []).append(f)
    if not available or max(available) < latest:
        raise CheckFailed(f"PBS page lists nothing as recent as {latest}; its layout may have changed")

    if a.start:
        start = datetime.strptime(a.start, "%Y-%m").date().isoformat()
    else:
        start = held[-min(a.recheck, len(held))] if a.recheck else None
        # Months loaded before this script existed have no dispensing setting: reload them once.
        old = df[(df["price_date"] >= FIRST_SETTING_MONTH)]
        lacking = old.groupby("price_date")["dispensing_setting"].apply(lambda s: s.isna().all())
        if lacking.any():
            start = min(x for x in [start, lacking[lacking].index.min()] if x)
    if start and start < SPLIT_DATE:
        raise CheckFailed("Months before August 2013 use the old layout; this script doesn't reload them")
    todo = sorted(m for m in available if m >= SPLIT_DATE and (m > latest or (start and m >= start)))

    months = {}
    changed = []
    for m in todo:
        new = fetch_month(m, available[m])
        earlier = [x for x in set(held) | set(months) if x < m]
        prev = max(earlier) if earlier else None
        validate(m, new, months.get(prev, df[df["price_date"] == prev]) if prev else None)
        current = df[df["price_date"] == m]
        if m in held and same(new, current):
            print(f"  {m}: unchanged ({len(new):,} rows)")
            continue
        changed.append(f"{m}: {'replaced' if m in held else 'added'}, {len(new):,} rows, {items(new):,} items")
        months[m] = new

    if not changed and not duplicates:
        summary(f"PBS pricing already current: latest month {latest}, {len(df):,} rows.")
        return
    out = pd.concat([df[~df["price_date"].isin(months)], *months.values()], ignore_index=True)
    if out.duplicated().any():
        raise CheckFailed("duplicate rows after merging")
    latest = out["price_date"].max()
    lines = [f"PBS pricing now runs to {latest}: {len(out):,} rows.", *("- " + c for c in changed)]
    if duplicates:
        lines.append(f"- removed {duplicates:,} rows that were exact copies of another row")
    if a.dry_run:
        summary("DRY RUN, nothing written\n" + "\n".join(lines))
        return
    write_slim(out, SLIM)
    recent = out[out["price_date"] >= sorted(out["price_date"].unique())[-6]]
    STATUS.write_text(json.dumps({
        "latest_month": latest, "rows": len(out), "months": int(out["price_date"].nunique()),
        "items_in_latest_month": items(out[out["price_date"] == latest]),
        "rows_by_recent_month": {k: int(v) for k, v in recent.groupby("price_date").size().items()},
        "file_mb": round(SLIM.stat().st_size / 1e6, 1),
        "data_changed_at": datetime.now(timezone.utc).isoformat(timespec="seconds"),
        "last_change": changed or ["duplicates removed"],
    }, indent=2) + "\n", encoding="utf-8")
    if SLIM.stat().st_size > 90e6:
        raise CheckFailed("combined_df_slim.csv.gz is over 90 MB; GitHub refuses files over 100 MB")
    summary("\n".join(lines))


if __name__ == "__main__":
    try:
        main()
    except CheckFailed as e:
        summary(f"UPDATE STOPPED, data left as it was: {e}")
        sys.exit(1)
