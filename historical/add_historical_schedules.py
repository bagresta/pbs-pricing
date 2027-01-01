"""
Add the printed PBS and RPBS schedules of 1960-2003 to combined_df_slim.csv.gz.

    python historical/add_historical_schedules.py "PBS and RPBS Schedules 1951-2003 - combined long format.xlsx"

Source: the digitised schedules (one snapshot a year, usually November or December; then each edition from August 2003 to December 2006). Every priced
line becomes one row per brand, with source = "historical_schedule" and scheme = PBS or RPBS.
Re-running replaces the earlier historical rows, so it is safe to run twice.

- dpmq_dpma: the printed dispensed price for the maximum quantity (pre-1966 pounds, shillings and
  pence converted at the 1966 changeover rate, $2 = 1 pound; no inflation adjustment).
- aemp: not printed in these schedules. From December 1972 on it is back-calculated from the DPMQ
  with the pharmacy mark-up and dispensing fee in force at the schedule date (Pharmacy Guild Digest,
  "Structure of Pharmacists' Remuneration - PBS") and a 10% wholesale margin (AEMP = 90% of the
  price to pharmacist) until June 2006; from July 2006 (Fourth Agreement) the wholesale mark-up of
  7.52% of the AEMP ($69.94 flat above $930.06) and the $40 cap on the pharmacy mark-up above $1,000. aemp_source = "backcalculated_dpmq". Before 1972
  the remuneration also included container fees, so no AEMP is given ("not_printed").
- item_code: the printed Code No. (check letter added to the 4-digit codes used before 1973).
  For editions printed without codes (1960-63, December 1967 and December 1972) the code is taken
  from the nearest edition with the same drug, form, strength and maximum; lines that never match
  get a code "H<item>-<n>" built from the 1960-63 item number.
- drug_name: PBS reused some item codes for other drugs, so the printed name decides. Where a code
  is the same product in the April 2007 data (same code and drug), the modern name is used
  (Acyclovir -> Aciclovir); otherwise the printed name in title case.
"""
import re, sys, gzip, io, os
from pathlib import Path
import openpyxl
import pandas as pd

HERE = Path(__file__).resolve().parent.parent
SLIM = HERE / "combined_df_slim.csv.gz"
sys.path.insert(0, str(HERE))
from cloud_update import COLS, load_slim, write_slim  # noqa: E402

SRC = "historical_schedule"
CK = "BCDEFGHJKLMNPQRTWXY"

# Ready-prepared (RP) and extemporaneous (EP) fees with the mark-up regime, from the date they applied.
# 33 = 33 1/3% on price to pharmacist; 25 = 25%; T1 = 10% under $180, $18 to $360, 5% above;
# T2 = 10% under $180, $18 to $450, 4% above.
# T3 (Fourth Agreement, 1 July 2006) = T2 with the pharmacy mark-up capped at $40 above $1,000, and a wholesale
# mark-up of 7.52% of the AEMP (flat $69.94 above a $930.06 AEMP) in place of the 10% wholesale margin.
FEES = [("1972-01-01",.39,.64,"33"),("1972-05-01",.42,.64,"33"),("1972-10-01",.44,.64,"33"),("1972-12-01",.45,.64,"33"),
 ("1973-01-01",.50,.72,"33"),("1973-07-01",.61,.83,"33"),("1974-01-01",.68,.90,"33"),("1974-07-01",.84,1.06,"33"),
 ("1975-07-01",.90,1.12,"33"),("1976-07-01",1.02,1.24,"33"),("1977-01-01",1.07,1.29,"33"),("1977-07-01",1.21,1.43,"33"),
 ("1978-08-01",1.35,1.95,"25"),("1980-05-01",1.31,1.91,"25"),("1980-12-01",1.26,1.89,"25"),("1981-07-01",1.51,2.14,"25"),
 ("1982-01-01",1.66,2.29,"25"),("1982-07-01",1.73,2.54,"25"),("1984-01-01",1.98,2.89,"25"),("1984-07-01",2.13,3.09,"25"),
 ("1985-07-01",2.30,3.33,"25"),("1986-01-01",2.35,3.40,"25"),("1986-07-01",2.40,3.47,"25"),("1986-09-01",2.46,3.56,"25"),
 ("1987-06-01",2.50,3.62,"25"),("1988-07-01",2.59,3.76,"25"),("1988-08-01",2.64,3.83,"25"),("1989-02-01",2.59,3.76,"25"),
 ("1990-01-01",2.54,3.68,"25"),("1990-07-01",2.57,3.72,"25"),("1991-01-01",3.43,4.96,"T1"),("1992-08-01",3.57,5.16,"T1"),
 ("1993-01-01",3.69,5.34,"T1"),("1993-07-01",3.75,5.43,"T1"),("1994-01-01",3.83,5.55,"T1"),("1994-07-01",3.98,5.77,"T1"),
 ("1995-01-01",4.06,5.89,"T1"),("1995-07-01",4.27,6.10,"T1"),("1996-07-01",4.29,6.13,"T1"),("1997-07-01",4.34,6.20,"T1"),
 ("1999-07-01",4.39,6.27,"T1"),("2000-07-01",4.40,6.28,"T2"),("2001-02-01",4.50,6.38,"T2"),("2001-07-01",4.53,6.44,"T2"),
 ("2001-10-01",4.68,6.59,"T2"),("2002-02-01",4.58,6.49,"T2"),("2002-07-01",4.62,6.56,"T2"),
 ("2003-07-01",4.66,6.63,"T2"),("2004-07-01",4.70,6.70,"T2"),
 ("2005-07-01",4.75,6.78,"T2"),("2006-04-01",4.94,6.97,"T2"),("2006-07-01",5.15,7.19,"T3")]
# The December 1990 pharmacists' book already prints the January 1991 fee structure (its bound-in letter says so).
REGIME_DATE = {"1990-12-01": "1991-01-01"}


def regime(d):
    d = REGIME_DATE.get(d, d)
    hit = [f for f in FEES if f[0] <= d]
    return hit[-1] if hit else None


def backcalc_aemp(dp, d, extemp):
    r = regime(d)
    if r is None or dp is None:
        return None
    _, rp, ep, g = r
    x = dp - (ep if extemp else rp)
    if x <= 0:
        return None
    if g == "33":
        ptp = x * 3 / 4
    elif g == "25":
        ptp = x / 1.25
    else:
        hi, top = (360, 1.05) if g == "T1" else (450, 1.04)
        ptp = x / 1.1 if x < 198 else (x - 18 if x <= hi + 18 else x / top)
        if g == "T3" and x > 1040:
            ptp = x - 40
    if g == "T3":
        return round(ptp / 1.0752, 2) if ptp <= 1000 else round(ptp - 69.94, 2)
    return round(ptp * 0.9, 2)


def fullcode(c):
    c = str(c).strip() if c else ""
    return c + CK[int(c) % 19] if re.fullmatch(r"\d{4}", c) else c


def nstr(s):
    s = str(s or "").lower()
    s = re.sub(r"\b(tab|tabs|cap|caps|amp|amps|vial|supp|pess)\b\.?", "", s)
    s = s.replace("cc.", "ml").replace("cc", "ml").replace("mil.", "ml").replace("mil", "ml").replace("mgm", "mg")
    return re.sub(r"[\s.,]", "", s)


def is_caps(s):
    return isinstance(s, str) and re.search(r"[A-Z]{3}", s) and s == s.upper()


def title(s):
    s = re.sub(r"\s+", " ", str(s)).strip()
    if not s:
        return s
    t = s.title()
    # str.title() capitalises after digits and apostrophes: Alfa-2A -> Alfa-2a, Chemist'S -> Chemist's
    t = re.sub(r"(?<=\d)([A-Z])\b", lambda m: m.group(1).lower(), t)
    return re.sub(r"'([A-Z])\b", lambda m: "'" + m.group(1).lower(), t)


def sentence(s):
    """Lower-case a field printed in capitals, keeping a capital first letter."""
    s = re.sub(r"\s+", " ", str(s or "")).strip()
    if is_caps(s):
        s = s.lower()
    return s[:1].upper() + s[1:]


def main(xlsx):
    wb = openpyxl.load_workbook(xlsx, read_only=True, data_only=True)
    it = wb["Benefits"].iter_rows(values_only=True)
    h = next(it); I = {k: i for i, k in enumerate(h)}
    rows = [r for r in it]
    G = lambda r, k: r[I[k]]
    CODE = "Code No. (1964, 1965 and 1968 on)"
    DP = "Dispensed price in dollars at the 1966 changeover rate (derived)"

    def key(r, withmax=True):
        k = (str(G(r, "Drug name key (derived)")).upper(), str(G(r, "Form (derived)")).lower(), nstr(G(r, "Strength and form")))
        return k + ((str(G(r, "Maximum, number (derived)")),) if withmax else ())

    coded = {}
    for r in rows:
        c = fullcode(G(r, CODE))
        if c and "RPBS" not in G(r, "Edition"):
            for wm in (True, False):
                coded.setdefault((G(r, "Edition"), wm), {}).setdefault(key(r, wm), c)
    coded_eds = sorted({e for e, _ in coded})

    def impute(r):
        ed = G(r, "Edition")
        near = sorted(coded_eds, key=lambda e: abs(int(e[:4]) - int(ed[:4])))
        near = [e for e in near if abs(int(e[:4]) - int(ed[:4])) <= 6][:4]
        for wm in (True, False):
            for e in near:
                c = coded[(e, wm)].get(key(r, wm))
                if c:
                    return c
        return None

    # modern data: names and ATC codes by item code, as of the first month PBS published (April 2007)
    slim = load_slim(SLIM)
    slim = slim[slim["source"] != SRC]
    srt = slim.sort_values("price_date")
    first = srt.drop_duplicates("item_code")
    first = first[first["price_date"] <= "2008-12-01"]
    last = srt.drop_duplicates("item_code", keep="last").set_index("item_code")
    months = pd.to_datetime(srt["price_date"]).dt.to_period("M")
    gap = months.groupby(srt["item_code"]).apply(lambda m: (m.drop_duplicates().astype("int64").diff().max() or 0))
    MOD = {}
    for c, n in zip(first["item_code"], first["drug_name"]):
        # Follow later renames (Frusemide -> Furosemide) while the code stays continuously listed.
        MOD[c] = last.loc[c, "drug_name"] if gap.get(c, 0) <= 12 else n
    ATC = dict(zip(first["item_code"], first["atc"]))
    FIRST = dict(zip(first["item_code"], first["drug_name"]))

    def stem(s):
        return re.sub(r"[^a-z]", "", str(s).lower())[:5]

    out, synth = [], {}
    namevotes = {}
    for r in rows:
        dp = G(r, DP)
        if not isinstance(dp, (int, float)) or dp <= 0:
            continue
        ed = G(r, "Edition"); d = ed[:10]; scheme = "RPBS" if "RPBS" in ed else "PBS"
        code = fullcode(G(r, CODE)) or impute(r)
        if not code:
            k = (G(r, "Item No. (to 1963)"),) + key(r)
            if k not in synth:
                n = sum(1 for x in synth if x[0] == k[0]) + 1
                synth[k] = f"H{k[0]}-{n}"
            code = synth[k]
        printed = G(r, "Drug name (as printed)") or G(r, "Drug name key (derived)")
        linked = code in MOD and (stem(MOD[code]) == stem(printed) or stem(FIRST[code]) == stem(printed) or d >= "1990")
        if linked and d >= "1988":
            namevotes.setdefault(str(printed).upper(), {}).setdefault(MOD[code], 0)
            namevotes[str(printed).upper()][MOD[code]] += 1
        sub = G(r, "Sub-heading, or manner of administration and form") or G(r, "Form (derived)") or ""
        form = sentence(" ".join(x for x in [sentence(sub), str(G(r, "Strength and form") or "").strip()] if x))
        printed_price = str(G(r, "Rate or price as printed") or "")
        extemp = "§" in printed_price or "#" in printed_price
        aemp = backcalc_aemp(round(float(dp), 2), d, extemp)
        brands = [b.strip() for b in str(G(r, "Proprietary names printed against the line (1970 on)") or "").split(";") if b.strip()]
        if not brands:  # before 1970 the price lines are per manufacturer, not per brand
            m = str(G(r, "Manufacturers (looked up)") or "")
            m = re.sub(r",?\s*\b(Pty\.?|Ltd\.?|Limited|Proprietary)(?=[\s;,]|$)", "", m)
            brands = ["; ".join(x.strip(" ,") for x in m.split(";") if x.strip(" ,"))]
        for b in brands:
            out.append(dict(price_date=d, item_code=code, printed=str(printed), brand_name=title(b) if b else pd.NA,
                            form=form, formulary=pd.NA, aemp=aemp, dpmq_dpma=round(float(dp), 2),
                            atc=ATC.get(code) if linked else pd.NA, source=SRC,
                            aemp_source="backcalculated_dpmq" if aemp is not None else "not_printed",
                            dispensing_setting=pd.NA, scheme=scheme))
    NAME = {k: max(v, key=v.get) for k, v in namevotes.items()}
    hist = pd.DataFrame(out)
    hist["drug_name"] = [NAME.get(p.upper(), title(p)) for p in hist["printed"]]
    hist = hist.drop(columns="printed")
    for c in COLS:
        if c not in hist.columns:
            hist[c] = pd.NA
    hist = hist[COLS].drop_duplicates()
    allrows = pd.concat([slim, hist], ignore_index=True)
    write_slim(allrows, SLIM)
    print(f"historical rows: {len(hist):,} from {hist['price_date'].nunique()} schedules "
          f"({(hist['scheme'] == 'RPBS').sum():,} RPBS); AEMP back-calculated on {hist['aemp'].notna().sum():,}; "
          f"{len(synth):,} 1960-63 presentations with no later code; total rows {len(allrows):,}")


if __name__ == "__main__":
    main(sys.argv[1])
