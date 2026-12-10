"""Affiliate-wise report from the bulk export's Combined_Report.csv.

    python affiliate_report.py Combined_Report.csv Affiliate_data_4_5.xlsx

Writes Affiliate_Report.xlsx next to the CSV, with four sheets:
    By Affiliate   one row per affiliate
    By Brand       one row per affiliate and brand
    Matched        which source spellings fed each affiliate
    Unmatched      sources nobody claimed, biggest first

How a source is matched to an affiliate
---------------------------------------
Names are squashed to letters and digits only, so "finance buddha",
"Finance_Buddha" and "FINANCEBUDDHA" are one key. A source counts for an
affiliate when the squashed source starts with the squashed affiliate name,
which catches the suffixed variants the CRMs add, e.g. FinnanceBuddha_SAL.
Spellings that differ by more than that go in ALIASES below.

Check the Unmatched sheet on the first run. Anything large in there is a
spelling this does not know about yet; add it to ALIASES and run again.
"""
import pathlib
import re
import sys

import pandas as pd

# affiliate name in the sheet -> extra source spellings seen in the data
ALIASES = {
    "finance buddha": ["finnancebuddha"],
}

METRICS = ["total_leads", "hard_reject", "total_disbursed",
           "total_disbursed_loan_amount"]


def norm(value):
    """credmantra / Cred_Mantra / CRED MANTRA all collapse to one key."""
    return re.sub(r"[^a-z0-9]", "", str(value).lower())


def read_affiliates(path):
    """The sheet is one affiliate per row: first cell the affiliate, the
    rest its brands, with ragged trailing blanks."""
    raw = pd.read_excel(path, dtype=str).fillna("")
    pairs = {}
    for _, row in raw.iterrows():
        values = [v.strip() for v in row.tolist() if str(v).strip()]
        if len(values) < 2:
            continue
        pairs[values[0]] = values[1:]
    return pairs


def matches(source_key, affiliate):
    keys = [norm(affiliate)] + [norm(a) for a in ALIASES.get(affiliate, [])]
    return any(source_key.startswith(k) for k in keys if k)


def main():
    if len(sys.argv) < 3:
        sys.exit("Usage: python affiliate_report.py "
                 "Combined_Report.csv Affiliate_data_4_5.xlsx")
    csv_path = pathlib.Path(sys.argv[1])
    sheet_path = pathlib.Path(sys.argv[2])

    data = pd.read_csv(csv_path)
    for column in METRICS:
        data[column] = pd.to_numeric(data[column], errors="coerce").fillna(0)
    data["source_key"] = data["source"].map(norm)
    data["brand_key"] = data["brand_name"].map(norm)

    affiliates = read_affiliates(sheet_path)
    print(f"{len(affiliates)} affiliates, {len(data)} rows of data\n")

    rows, matched, claimed = [], [], set()
    for affiliate, brands in affiliates.items():
        hit = data[data["source_key"].map(lambda k: matches(k, affiliate))]
        claimed.update(hit.index)
        for spelling in sorted(set(hit["source"])):
            matched.append({"affiliate": affiliate, "source": spelling})

        for brand in brands:
            key = norm(brand)
            # the sheet writes "snap paisa" where the database says
            # "Snap Paisa React", so either may contain the other
            part = hit[hit["brand_key"].map(
                lambda b: b.startswith(key) or key.startswith(b)
            )]
            if part.empty:
                rows.append({"affiliate": affiliate, "brand": brand,
                             "database": "", **{m: 0 for m in METRICS}})
                continue
            for db, grp in part.groupby("brand_name"):
                rows.append({"affiliate": affiliate, "brand": brand,
                             "database": db,
                             **{m: grp[m].sum() for m in METRICS}})

    by_brand = pd.DataFrame(rows)
    by_affiliate = (by_brand.groupby("affiliate", as_index=False)[METRICS]
                    .sum())
    for frame in (by_brand, by_affiliate):
        frame["conversion_%"] = (
            frame["total_disbursed"]
            .div(frame["total_leads"].where(frame["total_leads"] != 0))
            .fillna(0).mul(100).round(2)
        )

    spare = data.drop(index=claimed)
    unmatched = (spare.groupby("source", as_index=False)[METRICS].sum()
                 .sort_values("total_leads", ascending=False))

    out = csv_path.parent / "Affiliate_Report.xlsx"
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        by_affiliate.to_excel(writer, sheet_name="By Affiliate", index=False)
        by_brand.to_excel(writer, sheet_name="By Brand", index=False)
        pd.DataFrame(matched).to_excel(writer, sheet_name="Matched",
                                       index=False)
        unmatched.to_excel(writer, sheet_name="Unmatched", index=False)

    print(by_affiliate.to_string(index=False))
    blank = by_brand[by_brand["database"] == ""]
    if not blank.empty:
        print(f"\n{len(blank)} affiliate/brand pairs found no data:")
        for _, r in blank.iterrows():
            print(f"  {r['affiliate']:<16} {r['brand']}")
    print(f"\n-> {out}")
    print("Check the Unmatched sheet for spellings to add to ALIASES.")


if __name__ == "__main__":
    main()
