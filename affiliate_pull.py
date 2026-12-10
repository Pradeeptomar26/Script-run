"""Lead-level rows per affiliate, pulled from every brand's database.

    python affiliate_pull.py 2026-11-01 2026-11-30
    python affiliate_pull.py 2026-11-01 2026-11-30 --only=clickpe
    python affiliate_pull.py --selftest

Reads Affiliate_data_4_5.xlsx (affiliate in the first column, its brands
after it) and writes, for 01-11-26 to 30-11-26:

    affiliate pull/01-11-26_30-11-26/clickpe/Snap paisa_01-11-26_30-11-26.xlsx
    affiliate pull/01-11-26_30-11-26/clickpe.xlsx        <- that affiliate merged
    affiliate pull/01-11-26_30-11-26/All_Affiliates_...  <- everything

No PAN column anywhere, by request.

Needs .env beside this file:

    METABASE_URL=http://13.204.226.144:3000
    METABASE_EMAIL=you@fintechcloud.com
    METABASE_PASSWORD=your password

Keep .env out of git and off shared drives - it is a password.
"""
import datetime as dt
import io
import json
import os
import pathlib
import re
import sys
import time

import pandas as pd
import requests
from dotenv import load_dotenv

HERE = pathlib.Path(__file__).resolve().parent
load_dotenv(HERE / ".env")
BASE_URL = os.getenv("METABASE_URL", "").rstrip("/")
EMAIL = os.getenv("METABASE_EMAIL")
PASSWORD = os.getenv("METABASE_PASSWORD")

SHEET = HERE / "Affiliate_data_4_5.xlsx"
OUT_ROOT = HERE / "affiliate pull"

# Where a brand name in the sheet matches more than one database, name the
# right one here. Check the "brand -> database" column the script prints on
# every run; if one looks wrong, add or change an entry.
# Where the sheet spells an affiliate differently from the CRMs, list the
# real source values here. Both the sheet name and these are matched.
SOURCE_ALIASES = {
    "karrofin": ["kroffin"],
}

BRAND_DB = {
    "snappaisa": "Snap Paisa React",
    "duniya": "Duniya React",
    "tejas": "Tejas React",
    "fastpaisa": "Fast paise React",
    "jhatphatcash": "Jhatpat",
}

# PAN is deliberately absent from both selects.
INHOUSE_SQL = """
WITH ut AS (
    SELECT DISTINCT ON (lead_id)
        lead_id, utm_source, utm_campaign, utm_medium, click_id
    FROM public."UtmTracking"
    WHERE lead_id IS NOT NULL
      -- bounded to the window, or this ranks the whole table and throws it away
      AND lead_id IN (
          SELECT id FROM public."Lead"
          WHERE created_at >= TIMESTAMP '{start_ist}'
            AND created_at <  TIMESTAMP '{end_ist}'
      )
    ORDER BY lead_id, id DESC
)
SELECT
    LD.lead_no AS "Lead No",
    LD.is_reloan_case AS "Is Reloan Case",
    LD.source AS "Source",
    LD.loan_amount AS "Loan Amount",
    LD.rejection_remarks AS "Rejection Remarks",
    LD.lead_stage AS "Lead Stage",
    LD.created_at::date AS "Applied On",
    D.disbursal_date::date AS "Disbursal Date",
    CASE WHEN D.is_disbursed = TRUE THEN D.amount ELSE 0 END AS "Amount Disbursed",
    COALESCE(UT.utm_source, LD.source) AS "UTM Source",
    UT.utm_campaign AS "UTM Campaign",
    UT.utm_medium AS "UTM Medium",
    COALESCE(UT.click_id::text, LD.clickid::text) AS "Click ID"
FROM public."Lead" AS LD
LEFT JOIN public."Disbursal" AS D
    ON D.lead_id = LD.id AND D.is_disbursed = TRUE
LEFT JOIN ut AS UT ON UT.lead_id = LD.id
WHERE LD.created_at >= TIMESTAMP '{start_ist}'
  AND LD.created_at <  TIMESTAMP '{end_ist}'
  -- some brands tag the affiliate on the lead, others on the UTM row
  AND (LOWER(TRIM(LD.source)) IN ({sources})
       OR LOWER(TRIM(UT.utm_source)) IN ({sources}))
ORDER BY LD.created_at DESC;
"""

EIGHTBYTE_SQL = """
WITH loan_data AS (
    SELECT LN.*
    FROM public.loans AS LN
    INNER JOIN public.users AS U ON U.id = LN."userId"
    WHERE U."createdAt" >= TIMESTAMPTZ '{start_utc}'
      AND U."createdAt" <  TIMESTAMPTZ '{end_utc}'
      AND LN."applicationDate" < DATE '{app_before}'
),
disbursal_data AS (
    SELECT D."loanId", SUM(D."netAmount") AS net_amount
    FROM public.disbursements AS D
    INNER JOIN loan_data AS LN ON LN.id = D."loanId"
    GROUP BY D."loanId"
),
first_click AS (
    SELECT DISTINCT ON (T."userId", T."brandId")
        T."userId", T."brandId", T."utmSource", T."utmCampaign",
        T."utmMedium", T.clickid
    FROM public.utm_tracking AS T
    INNER JOIN (SELECT DISTINCT "userId", "brandId" FROM loan_data) AS LU
        ON LU."userId" = T."userId" AND LU."brandId" = T."brandId"
    ORDER BY T."userId", T."brandId", T."capturedAt" ASC NULLS LAST, T.id ASC
)
SELECT
    U."formattedUserId" AS "Lead No",
    LN.is_repeat_loan AS "Is Reloan Case",
    UT."utmSource" AS "Source",
    LN.amount AS "Loan Amount",
    NULL::text AS "Rejection Remarks",
    CASE
        WHEN LN.status::text IN ('ACTIVE','COMPLETED','SETTLED','PARTIALLY_PAID')
         AND LN."disbursementDate" IS NOT NULL AND DS."loanId" IS NOT NULL
            THEN 'Disbursed'
        WHEN LN.status::text = 'PENDING' THEN 'Loan Application Pending'
        ELSE LN.status::text
    END AS "Lead Stage",
    (U."createdAt" AT TIME ZONE 'Asia/Kolkata')::date AS "Applied On",
    LN."disbursementDate"::date AS "Disbursal Date",
    CASE
        WHEN LN.status::text IN ('ACTIVE','COMPLETED','SETTLED','PARTIALLY_PAID')
         AND LN."disbursementDate" IS NOT NULL AND DS."loanId" IS NOT NULL
            THEN DS.net_amount
        ELSE 0
    END AS "Amount Disbursed",
    UT."utmSource" AS "UTM Source",
    UT."utmCampaign" AS "UTM Campaign",
    UT."utmMedium" AS "UTM Medium",
    UT.clickid AS "Click ID"
FROM loan_data AS LN
INNER JOIN public.users AS U ON U.id = LN."userId"
LEFT JOIN disbursal_data AS DS ON DS."loanId" = LN.id
INNER JOIN first_click AS UT
    ON UT."userId" = LN."userId" AND UT."brandId" = LN."brandId"
   AND LOWER(TRIM(UT."utmSource")) IN ({sources})
ORDER BY U."createdAt" ASC, LN.id;
"""

COLUMNS = ["Lead No", "Is Reloan Case", "Source", "Loan Amount",
           "Rejection Remarks", "Lead Stage", "Applied On", "Disbursal Date",
           "Amount Disbursed", "UTM Source", "UTM Campaign", "UTM Medium",
           "Click ID"]


DATE_COLUMNS = ["Applied On", "Disbursal Date"]

# Buckets copied from the Excel macro, so the Summary sheet matches it.
DISBURSED = {"DISBURSED", "CLOSED", "PARTIAL_PAYMENT", "SETTLED"}
HARD_REJECT = {
    "HARD_REJECT", "HARD_REJECTED", "MANUALLY_REJECT", "BRE_MANUALLY_REJECT",
    "REJECTED", "BRE_REJECTED", "HARD_REJECT_ARCHIVE",
    "PENDING_EMPLOYEMENT_WITH_SELF_EMPLOYEED",
}
PRE_SANCTION = {
    "NEW", "BRE_REJECT", "COMPLETE_REGISTRATION", "ADD_EMPLOYEMENT",
    "VERIFY_EMAIL_OTP", "VRIFY_EMAIL_OTP", "LOAN APPLICATION PENDING",
    "ONBOARDING", "LOAN_REQUESTED", "PARTIAL_REGISTERED_LEAD",
}
POST_SANCTION = {
    "AA_FAILED", "BRE_APPROVED", "SEND_AADHAAR_OTP", "VERIFY_AADHAAR_KYC",
    "REJECT_AADHAR_KYC", "SANCTION_COMPLETED", "REFERENCE_ADDED", "DORMANT",
    "ON_HOLD", "SOFT_REJECTED", "MANDATE_REGISTERED", "KYC_DOC_UPLOADED",
    "DISBURSAL_INI", "DISBURSAL_FAILED", "KYC_MANUALLY_REJECT",
    # the macro never saw these; 8byte brands report them
    "ACTIVE", "SANCTIONED",
}

# Stages thrown away entirely, rows and all.
DROP_STAGES = {"WAIVE_OFF"}


def upper_stage(value):
    return str("" if value is None else value).strip().upper()


def drop_stages(df):
    """Remove the stages that must not appear at all."""
    if "Lead Stage" not in df.columns:
        return df, 0
    keep = ~df["Lead Stage"].map(upper_stage).isin(DROP_STAGES)
    return df[keep], int((~keep).sum())


def as_number(value):
    """Loan Amount arrives as a number or as text with stray symbols."""
    if isinstance(value, (int, float)):
        number = float(value)
    else:
        text = str(value)
        for junk in (",", "Rs.", "Rs", "₹", " "):
            text = text.replace(junk, "")
        try:
            number = float(text)
        except (TypeError, ValueError):
            return 0.0
    # float("nan") parses happily, so an empty cell must be caught here
    return 0.0 if pd.isna(number) else number


def summarise(df, first):
    """The macro's table: everything before the last day, then the last day.

    `first` heads the left column; the right one is the newest Applied On
    actually present, exactly as the macro picks it.
    """
    when = [as_date(v) for v in df.get("Applied On", [])]
    stages = [upper_stage(v) for v in df.get("Lead Stage", [])]
    amounts = list(df.get("Loan Amount", [0] * len(df)))
    dated = [d for d in when if d]
    latest = max(dated) if dated else first

    count = {"DISBURSED": [0, 0], "HARD REJECT": [0, 0], "WIP": [0, 0]}
    loan, pre, post, unmapped = 0.0, 0, 0, {}
    for stage, day, amount in zip(stages, when, amounts):
        if day is None:
            continue
        if stage in DISBURSED:
            bucket = "DISBURSED"
        elif stage in HARD_REJECT:
            bucket = "HARD REJECT"
        elif stage in PRE_SANCTION or stage in POST_SANCTION:
            bucket = "WIP"
        else:
            key = stage or "(BLANK)"
            unmapped[key] = unmapped.get(key, 0) + 1
            continue
        count[bucket][1 if day == latest else 0] += 1
        if bucket == "DISBURSED":
            loan += as_number(amount)
        elif bucket == "WIP":
            if stage in PRE_SANCTION:
                pre += 1
            else:
                post += 1

    left, right = f"{first:%d-%m-%y}", f"{latest:%d-%m-%y}"
    rows = []
    for name in ("DISBURSED", "HARD REJECT", "WIP"):
        a, b = count[name]
        rows.append({"Row Labels": name, left: a, right: b,
                     "Grand Total": a + b,
                     "Loan Amount": int(loan) if name == "DISBURSED" else ""})
    totals = [sum(count[n][i] for n in count) for i in (0, 1)]
    rows.append({"Row Labels": "Grand Total", left: totals[0],
                 right: totals[1], "Grand Total": sum(totals),
                 "Loan Amount": int(loan)})
    main = pd.DataFrame(rows, columns=["Row Labels", left, right,
                                       "Grand Total", "Loan Amount"])
    wip = pd.DataFrame([
        {"Row Labels": "Post Sanction", "Cases": post},
        {"Row Labels": "Pre Sanction", "Cases": pre},
        {"Row Labels": "Grand Total", "Cases": post + pre},
    ])
    return main, wip, unmapped


def as_date(value):
    """Both schemas return YYYY-MM-DD here, but stay tolerant of dd-mm-yy."""
    if isinstance(value, dt.datetime):
        return value.date()
    if isinstance(value, dt.date):
        return value
    text = str(value).strip()
    if not text or text.lower() in ("nan", "nat", "none", "null"):
        return None
    head = text.split(" ")[0]
    formats = (("%Y-%m-%d",) if re.match(r"^\d{4}-", head)
               else ("%d-%m-%y", "%d/%m/%y", "%d-%m-%Y", "%d/%m/%Y"))
    for fmt in formats:
        try:
            return dt.datetime.strptime(head, fmt).date()
        except ValueError:
            continue
    return None


def inside(df, first, last):
    """Drop rows dated outside the range, Disbursal Date included: a lead
    disbursed in December does not belong in a November report. A blank
    disbursal is kept, since that lead simply has not disbursed yet."""
    keep = pd.Series(True, index=df.index)
    for column in DATE_COLUMNS:
        if column not in df.columns:
            continue
        when = df[column].map(as_date)
        keep &= ~(when.notna() & when.map(
            lambda d: d is not None and not (first <= d <= last)))
    return df[keep], int((~keep).sum())


def norm(value):
    return re.sub(r"[^a-z0-9]", "", str(value).lower())


def windows(first, last):
    """`last` is inclusive. 8byte stores UTC, where an IST day starts 18:30."""
    end_excl = last + dt.timedelta(days=1)
    return {
        "start_ist": f"{first} 00:00:00",
        "end_ist": f"{end_excl} 00:00:00",
        "start_utc": f"{first - dt.timedelta(days=1)} 18:30:00+00",
        "end_utc": f"{last} 18:30:00+00",
        "app_before": str(end_excl + dt.timedelta(days=1)),
    }


def read_sheet(path):
    raw = pd.read_excel(path, dtype=str).fillna("")
    out = {}
    for _, row in raw.iterrows():
        values = [v.strip() for v in row.tolist() if str(v).strip()]
        if len(values) >= 2:
            out[values[0]] = values[1:]
    return out


def pick_database(brand, databases):
    """Match a sheet brand to a Metabase database: an override first, then an
    exact name, then the longest name that still matches."""
    key = norm(brand)
    if key in BRAND_DB:
        wanted = norm(BRAND_DB[key])
        for db in databases:
            if norm(db["name"]) == wanted:
                return db
    exact = [db for db in databases if norm(db["name"]) == key]
    if exact:
        return exact[0]
    near = [db for db in databases
            if norm(db["name"]).startswith(key) or key.startswith(norm(db["name"]))]
    if not near:
        return None
    return max(near, key=lambda db: len(db["name"]))


def schema_of(db):
    tables = {t["name"] for t in (db.get("tables") or [])}
    if {"Lead", "Disbursal"} <= tables:
        return "inhouse"
    if {"users", "loans", "disbursements", "utm_tracking"} <= tables:
        return "8byte"
    return None


def selftest():
    w = windows(dt.date(2026, 11, 1), dt.date(2026, 11, 30))
    assert w["start_ist"] == "2026-11-01 00:00:00", w
    assert w["end_ist"] == "2026-12-01 00:00:00", w
    assert w["start_utc"] == "2026-10-31 18:30:00+00", w
    assert w["end_utc"] == "2026-11-30 18:30:00+00", w
    assert w["app_before"] == "2026-12-02", w

    for sql in (INHOUSE_SQL, EIGHTBYTE_SQL):
        filled = sql.format(sources="'clickpe'", **w)
        assert "{" not in filled, filled[:200]
        assert "PAN" not in filled.upper(), "PAN must not be selected"
        assert "'clickpe'" in filled

    first, last = dt.date(2026, 11, 1), dt.date(2026, 11, 30)
    sample = pd.DataFrame({
        "Applied On": ["2026-11-01", "2026-11-28", "2026-11-30", "2026-11-29"],
        "Disbursal Date": ["2026-11-02", "2026-12-01", "", "2026-10-31"],
    })
    kept, dropped = inside(sample, first, last)
    # the December disbursal and the October one both go, blanks stay
    assert dropped == 2, kept
    assert list(kept.index) == [0, 2], kept

    # waive-off rows go entirely, and the summary matches the macro's shape
    rows = pd.DataFrame({
        "Lead Stage": ["DISBURSED", "DISBURSED", "HARD_REJECT",
                       "COMPLETE_REGISTRATION", "BRE_APPROVED",
                       "WAIVE_OFF", "SOMETHING_NEW"],
        "Applied On": ["2026-11-10", "2026-11-30", "2026-11-30",
                       "2026-11-05", "2026-11-30", "2026-11-30",
                       "2026-11-30"],
        "Loan Amount": [50000, 25000, 0, 0, 0, 99999, 0],
    })
    rows, waived = drop_stages(rows)
    assert waived == 1 and len(rows) == 6, (waived, len(rows))

    main, wip, unknown = summarise(rows, first)
    assert list(main["Row Labels"]) == ["DISBURSED", "HARD REJECT", "WIP",
                                        "Grand Total"], main
    # 10 Nov is "before the last day", 30 Nov is the last day
    assert list(main.iloc[0])[1:4] == [1, 1, 2], main.iloc[0].tolist()
    assert main.iloc[0]["Loan Amount"] == 75000, "waive-off amount leaked"
    assert list(main.iloc[1])[1:4] == [0, 1, 1], main.iloc[1].tolist()
    assert list(main.iloc[2])[1:4] == [1, 1, 2], main.iloc[2].tolist()
    assert list(wip["Cases"]) == [1, 1, 2], wip
    assert unknown == {"SOMETHING_NEW": 1}, unknown

    dbs = [{"name": "Tejas"}, {"name": "Tejas React"}, {"name": "Zaylo"}]
    assert pick_database("tejas", dbs)["name"] == "Tejas React"
    assert pick_database("Zaylo", dbs)["name"] == "Zaylo"
    assert pick_database("nothing like this", dbs) is None
    print("PASS: window matches 1-30 Nov, no PAN selected, brand override works")


def login():
    if not all([BASE_URL, EMAIL, PASSWORD]):
        sys.exit("Missing Metabase details in .env")
    try:
        r = requests.post(f"{BASE_URL}/api/session",
                          json={"username": EMAIL, "password": PASSWORD},
                          timeout=60)
    except requests.exceptions.RequestException:
        sys.exit(f"Cannot reach {BASE_URL}. Check the VPN or office network.")
    if r.status_code != 200:
        sys.exit(f"Login failed: HTTP {r.status_code} {r.text[:200]}")
    s = requests.Session()
    s.headers["X-Metabase-Session"] = r.json()["id"]
    return s


def run_sql(s, db_id, sql):
    """CSV, not JSON: the JSON endpoint caps results at 2000 rows."""
    payload = {"type": "native", "database": int(db_id),
               "native": {"query": sql}}
    for attempt in (1, 2):
        try:
            r = s.post(f"{BASE_URL}/api/dataset/csv",
                       data={"query": json.dumps(payload)}, timeout=300)
        except requests.exceptions.RequestException as exc:
            if attempt == 1:
                print("      connection stalled, retrying once...")
                continue
            raise RuntimeError(f"connection {type(exc).__name__}")
        if r.status_code >= 300:
            raise RuntimeError(f"HTTP {r.status_code} {r.text[:160]}")
        return pd.read_csv(io.StringIO(r.text))
    raise RuntimeError("no response")


def save(df, path, first=None):
    """Data sheet, plus the macro's Summary sheet when a start date is given."""
    def write(target):
        with pd.ExcelWriter(target, engine="openpyxl") as writer:
            df.to_excel(writer, sheet_name="Data", index=False)
            if first is not None:
                main, wip, unmapped = summarise(df, first)
                main.to_excel(writer, sheet_name="Summary", index=False)
                wip.to_excel(writer, sheet_name="Summary", index=False,
                             startrow=len(main) + 3)
                return unmapped
        return {}

    try:
        unmapped = write(path)
    except PermissionError:
        path = path.with_name(f"{path.stem}_{dt.datetime.now():%H%M%S}.xlsx")
        unmapped = write(path)
        print(f"      (open in Excel, wrote {path.name})")
    return path, unmapped


def safe(name):
    return re.sub(r"[^\w .-]", "_", str(name)).strip() or "unnamed"


def main():
    if "--selftest" in sys.argv:
        selftest()
        return

    args = [a for a in sys.argv[1:] if not a.startswith("-")]
    if len(args) < 2:
        sys.exit("Usage: python affiliate_pull.py 2026-11-01 2026-11-30")
    first = dt.date.fromisoformat(args[0])
    last = dt.date.fromisoformat(args[1])
    if last < first:
        sys.exit("End date is before start date")
    only = next((a.split("=", 1)[1].strip().lower() for a in sys.argv
                 if a.startswith("--only=")), None)

    dates = windows(first, last)
    span = f"{first:%d-%m-%y}_{last:%d-%m-%y}"
    outdir = OUT_ROOT / span
    outdir.mkdir(parents=True, exist_ok=True)

    sheet = read_sheet(SHEET)
    if only:
        sheet = {k: v for k, v in sheet.items() if k.strip().lower() == only}
        if not sheet:
            sys.exit(f"No affiliate called {only!r} in {SHEET.name}")
    print(f"{len(sheet)} affiliate(s), {first} to {last}\ninto {outdir}\n")

    s = login()
    databases = s.get(f"{BASE_URL}/api/database?include=tables",
                      timeout=180).json()
    databases = databases.get("data", databases)

    everything, missing, unmapped_all = [], [], {}
    for affiliate, brands in sheet.items():
        print(affiliate)
        # match the affiliate as written and squashed: "digitar media" and
        # "digitarmedia" are the same partner in different CRMs
        spellings = {affiliate.strip().lower(), norm(affiliate)}
        for extra in SOURCE_ALIASES.get(norm(affiliate), []):
            spellings |= {extra.strip().lower(), norm(extra)}
        spellings = sorted(spellings)
        sources = ",".join(f"'{sp}'" for sp in spellings)

        per_affiliate = []
        for brand in brands:
            db = pick_database(brand, databases)
            if db is None:
                missing.append((affiliate, brand, "no database of that name"))
                print(f"  {brand:<18} no matching database")
                continue
            kind = schema_of(db)
            if kind is None:
                missing.append((affiliate, brand, f"{db['name']}: unknown schema"))
                print(f"  {brand:<18} {db['name']}: schema not recognised")
                continue

            sql = (INHOUSE_SQL if kind == "inhouse" else EIGHTBYTE_SQL).format(
                sources=sources, **dates)
            started = time.monotonic()
            try:
                df = run_sql(s, db["id"], sql)
            except Exception as exc:
                missing.append((affiliate, brand, str(exc)[:120]))
                print(f"  {brand:<18} FAILED {str(exc)[:60]}")
                continue
            took = time.monotonic() - started

            df = df.reindex(columns=COLUMNS)
            df, dropped = inside(df, first, last)
            df, waived = drop_stages(df)
            df.insert(0, "Brand", brand)
            df.insert(0, "Affiliate", affiliate)
            note = f"  ({dropped} out of range)" if dropped else ""
            if waived:
                note += f"  ({waived} waive-off removed)"
            print(f"  {brand:<18} {db['name']:<22} {kind:<8} "
                  f"{len(df):>6} rows {took:4.0f}s{note}")
            if df.empty:
                continue

            folder = outdir / safe(affiliate)
            folder.mkdir(parents=True, exist_ok=True)
            _, unknown = save(df, folder / f"{safe(brand)}_{span}.xlsx", first)
            for stage, n in unknown.items():
                unmapped_all[stage] = unmapped_all.get(stage, 0) + n
            per_affiliate.append(df)

        if per_affiliate:
            merged = pd.concat(per_affiliate, ignore_index=True)
            save(merged, outdir / f"{safe(affiliate)}.xlsx", first)
            everything.append(merged)
        print()

    if not everything:
        sys.exit("Nothing came back.")

    allrows = pd.concat(everything, ignore_index=True)
    out, _ = save(allrows, outdir / f"All_Affiliates_{span}.xlsx", first)
    out = out.resolve()

    if missing:
        print(f"{len(missing)} affiliate/brand pairs produced nothing:")
        for affiliate, brand, why in missing:
            print(f"  {affiliate:<16} {brand:<18} {why}")
    if unmapped_all:
        print("\nLead stages in no bucket, so left out of every Summary:")
        for stage, n in sorted(unmapped_all.items(), key=lambda kv: -kv[1]):
            print(f"  {stage:<42} {n}")
    print(f"\n{len(allrows)} rows across {len(everything)} affiliate(s)")
    print(f"-> {out}")


if __name__ == "__main__":
    main()
