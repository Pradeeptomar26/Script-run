"""Rejected / pending-employment leads from EVERY brand database.

    python stage_pull.py 2026-11-01 2026-11-30
    python stage_pull.py 2026-11-01 2026-11-30 --only=salary
    python stage_pull.py --selftest

No source filter and no lead-stage filter: every lead applied in the window
comes out, whatever its stage. Narrow it by putting a pattern back into
STAGE_PATTERNS.

Columns carried over from the affiliate report, plus Mobile Number, PAN
Number, Salary, Employment Type and Rejection Reason.

Writes one file per brand and one merged file:

    stage pull/01-11-26_30-11-26/Salary Setu_01-11-26_30-11-26.xlsx
    stage pull/01-11-26_30-11-26/All_Brands_01-11-26_30-11-26.xlsx

Needs the same .env as affiliate_pull.py, in the same folder, and
affiliate_pull.py itself must sit beside this file - the login, the pull and
the date handling are reused from it rather than copied.

This report DOES contain PAN. Keep the output off shared drives.
"""
import datetime as dt
import io
import json
import pathlib
import re
import sys
import time

import pandas as pd

try:
    from affiliate_pull import (BASE_URL, inside, login, norm, safe,
                                schema_of, windows)
except ImportError as exc:
    # a missing package inside affiliate_pull.py lands here too, so say which
    sys.exit(f"Cannot import from affiliate_pull.py: {exc}\n"
             f"Looked in {pathlib.Path(__file__).resolve().parent}\n"
             f"Either affiliate_pull.py is not in that folder, or a package it "
             f"needs is missing (pip install pandas requests python-dotenv openpyxl).")

HERE = pathlib.Path(__file__).resolve().parent
OUT_ROOT = HERE / "stage pull"

# The four stages wanted. Brands spell them differently - HARD_REJECT vs
# HARD_REJECTED, EMPLOYEMENT vs EMPLOYMENT, MANUALLY vs MANUAL - so the stage
# is stripped to letters only and matched against these patterns instead of
# compared to a fixed list. BRE_MANUALLY_REJECT needs its own pattern because
# MANUAL%REJECT% must not swallow it, and KYC_MANUALLY_REJECT is a different
# stage, so only a value STARTING with MANUAL matches the second pattern.
# Empty = no stage filter at all, every lead in the window comes out. Put a
# pattern back to narrow it, e.g. "PENDINGEMPLOY%SELFEMPLOY%" for the
# self-employed pending stage: the stage is stripped to letters first, so
# spelling and punctuation stop mattering.
STAGE_PATTERNS = []

# Databases that are not brand CRMs (same ones bulk_export.py skips).
SKIP_DB_IDS = {190, 191, 212}

COLUMNS = ["Lead No", "Mobile Number", "PAN Number", "Salary",
           "Employment Type", "Loan Amount", "Is Reloan Case", "Source",
           "Lead Stage", "Rejection Reason", "Rejection Remarks",
           "Applied On", "Disbursal Date", "Amount Disbursed", "UTM Source",
           "UTM Campaign", "UTM Medium", "Click ID"]

# Column names differ brand to brand, so the real one is looked up at runtime
# and the first match wins. Anything not found comes back blank.
CANDIDATES = {
    "mobile": ["mobile", "mobile_number", "mobileNumber", "phone",
               "phone_number", "phoneNumber", "contact_number", "contact"],
    "pan": ["pan", "pan_number", "panNumber", "pan_no", "panNo", "pancard",
            "pan_card"],
    "salary": ["salary", "monthly_salary", "monthlySalary", "net_salary",
               "monthly_income", "monthlyIncome", "income",
               "net_monthly_income"],
    "employment": ["employment type", "employment_type", "employmenttype",
                   "employmentType", "employement_type", "employment"],
    "clickid": ["clickid", "click_id", "clickId"],
    "reloan": ["is_reloan_case", "is_repeat_loan", "isRepeatLoan"],
    # rejection-specific only: a generic "description" or "comments" column
    # would fill the cell with text that has nothing to do with the rejection
    "reason": ["rejection_reason", "reject_reason", "rejectionReason",
               "reason"],
    "remarks": ["rejection_remarks", "rejection_remark", "rejectionRemarks",
                "remarks"],
    "userkey": ["userId", "user_id", "userid"],
    "loankey": ["loanId", "loan_id", "loanid"],
}

# One query per database tells us which of the above actually exist.
PROBE_SQL = """
SELECT table_name, column_name
FROM information_schema.columns
WHERE table_schema = 'public'
  AND lower(table_name) IN ('lead', 'customer', 'customers', 'users', 'loans',
                            'employment', 'employments', 'employment_details',
                            'loan_status_history');
"""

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
    {mobile} AS "Mobile Number",
    {pan} AS "PAN Number",
    {salary} AS "Salary",
    {employment} AS "Employment Type",
    LD.loan_amount AS "Loan Amount",
    {reloan} AS "Is Reloan Case",
    LD.source AS "Source",
    LD.lead_stage AS "Lead Stage",
    {reason} AS "Rejection Reason",
    {remarks} AS "Rejection Remarks",
    LD.created_at::date AS "Applied On",
    D.disbursal_date::date AS "Disbursal Date",
    CASE WHEN D.is_disbursed = TRUE THEN D.amount ELSE 0 END AS "Amount Disbursed",
    COALESCE(UT.utm_source, LD.source) AS "UTM Source",
    UT.utm_campaign AS "UTM Campaign",
    UT.utm_medium AS "UTM Medium",
    {clickid} AS "Click ID"
FROM public."Lead" AS LD
LEFT JOIN public."Disbursal" AS D
    ON D.lead_id = LD.id AND D.is_disbursed = TRUE
LEFT JOIN ut AS UT ON UT.lead_id = LD.id
{emp_join}
WHERE LD.created_at >= TIMESTAMP '{start_ist}'
  AND LD.created_at <  TIMESTAMP '{end_ist}'
  AND ({stage_where} OR {remark_where})
ORDER BY LD.created_at DESC;
"""

EIGHTBYTE_SQL = """
WITH loan_data AS (
    SELECT LN.*
    FROM public.loans AS LN
    INNER JOIN public.users AS U ON U.id = LN."userId"
    WHERE U."createdAt" >= TIMESTAMPTZ '{start_utc}'
      AND U."createdAt" <  TIMESTAMPTZ '{end_utc}'
      AND {stage_where}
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
    {mobile} AS "Mobile Number",
    {pan} AS "PAN Number",
    {salary} AS "Salary",
    {employment} AS "Employment Type",
    LN.amount AS "Loan Amount",
    {reloan} AS "Is Reloan Case",
    UT."utmSource" AS "Source",
    LN.status::text AS "Lead Stage",
    {reason} AS "Rejection Reason",
    {remarks} AS "Rejection Remarks",
    (U."createdAt" AT TIME ZONE 'Asia/Kolkata')::date AS "Applied On",
    CASE
        WHEN DS."loanId" IS NOT NULL AND LN."disbursementDate" IS NOT NULL
            THEN LN."disbursementDate"::date
        ELSE NULL
    END AS "Disbursal Date",
    CASE
        WHEN DS."loanId" IS NOT NULL AND LN."disbursementDate" IS NOT NULL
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
LEFT JOIN first_click AS UT
    ON UT."userId" = LN."userId" AND UT."brandId" = LN."brandId"
{emp_join}
{reason_join}
ORDER BY U."createdAt" ASC, LN.id;
"""


# Rejected self-employed cases, which the CRM records only as free text in
# the remarks: "self employed", "SELF-EMPLOYED", "self emp", even "self emo".
# Letters only, so spacing, hyphens and underscores stop mattering.
REMARK_PATTERNS = ["%SELFEMP%", "%SELFEMO%"]


def letters_only(expression):
    return f"REGEXP_REPLACE(UPPER({expression}::text), '[^A-Z]', '', 'g')"


def remark_where(*expressions):
    """True when any of the remark columns mentions self-employed."""
    usable = [e for e in expressions if e != "NULL::text"]
    if not usable:
        return "FALSE"
    patterns = ", ".join(f"'{p}'" for p in REMARK_PATTERNS)
    tests = [f"{letters_only(e)} LIKE ANY (ARRAY[{patterns}])" for e in usable]
    return "(" + " OR ".join(tests) + ")"


def stage_where(column):
    """Letters only, then LIKE - so HARD_REJECT and HARD_REJECTED both match."""
    if not STAGE_PATTERNS:
        # not "LIKE '%'": that would also throw away rows with a blank stage
        return "TRUE"
    stripped = letters_only(column)
    patterns = ", ".join(f"'{p}'" for p in STAGE_PATTERNS)
    return f"{stripped} LIKE ANY (ARRAY[{patterns}])"


def run_sql(s, db_id, sql):
    """CSV, not JSON: the JSON endpoint caps results at 2000 rows.

    A SQL error comes back as HTTP 202 with a JSON body, not a 4xx, so the
    status code alone would let it through as an empty result.
    """
    payload = {"type": "native", "database": int(db_id),
               "native": {"query": sql}}
    for attempt in (1, 2):
        try:
            r = s.post(f"{BASE_URL}/api/dataset/csv",
                       data={"query": json.dumps(payload)}, timeout=300)
        except Exception as exc:
            if attempt == 1:
                print("      connection stalled, retrying once...")
                continue
            raise RuntimeError(f"connection {type(exc).__name__}")
        if r.status_code >= 300:
            raise RuntimeError(f"HTTP {r.status_code} {r.text[:200]}")
        body = r.text.lstrip()
        if body.startswith("{"):
            try:
                reported = json.loads(body)
            except ValueError:
                raise RuntimeError(body[:300])
            raise RuntimeError(str(reported.get("error")
                                   or reported.get("message")
                                   or body)[:300])
        return pd.read_csv(io.StringIO(r.text))
    raise RuntimeError("no response")


def probe(s, db_id):
    """{lower table name: {lower column name: real column name}}"""
    df = run_sql(s, db_id, PROBE_SQL)
    found, real = {}, {}
    for table, column in zip(df["table_name"], df["column_name"]):
        found.setdefault(str(table).lower(), {})[str(column).lower()] = str(column)
        real[str(table).lower()] = str(table)
    # Postgres is case-sensitive once a name is quoted: the table may be
    # "Customer", so the lookup key cannot be what goes into the SQL.
    found["__tables__"] = real
    return found


def table_name(found, lower):
    return found.get("__tables__", {}).get(lower, lower)


def pick(columns, kind):
    """Real name of the first candidate column present, or None."""
    if not columns:
        return None
    for want in CANDIDATES[kind]:
        real = columns.get(want.lower())
        if real:
            return real
    return None


def column_or_null(alias, columns, kind, cast="text"):
    real = pick(columns, kind)
    if real is None:
        return f"NULL::{cast}"
    return f'{alias}."{real}"'


def every_column(*pairs, kind):
    """Every matching column across the given (alias, columns) tables.

    A brand can carry the column and leave it empty - Lead.salary exists but
    the real figure sits on the customer row - so all of them are tried.
    """
    out = []
    for alias, columns in pairs:
        if not columns:
            continue
        for want in CANDIDATES[kind]:
            real = columns.get(want.lower())
            if real:
                out.append(f'{alias}."{real}"')
    return out


def first_filled(*pairs, kind):
    """COALESCE over those columns, treating '' as empty. Text, not numeric:
    one brand storing salary as "25,000" would break a ::numeric cast, and
    pandas turns clean digits into numbers when it reads the CSV anyway."""
    found = every_column(*pairs, kind=kind)
    if not found:
        return "NULL::text"
    inner = ", ".join(f"NULLIF(TRIM({c}::text), '')" for c in found)
    return f"COALESCE({inner})" if len(found) > 1 else inner


def inhouse_spec(found):
    """Which expression fills each in-house column for this one brand."""
    lead = found.get("lead", {})
    cust_table = next((t for t in ("customer", "customers") if found.get(t)), None)
    cust = found.get(cust_table, {}) if cust_table else {}

    # Join the customer row whenever it can be reached, not only for the
    # employment type: salary and PAN often sit there too. Lead points at the
    # customer on most brands; a few hang the customer row off the lead.
    emp_join = ""
    if cust_table:
        real = table_name(found, cust_table)
        if "customer_id" in lead:
            emp_join = (f'LEFT JOIN public."{real}" AS CU '
                        f'ON CU.id = LD.customer_id')
        elif "lead_id" in cust:
            emp_join = (f'LEFT JOIN public."{real}" AS CU '
                        f'ON CU.lead_id = LD.id')
    tables = [("LD", lead)] + ([("CU", cust)] if emp_join else [])

    clickid_column = pick(lead, "clickid")
    return {
        "mobile": first_filled(*tables, kind="mobile"),
        "pan": first_filled(*tables, kind="pan"),
        "salary": first_filled(*tables, kind="salary"),
        "reason": first_filled(*tables, kind="reason"),
        "remarks": first_filled(*tables, kind="remarks"),
        "employment": first_filled(*tables, kind="employment"),
        "reloan": column_or_null("LD", lead, "reloan", "boolean"),
        "clickid": (f'COALESCE(UT.click_id::text, LD."{clickid_column}"::text)'
                    if clickid_column else "UT.click_id::text"),
        "emp_join": emp_join,
    }


def eightbyte_spec(found):
    users = found.get("users", {})
    loans = found.get("loans", {})
    emp_table = next((t for t in ("employment", "employments",
                                  "employment_details") if found.get(t)), None)
    emp = found.get(emp_table, {}) if emp_table else {}

    emp_join, emp_tables = "", []
    emp_key = pick(emp, "userkey")
    if emp_table and emp_key:
        loan_user_key = pick(loans, "userkey") or "userId"
        emp_join = (f'LEFT JOIN public."{table_name(found, emp_table)}" AS EM '
                    f'ON EM."{emp_key}" = LN."{loan_user_key}"')
        emp_tables = [("EM", emp)]

    reason_join, reason, remarks = "", "NULL::text", "NULL::text"
    hist = found.get("loan_status_history", {})
    loan_key = pick(hist, "loankey")
    hist_columns = (every_column(("H", hist), kind="reason")
                    + every_column(("H", hist), kind="remarks"))
    if hist_columns and loan_key:
        picked = ", ".join(dict.fromkeys(hist_columns))
        reason_join = (
            f'LEFT JOIN (SELECT DISTINCT ON (H."{loan_key}") '
            f'H."{loan_key}", {picked} '
            f'FROM public.loan_status_history AS H '
            f'ORDER BY H."{loan_key}", H.id DESC) AS RS '
            f'ON RS."{loan_key}" = LN.id'
        )
        reason = first_filled(("RS", hist), kind="reason")
        remarks = first_filled(("RS", hist), kind="remarks")

    return {
        "mobile": first_filled(("U", users), *emp_tables, kind="mobile"),
        "pan": first_filled(("U", users), *emp_tables, kind="pan"),
        "salary": first_filled(("U", users), *emp_tables, kind="salary"),
        "employment": first_filled(*emp_tables, kind="employment"),
        "reloan": column_or_null("LN", loans, "reloan", "boolean"),
        "reason": reason,
        "remarks": remarks,
        "emp_join": emp_join,
        "reason_join": reason_join,
    }


def build_sql(kind, found, dates):
    spec = inhouse_spec(found) if kind == "inhouse" else eightbyte_spec(found)
    template = INHOUSE_SQL if kind == "inhouse" else EIGHTBYTE_SQL
    column = "LD.lead_stage" if kind == "inhouse" else "LN.status"
    return (template.format(
        stage_where=stage_where(column),
        remark_where=remark_where(spec["reason"], spec["remarks"]),
        **spec, **dates), spec)


EXCEL_ROW_LIMIT = 1_048_575  # one row goes to the header


def save(df, path):
    """One sheet, no Summary. Too big for a sheet -> CSV, so a long run does
    not throw everything away at the last step."""
    if len(df) > EXCEL_ROW_LIMIT:
        path = path.with_suffix(".csv")
        writer = lambda target: df.to_csv(target, index=False)
        print(f"   ({len(df)} rows is past Excel's limit, writing {path.name})")
    else:
        writer = lambda target: df.to_excel(target, index=False)
    try:
        writer(path)
    except PermissionError:
        path = path.with_name(f"{path.stem}_{dt.datetime.now():%H%M%S}"
                              f"{path.suffix}")
        writer(path)
        print(f"   (open in Excel, wrote {path.name})")
    return path


def selftest():
    dates = windows(dt.date(2026, 11, 1), dt.date(2026, 11, 30))

    # a brand with everything: Lead carries the contact fields, customer the
    # employment type, and the lead links to it
    rich = {
        "lead": {"customer_id": "customer_id", "mobile": "mobile",
                 "pan": "pan", "salary": "salary", "clickid": "clickid",
                 "is_reloan_case": "is_reloan_case"},
        "customer": {"id": "id", "employment type": "employment type"},
    }
    sql, spec = build_sql("inhouse", rich, dates)
    assert "{" not in sql, sql[:300]
    assert 'CU."employment type"' in sql, spec
    assert "CU.id = LD.customer_id" in sql, spec
    assert 'LD."pan"' in sql and 'LD."salary"' in sql, spec
    import fnmatch
    # no stage filter: every lead in the window, a blank stage included
    assert stage_where("LD.lead_stage") == "TRUE", STAGE_PATTERNS
    assert "AND (TRUE OR" in sql or "AND (TRUE)" in sql, sql[-400:]
    # and narrowing it again must still work
    saved = list(STAGE_PATTERNS)
    STAGE_PATTERNS.append("PENDINGEMPLOY%SELFEMPLOY%")
    try:
        narrowed, _ = build_sql("inhouse", rich, dates)
        assert "LIKE ANY (ARRAY['PENDINGEMPLOY%SELFEMPLOY%'])" in narrowed
        def matches(value):
            letters = "".join(c for c in value.upper() if c.isalpha())
            return any(fnmatch.fnmatchcase(letters, pat.replace("%", "*"))
                       for pat in STAGE_PATTERNS)
        assert matches("PENDING_EMPLOYMENT_WITH_SELF_EMPLOYED")
        assert not matches("HARD_REJECTED")
    finally:
        STAGE_PATTERNS[:] = saved

    # the real remarks text, exactly as the CRM holds it
    def remark_hit(value):
        letters = "".join(c for c in value.upper() if c.isalpha())
        return any(fnmatch.fnmatchcase(letters, p.replace("%", "*"))
                   for p in REMARK_PATTERNS)
    for remark in ("Customer is SELF_EMPLOYED",
                   "Hard reject - manually - self employed",
                   "Hard reject - manually - self emp",
                   "Hard reject - manually - SELF-EMPLOYED",
                   "Hard reject - manually  - self emo/ sal not found",
                   "Income Below Threshold  - self emp",
                   "Other: Self employed",
                   "Other - self employed",
                   "Other  - Champions Gym-- Self Employee.",
                   "SELF_EMPLOYED is not allowed. Allowed: SALARIED."):
        assert remark_hit(remark), remark
    for remark in ("Salaried - income below threshold", "Bureau score low",
                   "Employer not in approved list", ""):
        assert not remark_hit(remark), remark

    # the table is "Customer" in the database but keyed lowercase here, and
    # quoted SQL is case-sensitive, so the real spelling must survive
    cased = {
        "lead": {"customer_id": "customer_id"},
        "customer": {"id": "id", "employment_type": "Employment_Type"},
        "__tables__": {"lead": "Lead", "customer": "Customer"},
    }
    sql, spec = build_sql("inhouse", cased, dates)
    assert 'public."Customer" AS CU' in sql, spec["emp_join"]
    assert 'CU."Employment_Type"' in sql, spec["employment"]

    cased8 = {"users": {}, "loans": {"userid": "userId"},
              "employment": {"employmenttype": "employmenttype",
                             "userid": "userId"},
              "__tables__": {"employment": "Employment"}}
    sql, spec = build_sql("8byte", cased8, dates)
    assert 'public."Employment" AS EM' in sql, spec["emp_join"]

    # both tables carry salary and a remarks column: try both, in order
    both = {
        "lead": {"customer_id": "customer_id", "salary": "salary",
                 "rejection_remarks": "rejection_remarks"},
        "customer": {"id": "id", "salary": "salary",
                     "rejection_reason": "rejection_reason"},
    }
    sql, spec = build_sql("inhouse", both, dates)
    assert spec["salary"].startswith("COALESCE("), spec["salary"]
    assert 'LD."salary"' in spec["salary"] and 'CU."salary"' in spec["salary"]
    # Lead is tried before the customer row, whichever column name it uses
    # reason and remarks are now separate columns, each with its own names
    assert spec["reason"] == 'NULLIF(TRIM(CU."rejection_reason"::text), \'\')', spec["reason"]
    assert spec["remarks"] == 'NULLIF(TRIM(LD."rejection_remarks"::text), \'\')', spec["remarks"]

    # a bare brand: no customer table, no pan, no clickid - blanks, not a crash
    sql, spec = build_sql("inhouse", {"lead": {"mobile": "mobile"}}, dates)
    assert "{" not in sql, sql[:300]
    assert spec["emp_join"] == "", spec
    assert spec["pan"] == "NULL::text", spec
    assert spec["clickid"] == "UT.click_id::text", spec

    eight = {
        "users": {"pan": "pan", "mobile": "mobile",
                  "monthlyincome": "monthlyIncome"},
        "loans": {"userid": "userId", "is_repeat_loan": "is_repeat_loan"},
        "employment": {"employmenttype": "employmenttype", "userid": "userId"},
        "loan_status_history": {"loanid": "loanId", "reason": "reason",
                                "remarks": "remarks"},
    }
    sql, spec = build_sql("8byte", eight, dates)
    assert "{" not in sql, sql[:300]
    assert 'EM."employmenttype"' in sql, spec
    assert 'EM."userId" = LN."userId"' in sql, spec
    assert 'U."monthlyIncome"' in sql, spec
    assert 'RS."reason"' in sql and 'RS."remarks"' in sql, spec
    assert 'H."reason", H."remarks"' in sql, spec

    # no Employment table at all -> blank column, no join
    sql, spec = build_sql("8byte", {"users": {}, "loans": {}}, dates)
    assert "{" not in sql and spec["emp_join"] == "", spec
    assert spec["employment"] == "NULL::text", spec

    # a December application must not survive a November pull
    for kind, fixture in (("inhouse", rich),
                          ("8byte", {"users": {}, "loans": {}})):
        built, _ = build_sql(kind, fixture, dates)
        assert built.count('AS "Disbursal Date"') == 1, kind
        assert built.count('AS "Amount Disbursed"') == 1, kind
        assert built.count("(") == built.count(")"), kind

    sample = pd.DataFrame({"Applied On": ["2026-11-30", "2026-12-01"]})
    kept, dropped = inside(sample, dt.date(2026, 11, 1), dt.date(2026, 11, 30))
    assert dropped == 1 and list(kept.index) == [0], kept

    assert not any(re.search(r"\b(insert|update|delete|drop|alter|truncate)\b",
                             q, re.I)
                   for q in (PROBE_SQL, INHOUSE_SQL, EIGHTBYTE_SQL)), "read-only"
    print("PASS: columns detected per brand, no stage filter, "
          "narrowing still works, read-only SQL")


def main():
    if "--selftest" in sys.argv:
        selftest()
        return

    args = [a for a in sys.argv[1:] if not a.startswith("-")]
    if len(args) < 2:
        sys.exit("Usage: python stage_pull.py 2026-11-01 2026-11-30")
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

    s = login()
    databases = s.get(f"{BASE_URL}/api/database?include=tables",
                      timeout=180).json()
    databases = databases.get("data", databases)
    if only:
        databases = [db for db in databases if only in norm(db["name"])]
        if not databases:
            sys.exit(f"No database name contains {only!r}")

    print(f"{len(databases)} database(s), {first} to {last}, all sources")
    print(f"into {outdir}\n")

    everything, problems, blank_employment = [], [], []
    for db in sorted(databases, key=lambda d: str(d["name"]).lower()):
        name = db["name"]
        if db.get("id") in SKIP_DB_IDS:
            print(f"{name:<26} skipped (not a brand CRM)")
            continue
        kind = schema_of(db)
        if kind is None:
            # say which tables it does have, or a silent skip looks like a bug
            tables = sorted(t["name"] for t in (db.get("tables") or []))[:6]
            print(f"{name:<26} schema not recognised; tables: "
                  f"{', '.join(tables) or 'none reported'}")
            continue

        started = time.monotonic()
        try:
            found = probe(s, db["id"])
            sql, spec = build_sql(kind, found, dates)
            df = run_sql(s, db["id"], sql)
            # Metabase answers a SQL error with HTTP 202 and the message as
            # the body, which read_csv turns into a header and zero rows. So
            # a missing "Lead No" means the message is sitting in the columns.
            if "Lead No" not in df.columns:
                raise RuntimeError("; ".join(str(c) for c in df.columns)[:300])
        except Exception as exc:
            problems.append((name, str(exc)[:140]))
            print(f"{name:<26} FAILED {str(exc)[:70]}")
            continue
        took = time.monotonic() - started

        df = df.reindex(columns=COLUMNS)
        df, dropped = inside(df, first, last)
        df.insert(0, "Brand", name)
        if spec["employment"] == "NULL::text":
            blank_employment.append(name)
        note = f"  ({dropped} out of range)" if dropped else ""
        print(f"{name:<26} {kind:<8} {len(df):>6} rows {took:4.0f}s{note}")
        if df.empty:
            continue

        save(df, outdir / f"{safe(name)}_{span}.xlsx")
        everything.append(df)

    if not everything:
        print("\nNo rows anywhere. The lines above say why for each database: "
              "a row count of 0 means the query ran and matched nothing, "
              "'schema not recognised' means it was never queried.")
        sys.exit(1)

    allrows = pd.concat(everything, ignore_index=True)
    out = save(allrows, outdir / f"All_Brands_{span}.xlsx").resolve()

    print("\nLead Stage values that actually came back:")
    tally = allrows["Lead Stage"].fillna("(BLANK)").value_counts()
    for stage, n in tally.head(25).items():
        print(f"  {str(stage)[:44]:<44} {n}")
    if len(tally) > 25:
        print(f"  ... and {len(tally) - 25} more stages")

    if blank_employment:
        print(f"\nNo employment column found, so Employment Type is blank for "
              f"{len(blank_employment)}: {', '.join(blank_employment[:12])}"
              + (" ..." if len(blank_employment) > 12 else ""))
    if problems:
        print(f"\n{len(problems)} database(s) failed:")
        for name, why in problems:
            print(f"  {name:<26} {why}")

    print(f"\n{len(allrows)} rows across {len(everything)} brand(s)")
    print(f"-> {out}")


if __name__ == "__main__":
    main()
