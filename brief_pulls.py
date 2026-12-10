"""The six data pulls from the analysis brief, one script.

    python brief_pulls.py --pull=1
    python brief_pulls.py --pull=2 2026-11-01 2026-11-30
    python brief_pulls.py --pull=1 --only=ayushman
    python brief_pulls.py --selftest

The brief says to send pull 1 first, on its own, so each pull writes its own
workbook: the data sheet, and a sheet with the SQL that produced it.

    brief pulls/Pull1_open_age.xlsx
    brief pulls/Pull2_source_outcome_01-11-26_30-11-26.xlsx

Pulls 2, 3, 5 and 6 always take a date range, defaulting to November. Pulls
1 and 4 ask about a pool rather than a period, so they cover everything open
unless dates are given; give them dates to compare two months:

    python brief_pulls.py --pull=1 2026-11-01 2026-11-30
    python brief_pulls.py --pull=1 2026-12-01 2026-12-06

Column names are the real ones from the inventory, not the older export the
brief's sample SQL was written from:

                    in-house (49 brands)      8byte (26 brands)
    application     Lead.created_at           loans."createdAt"
    status change   Lead.updated_at           loans."updatedAt"
    status          Lead.lead_stage           loans.status
    mobile          Lead.mobile               users."phoneNumber"
    source          Lead.source               loans.source
    who rejected    Lead.rejected_by          user_rejections."rejectedBy"
    remark          Lead.rejection_remarks    user_rejections.reason
    lender          Lead.nbfc                 brand_details."lenderName"
    amount          Lead.loan_amount          loans.amount

Needs affiliate_pull.py, stage_pull.py and status_extract.py beside this file.
"""
import datetime as dt
import pathlib
import sys
import time

import pandas as pd

try:
    from affiliate_pull import BASE_URL, login, norm, schema_of, windows
    from stage_pull import run_sql
    from status_extract import GROUP_A, GROUP_B, counts_as, group_of, key
except ImportError as exc:
    sys.exit(f"Cannot import: {exc}\nKeep affiliate_pull.py, stage_pull.py and "
             f"status_extract.py in {pathlib.Path(__file__).resolve().parent}")

OUT_ROOT = pathlib.Path(__file__).resolve().parent / "brief pulls"

# An application is open when it is neither disbursed nor rejected in either
# vocabulary. Taking both at once means a brand's group need not be known
# before the query runs.
CLOSED = sorted({key(s) for lists in (GROUP_A, GROUP_B)
                 for bucket in ("disbursed", "rejected")
                 for s in lists[bucket]})

APPROVED_UNFUNDED = ["BRE_APPROVED", "APPROVED", "SANCTION_COMPLETED",
                     "MANDATE_REGISTERED", "AWAITING_DISBURSEMENT",
                     "DISBURSAL_INI", "DISBURSAL_FAILED"]

# Pull 5 is the engine's own rejections, not a person's.
SYSTEM_REJECTS = ["HARD_REJECT", "BRE_REJECT", "SOFT_REJECT", "HARD_REJECTED",
                  "BRE_REJECTED", "SOFT_REJECTED", "REJECT_AADHAR_KYC",
                  "HARD_REJECT_ARCHIVE"]

ALL_REJECTS = sorted({key(s) for lists in (GROUP_A, GROUP_B)
                      for s in lists["rejected"]})

DISBURSED = sorted({key(s) for lists in (GROUP_A, GROUP_B)
                    for s in lists["disbursed"]})


def quoted(values):
    return ", ".join(f"'{key(v)}'" for v in values)


def normalised(column):
    """Compare statuses on letters, digits and underscores only - one brand
    stores SANCTION)_COMPLETED, which is the same status."""
    return f"REGEXP_REPLACE(UPPER({column}::text), '[^A-Z0-9_]', '', 'g')"


def age_bucket(hours):
    """The brief's buckets, used by every pull so they stay comparable."""
    return f"""CASE
        WHEN {hours} <   1 THEN '<1h'
        WHEN {hours} <   6 THEN '1-6h'
        WHEN {hours} <  24 THEN '6-24h'
        WHEN {hours} <  72 THEN '1-3d'
        WHEN {hours} < 168 THEN '3-7d'
        WHEN {hours} < 336 THEN '7-14d'
        ELSE '14d+' END"""


# Measured from {asof}, which is the end of the window when one is given.
# Against NOW() a November lead is always "14d+" and a December one never is,
# so the buckets would only restate the date range and the two months could
# not be read side by side.
HOURS_IN = "EXTRACT(EPOCH FROM ({asof} - LD.created_at)) / 3600"
HOURS_IN_CHANGE = "EXTRACT(EPOCH FROM ({asof} - LD.updated_at)) / 3600"
HOURS_8B = 'EXTRACT(EPOCH FROM ({asof} - LN."createdAt")) / 3600'
HOURS_8B_CHANGE = 'EXTRACT(EPOCH FROM ({asof} - LN."updatedAt")) / 3600'

# ---------------------------------------------------------------- pull 1

PULL1_IN = f"""
SELECT
    TRIM(LD.lead_stage::text) AS status,
    {age_bucket(HOURS_IN)} AS age_bucket,
    {age_bucket(HOURS_IN_CHANGE)} AS since_last_change,
    COUNT(*) AS applications,
    COUNT(DISTINCT LD.mobile) AS people
FROM public."Lead" AS LD
WHERE {normalised("LD.lead_stage")} NOT IN ({{closed}})
  AND NULLIF(TRIM(LD.lead_stage::text), '') IS NOT NULL
  {{window}}
GROUP BY 1, 2, 3;
"""

PULL1_8B = f"""
SELECT
    TRIM(LN.status::text) AS status,
    {age_bucket(HOURS_8B)} AS age_bucket,
    {age_bucket(HOURS_8B_CHANGE)} AS since_last_change,
    COUNT(*) AS applications,
    COUNT(DISTINCT U."phoneNumber") AS people
FROM public.loans AS LN
INNER JOIN public.users AS U ON U.id = LN."userId"
WHERE {normalised("LN.status")} NOT IN ({{closed}})
  AND NULLIF(TRIM(LN.status::text), '') IS NOT NULL
  {{window}}
GROUP BY 1, 2, 3;
"""

# ---------------------------------------------------------------- pull 2

PULL2_IN = """
SELECT
    COALESCE(NULLIF(TRIM(LD.source::text), ''), '(no source)') AS source,
    TRIM(LD.lead_stage::text) AS status,
    COUNT(*) AS applications,
    COUNT(DISTINCT LD.mobile) AS people
FROM public."Lead" AS LD
WHERE LD.created_at >= TIMESTAMP '{start_ist}'
  AND LD.created_at <  TIMESTAMP '{end_ist}'
  AND NULLIF(TRIM(LD.lead_stage::text), '') IS NOT NULL
GROUP BY 1, 2;
"""

PULL2_8B = """
SELECT
    COALESCE(NULLIF(TRIM(LN.source::text), ''), '(no source)') AS source,
    TRIM(LN.status::text) AS status,
    COUNT(*) AS applications,
    COUNT(DISTINCT U."phoneNumber") AS people
FROM public.loans AS LN
INNER JOIN public.users AS U ON U.id = LN."userId"
WHERE LN."createdAt" >= TIMESTAMPTZ '{start_utc}'
  AND LN."createdAt" <  TIMESTAMPTZ '{end_utc}'
  AND NULLIF(TRIM(LN.status::text), '') IS NOT NULL
GROUP BY 1, 2;
"""

# ---------------------------------------------------------------- pull 3

PULL3_IN = """
SELECT
    TRIM(LD.lead_stage::text) AS status,
    COALESCE(LD.rejected_by::text, '(not recorded)') AS rejected_by,
    COALESCE(NULLIF(TRIM(LD.rejection_remarks::text), ''), '(blank)')
        AS remark,
    COUNT(*) AS applications,
    COUNT(DISTINCT LD.mobile) AS people,
    ROUND(AVG(EXTRACT(EPOCH FROM (LD.updated_at - LD.created_at)) / 60)
          ::numeric, 1) AS avg_minutes_to_reject
FROM public."Lead" AS LD
WHERE LD.created_at >= TIMESTAMP '{start_ist}'
  AND LD.created_at <  TIMESTAMP '{end_ist}'
  AND {rejects}
GROUP BY 1, 2, 3;
"""

# user_rejections carries both who and why on this side; loan_status_history
# has no reason column at all, so it is not used here.
PULL3_8B = """
SELECT
    TRIM(LN.status::text) AS status,
    COALESCE(R."rejectedBy"::text, '(not recorded)') AS rejected_by,
    COALESCE(NULLIF(TRIM(R.reason::text), ''), '(blank)') AS remark,
    COUNT(*) AS applications,
    COUNT(DISTINCT U."phoneNumber") AS people,
    ROUND(AVG(EXTRACT(EPOCH FROM (R."createdAt" - LN."createdAt")) / 60)
          ::numeric, 1) AS avg_minutes_to_reject
FROM public.loans AS LN
INNER JOIN public.users AS U ON U.id = LN."userId"
LEFT JOIN LATERAL (
    SELECT X."rejectedBy", X.reason, X."createdAt"
    FROM public.user_rejections AS X
    WHERE X."userId" = LN."userId"
    ORDER BY X."createdAt" DESC
    LIMIT 1
) AS R ON TRUE
WHERE LN."createdAt" >= TIMESTAMPTZ '{start_utc}'
  AND LN."createdAt" <  TIMESTAMPTZ '{end_utc}'
  AND {rejects}
GROUP BY 1, 2, 3;
"""

# ---------------------------------------------------------------- pull 4

PULL4_IN = f"""
SELECT
    LD.lead_no::text AS application,
    COALESCE(NULLIF(TRIM(LD.nbfc::text), ''), '(no lender)') AS lender,
    TRIM(LD.lead_stage::text) AS status,
    LD.loan_amount AS approved_amount,
    ROUND(({HOURS_IN_CHANGE})::numeric, 1) AS hours_since_last_change,
    {age_bucket(HOURS_IN_CHANGE)} AS age_bucket
FROM public."Lead" AS LD
WHERE {normalised("LD.lead_stage")} IN ({{approved}})
  {{window}};
"""

PULL4_8B = f"""
SELECT
    U."formattedUserId"::text AS application,
    COALESCE(NULLIF(TRIM(B."lenderName"::text), ''), '(no lender)') AS lender,
    TRIM(LN.status::text) AS status,
    LN.amount AS approved_amount,
    ROUND(({HOURS_8B_CHANGE})::numeric, 1) AS hours_since_last_change,
    {age_bucket(HOURS_8B_CHANGE)} AS age_bucket
FROM public.loans AS LN
INNER JOIN public.users AS U ON U.id = LN."userId"
LEFT JOIN public.brand_details AS B ON B."brandId" = LN."brandId"
WHERE {normalised("LN.status")} IN ({{approved}})
  {{window}};
"""

# ---------------------------------------------------------------- pull 5

PULL5_IN = """
SELECT
    COALESCE(NULLIF(TRIM(LD.source::text), ''), '(no source)') AS source,
    TRIM(LD.lead_stage::text) AS status,
    COALESCE(NULLIF(TRIM(LD.rejection_remarks::text), ''), '(blank)')
        AS remark,
    COUNT(*) AS applications
FROM public."Lead" AS LD
WHERE LD.created_at >= TIMESTAMP '{start_ist}'
  AND LD.created_at <  TIMESTAMP '{end_ist}'
  AND {system}
GROUP BY 1, 2, 3;
"""

PULL5_8B = """
SELECT
    COALESCE(NULLIF(TRIM(LN.source::text), ''), '(no source)') AS source,
    TRIM(LN.status::text) AS status,
    COALESCE(NULLIF(TRIM(R.reason::text), ''), '(blank)') AS remark,
    COUNT(*) AS applications
FROM public.loans AS LN
LEFT JOIN LATERAL (
    SELECT X.reason FROM public.user_rejections AS X
    WHERE X."userId" = LN."userId"
    ORDER BY X."createdAt" DESC LIMIT 1
) AS R ON TRUE
WHERE LN."createdAt" >= TIMESTAMPTZ '{start_utc}'
  AND LN."createdAt" <  TIMESTAMPTZ '{end_utc}'
  AND {system}
GROUP BY 1, 2, 3;
"""

# ---------------------------------------------------------------- pull 6

# One row per person per brand, not per application: the question is how many
# brands a person applied to, so each brand returns an already-unique list.
PULL6_IN = """
SELECT
    RIGHT(REGEXP_REPLACE(LD.mobile::text, '\\D', '', 'g'), 10) AS mobile,
    MAX(CASE WHEN {disbursed} THEN 1 ELSE 0 END) AS disbursed
FROM public."Lead" AS LD
WHERE LD.created_at >= TIMESTAMP '{start_ist}'
  AND LD.created_at <  TIMESTAMP '{end_ist}'
  AND LENGTH(REGEXP_REPLACE(LD.mobile::text, '\\D', '', 'g')) >= 10
GROUP BY 1;
"""

PULL6_8B = """
SELECT
    RIGHT(REGEXP_REPLACE(U."phoneNumber"::text, '\\D', '', 'g'), 10) AS mobile,
    MAX(CASE WHEN {disbursed} THEN 1 ELSE 0 END) AS disbursed
FROM public.loans AS LN
INNER JOIN public.users AS U ON U.id = LN."userId"
WHERE LN."createdAt" >= TIMESTAMPTZ '{start_utc}'
  AND LN."createdAt" <  TIMESTAMPTZ '{end_utc}'
  AND LENGTH(REGEXP_REPLACE(U."phoneNumber"::text, '\\D', '', 'g')) >= 10
GROUP BY 1;
"""

# Pull 1 again, but one row for the whole brand. A distinct count inside a
# brand-status-bucket row is almost always the row's own count, so it cannot
# answer "applications or people"; only a count across the brand can.
PEOPLE_IN = """
SELECT
    COUNT(*) AS applications,
    COUNT(DISTINCT LD.mobile) AS people
FROM public."Lead" AS LD
WHERE {closed_test} NOT IN ({closed})
  AND NULLIF(TRIM(LD.lead_stage::text), '') IS NOT NULL
  {window};
"""

PEOPLE_8B = """
SELECT
    COUNT(*) AS applications,
    COUNT(DISTINCT U."phoneNumber") AS people
FROM public.loans AS LN
INNER JOIN public.users AS U ON U.id = LN."userId"
WHERE {closed_test} NOT IN ({closed})
  AND NULLIF(TRIM(LN.status::text), '') IS NOT NULL
  {window};
"""


def people_sql(kind, window):
    status = "LD.lead_stage" if kind == "inhouse" else "LN.status"
    template = PEOPLE_IN if kind == "inhouse" else PEOPLE_8B
    return template.format(closed_test=normalised(status),
                           closed=quoted(CLOSED),
                           window=window_clause(kind, window))


# ---------------------------------------------------------------- pull 7

# The open pool's people, counted across brands. Counting distinct mobiles
# inside one brand gives 1.00 applications per person everywhere and says
# nothing; the same number seen at several brands is the real question.
PULL7_IN = """
SELECT DISTINCT
    RIGHT(REGEXP_REPLACE(LD.mobile::text, '\\D', '', 'g'), 10) AS mobile
FROM public."Lead" AS LD
WHERE {closed_test} NOT IN ({closed})
  AND NULLIF(TRIM(LD.lead_stage::text), '') IS NOT NULL
  AND LENGTH(REGEXP_REPLACE(LD.mobile::text, '\\D', '', 'g')) >= 10
  {window};
"""

PULL7_8B = """
SELECT DISTINCT
    RIGHT(REGEXP_REPLACE(U."phoneNumber"::text, '\\D', '', 'g'), 10) AS mobile
FROM public.loans AS LN
INNER JOIN public.users AS U ON U.id = LN."userId"
WHERE {closed_test} NOT IN ({closed})
  AND NULLIF(TRIM(LN.status::text), '') IS NOT NULL
  AND LENGTH(REGEXP_REPLACE(U."phoneNumber"::text, '\\D', '', 'g')) >= 10
  {window};
"""


# ---------------------------------------------------------------- pull 8

# Where a lead sat on each day of the window. In-house keeps no stage
# history, only the current stage and when it last moved, so its grid is
# exact from the day a lead stopped moving onwards and blank before that.
# 8byte keeps loan_status_history, so its grid is exact throughout.
PULL8_IN = """
SELECT
    LD.lead_no::text AS lead,
    RIGHT(REGEXP_REPLACE(LD.mobile::text, '\\D', '', 'g'), 10) AS mobile,
    LD.source AS source,
    TRIM(LD.lead_stage::text) AS status,
    LD.created_at AS created_at,
    LD.updated_at AS changed_at,
    LD.is_hold AS on_hold,
    COALESCE(
        NULLIF(TRIM(F.followup_status::text), ''),
        NULLIF(TRIM(LD.remarks::text), ''),
        NULLIF(TRIM(LD.bre_approval_remark::text), ''),
        NULLIF(TRIM(LD.kyc_approval_remark::text), '')
    ) AS reason,
    NULLIF(TRIM(F.remarks::text), '') AS followup_remark
FROM public."Lead" AS LD
LEFT JOIN LATERAL (
    SELECT X.followup_status, X.remarks
    FROM public."Lead_Followup" AS X
    WHERE X.lead_id = LD.id
    ORDER BY X.id DESC
    LIMIT 1
) AS F ON TRUE
WHERE LD.created_at >= TIMESTAMP '{start_ist}'
  AND LD.created_at <  TIMESTAMP '{end_ist}'
  AND NULLIF(TRIM(LD.lead_stage::text), '') IS NOT NULL

UNION ALL

-- Every assignment records the stage the lead was at when it was handed to
-- someone, so these are real points on the timeline rather than guesses.
SELECT
    LD.lead_no::text,
    RIGHT(REGEXP_REPLACE(LD.mobile::text, '\\D', '', 'g'), 10),
    LD.source,
    TRIM(A.assigned_stage::text),
    LD.created_at,
    A.assigned_at,
    NULL::boolean,
    NULL::text,
    NULL::text
FROM public."Lead" AS LD
INNER JOIN public."lead_Assign" AS A ON A.lead_id = LD.id
WHERE LD.created_at >= TIMESTAMP '{start_ist}'
  AND LD.created_at <  TIMESTAMP '{end_ist}'
  AND A.assigned_at IS NOT NULL
  AND NULLIF(TRIM(A.assigned_stage::text), '') IS NOT NULL;
"""

PULL8_8B = """
SELECT
    U."formattedUserId"::text AS lead,
    RIGHT(REGEXP_REPLACE(U."phoneNumber"::text, '\\D', '', 'g'), 10) AS mobile,
    LN.source AS source,
    TRIM(COALESCE(H.status, LN.status)::text) AS status,
    LN."createdAt" AS created_at,
    COALESCE(H."createdAt", LN."createdAt") AS changed_at,
    NULL::boolean AS on_hold,
    COALESCE(NULLIF(TRIM(H."dispositionCode"::text), ''),
             NULLIF(TRIM(H."followUpTag"::text), '')) AS reason,
    NULLIF(TRIM(H.message::text), '') AS followup_remark
FROM public.loans AS LN
INNER JOIN public.users AS U ON U.id = LN."userId"
LEFT JOIN public.loan_status_history AS H ON H."loanId" = LN.id
WHERE LN."createdAt" >= TIMESTAMPTZ '{start_utc}'
  AND LN."createdAt" <  TIMESTAMPTZ '{end_utc}';
"""


QUERIES = {1: (PULL1_IN, PULL1_8B), 2: (PULL2_IN, PULL2_8B),
           3: (PULL3_IN, PULL3_8B), 4: (PULL4_IN, PULL4_8B),
           5: (PULL5_IN, PULL5_8B), 6: (PULL6_IN, PULL6_8B),
           7: (PULL7_IN, PULL7_8B), 8: (PULL8_IN, PULL8_8B)}


def window_clause(kind, dates):
    """Pulls 1 and 4 ask about a pool, not a period, so their window is
    optional: empty keeps the whole pool, dates narrow it to applications
    created inside them."""
    if not dates:
        return ""
    if kind == "inhouse":
        return (f"AND LD.created_at >= TIMESTAMP '{dates['start_ist']}'\n"
                f"  AND LD.created_at <  TIMESTAMP '{dates['end_ist']}'")
    return (f"AND LN.\"createdAt\" >= TIMESTAMPTZ '{dates['start_utc']}'\n"
            f"  AND LN.\"createdAt\" <  TIMESTAMPTZ '{dates['end_utc']}'")


def as_of(kind, dates):
    """The moment ages are measured from: the end of the window, or now."""
    if not dates:
        return "NOW()"
    if kind == "inhouse":
        return f"TIMESTAMP '{dates['end_ist']}'"
    return f"TIMESTAMPTZ '{dates['end_utc']}'"


def sql_for(pull, kind, dates, window=None, age_from=None):
    inhouse = kind == "inhouse"
    status = "LD.lead_stage" if inhouse else "LN.status"
    template = QUERIES[pull][0 if inhouse else 1]
    return template.format(
        asof=as_of(kind, age_from),
        closed_test=normalised(status),
        window=window_clause(kind, window),
        closed=quoted(CLOSED),
        approved=quoted(APPROVED_UNFUNDED),
        rejects=f"{normalised(status)} IN ({quoted(ALL_REJECTS)})",
        system=f"{normalised(status)} IN ({quoted(SYSTEM_REJECTS)})",
        disbursed=f"{normalised(status)} IN ({quoted(DISBURSED)})",
        **dates)


def group_name(statuses):
    """group_of returns (group, why); an older status_extract returned just
    the group. Indexing [0] on a bare string yields its first letter, which
    is how every pull 3 row came out as "u" for unknown."""
    answer = group_of(statuses)
    return answer[0] if isinstance(answer, tuple) else answer


def brand_count_bucket(n):
    """The brief's groups: 1, 2 to 3, 4 to 7, 8 or more."""
    if n <= 1:
        return "1 brand"
    if n <= 3:
        return "2 to 3 brands"
    if n <= 7:
        return "4 to 7 brands"
    return "8 or more brands"


BUCKET_ORDER = ["<1h", "1-6h", "6-24h", "1-3d", "3-7d", "7-14d", "14d+"]

BRAND_COUNT_ORDER = ["1 brand", "2 to 3 brands", "4 to 7 brands",
                     "8 or more brands"]


def pivot_by_age(raw, rows):
    """Applications by age bucket, buckets in the brief's order and every
    bucket present even when empty, so two brands can be read side by side."""
    wide = raw.pivot_table(index=rows, columns="age_bucket",
                           values="applications", aggfunc="sum", fill_value=0)
    for bucket in BUCKET_ORDER:
        if bucket not in wide.columns:
            wide[bucket] = 0
    wide = wide[BUCKET_ORDER]
    wide["Total"] = wide.sum(axis=1)
    return wide.sort_values("Total", ascending=False).reset_index()


def outcome_table(frame, group):
    """Pull 2: source, status counts for one brand become disbursed, rejected
    and open per source."""
    frame = frame.copy()
    frame["Counts as"] = [counts_as(s, group) for s in frame["status"]]
    wide = frame.pivot_table(index="source", columns="Counts as",
                             values="applications", aggfunc="sum",
                             fill_value=0)
    for column in ("Disbursed", "Rejected", "Open"):
        if column not in wide.columns:
            wide[column] = 0
    wide = wide.reset_index()
    totals = frame.groupby("source")[["applications", "people"]].sum()
    wide["Applications"] = totals["applications"].reindex(wide["source"]).values
    wide["Distinct mobile numbers"] = (totals["people"]
                                       .reindex(wide["source"]).values)
    keep = ["source", "Applications", "Distinct mobile numbers",
            "Disbursed", "Rejected", "Open"]
    extra = [c for c in wide.columns if c not in keep]
    return wide[keep + extra].rename(columns={"source": "Source"})


def people_table(raw):
    """Pull 6: one row per person, how many brands, and whether any of them
    disbursed."""
    people = (raw.groupby("mobile")
              .agg(brands=("Brand", "nunique"), disbursed=("disbursed", "max"))
              .reset_index())
    people["Group"] = [brand_count_bucket(n) for n in people["brands"]]
    summary = (people.groupby("Group")
               .agg(People=("mobile", "count"),
                    Disbursed=("disbursed", "sum")).reset_index())
    summary = summary.rename(
        columns={"Disbursed": "People with at least one disbursal"})
    summary["Share with a disbursal"] = (
        summary["People with at least one disbursal"] / summary["People"])
    summary["o"] = summary["Group"].map(
        {g: i for i, g in enumerate(BRAND_COUNT_ORDER)})
    return people, summary.sort_values("o").drop(columns="o")


def people_across(raw):
    """Pull 7: the open pool as people rather than applications. One row per
    brand with how many of its open people are open at other brands too, and
    a rollup of how many brands one person is waiting at."""
    seen = raw.groupby("mobile")["Brand"].nunique()
    raw = raw.assign(brands=raw["mobile"].map(seen))
    by_brand = (raw.groupby("Brand")
                .agg(People=("mobile", "nunique"),
                     Also_elsewhere=("brands", lambda s: int((s > 1).sum())))
                .rename(columns={"Also_elsewhere":
                                 "Also open at another brand"}))
    by_brand["Share also elsewhere %"] = (
        by_brand["Also open at another brand"]
        / by_brand["People"] * 100).round(1)

    rollup = seen.map(brand_count_bucket).value_counts().rename("People")
    rollup = rollup.reindex(BRAND_COUNT_ORDER).dropna().astype(int)
    rollup = rollup.rename_axis("Open at how many brands").reset_index()
    rollup["Share of people %"] = (
        rollup["People"] / rollup["People"].sum() * 100).round(1)
    return (by_brand.sort_values("People", ascending=False).reset_index(),
            rollup)


NOT_YET = "(not yet applied)"
MOVING = "(moving, stage not recorded)"


def daywise(raw, first, last):
    """One row per lead, one column per day, holding the stage that lead was
    in at the end of that day.

    In-house gives one row per lead with the date it last moved; 8byte gives
    one row per history entry. Both are handled the same way: the stage on a
    day is the newest entry dated on or before that day.
    """
    raw = raw.copy()
    for column in ("created_at", "changed_at"):
        raw[column] = pd.to_datetime(raw[column], errors="coerce", utc=True)
    raw = raw.dropna(subset=["created_at"]).sort_values("changed_at")
    keys = ["Brand", "lead"]

    days = pd.date_range(first, last, freq="D")
    facts = raw.groupby(keys, sort=False).agg(
        **{"Brand group": ("Brand group", "first"),
           "Mobile": ("mobile", "first"),
           "Source": ("source", "first"),
           "created_at": ("created_at", "min"),
           "changed_at": ("changed_at", "max"),
           "On hold": ("on_hold", "last"),
           "Reason": ("reason", "last"),
           "Remark": ("followup_remark", "last")})

    grid = pd.DataFrame(index=facts.index)
    for day in days:
        edge = day.tz_localize("UTC") + pd.Timedelta(days=1)
        upto = raw[raw["changed_at"] <= edge]
        stage = upto.groupby(keys, sort=False)["status"].last()
        values = stage.reindex(grid.index)
        # a lead that did not exist yet, versus one that existed but whose
        # stage on that day was never written down
        born = facts["created_at"] < edge
        grid[day.strftime("%d-%b")] = (values.fillna(MOVING)
                                       .where(born, NOT_YET))

    out = facts.reset_index()
    out["Applied on"] = facts["created_at"].dt.tz_convert(
        "Asia/Kolkata").dt.date.values
    out["Last moved on"] = facts["changed_at"].dt.tz_convert(
        "Asia/Kolkata").dt.date.values
    out = out.drop(columns=["created_at", "changed_at"])
    out = out.join(grid.reset_index(drop=True))

    # how many leads sat in each stage on each day, per brand
    melted = grid.reset_index().melt(id_vars=keys, var_name="Day",
                                     value_name="Status")
    counts = (melted.groupby(["Brand", "Status", "Day"]).size()
              .unstack("Day").fillna(0).astype(int))
    counts = counts[[d.strftime("%d-%b") for d in days]]
    counts["Total lead-days"] = counts.sum(axis=1)
    return out, counts.reset_index()


def selftest():
    # a bare string must not be indexed into its first letter
    assert group_name(["COMPLETE_REGISTRATION"]) == "A"
    assert group_name(["HARD_REJECT", "MANUALLY_REJECT"]) == "A", "reject-only"
    assert group_name(["HARD_REJECTED", "SOFT_REJECTED"]) == "B"
    assert len(group_name(["BRE_APPROVED"])) > 1, "not a single letter"

    assert brand_count_bucket(1) == "1 brand"
    assert brand_count_bucket(2) == brand_count_bucket(3) == "2 to 3 brands"
    assert brand_count_bucket(4) == brand_count_bucket(7) == "4 to 7 brands"
    assert brand_count_bucket(8) == brand_count_bucket(40) == "8 or more brands"

    # the closed list must hold both vocabularies, or pull 1 reports rejected
    # applications as still open on one side
    for status in ("HARD_REJECT", "HARD_REJECTED", "DISBURSED", "ACTIVE",
                   "SETTLED", "WRITTEN_OFF"):
        assert key(status) in CLOSED, status
    for status in ("COMPLETE_REGISTRATION", "PENDING", "BRE_APPROVED"):
        assert key(status) not in CLOSED, status

    dates = windows(dt.date(2026, 11, 1), dt.date(2026, 11, 30))
    for pull in range(1, 7):
        for kind in ("inhouse", "8byte"):
            sql = sql_for(pull, kind, dates)
            for leftover in ("{closed}", "{approved}", "{rejects}", "{system}",
                             "{disbursed}", "{start_ist}", "{start_utc}"):
                assert leftover not in sql, (pull, kind, leftover)
            assert sql.count("(") == sql.count(")"), (pull, kind)
            assert " IN ()" not in sql, (pull, kind)
            lowered = sql.lower()
            for word in ("insert ", "update ", "delete ", "drop ", "alter ",
                         "truncate"):
                assert word not in lowered, (pull, kind, word)

    # pull 1 covers the whole open pool unless dates are handed to it
    assert "created_at >=" not in sql_for(1, "inhouse", dates)
    assert "created_at >=" in sql_for(1, "inhouse", dates, dates)
    assert 'createdAt" >=' in sql_for(1, "8byte", dates, dates)
    assert "{window}" not in sql_for(4, "8byte", dates), "placeholder left"
    assert sql_for(4, "inhouse", dates, dates).count("created_at >=") == 1
    assert 'createdAt" >=' in sql_for(2, "8byte", dates)
    # and pull 4 reads the lender from the right place on each side
    assert "LD.nbfc" in sql_for(4, "inhouse", dates)
    assert 'B."lenderName"' in sql_for(4, "8byte", dates)

    frame = pd.DataFrame({
        "source": ["gocredit", "gocredit", "organic"],
        "status": ["DISBURSED", "HARD_REJECT", "COMPLETE_REGISTRATION"],
        "applications": [5, 10, 20], "people": [5, 10, 19]})
    wide = outcome_table(frame, "A")
    row = wide[wide["Source"] == "gocredit"].iloc[0]
    assert row["Disbursed"] == 5 and row["Rejected"] == 10, row
    assert row["Applications"] == 15 and row["Distinct mobile numbers"] == 15
    assert wide[wide["Source"] == "organic"].iloc[0]["Open"] == 20

    pool = pd.DataFrame({
        "Brand group": ["A", "A", "B"],
        "Brand": ["Ayushman", "Ayushman", "Cred My Loan"],
        "status": ["COMPLETE_REGISTRATION", "ADD_EMPLOYEMENT", "PENDING"],
        "age_bucket": ["14d+", "1-3d", "14d+"],
        "applications": [216507, 21138, 40694]})
    wide = pivot_by_age(pool, ["Brand group", "Brand"])
    assert list(wide.columns)[2:] == BUCKET_ORDER + ["Total"], wide.columns
    ayushman = wide.set_index("Brand").loc["Ayushman"]
    assert ayushman["14d+"] == 216507 and ayushman["1-3d"] == 21138
    assert ayushman["Total"] == 237645, ayushman["Total"]
    assert ayushman["<1h"] == 0, "an empty bucket still gets a column"
    assert wide.iloc[0]["Brand"] == "Ayushman", "biggest pool first"

    # pull 8: a lead that stopped moving on the 2nd must read the same stage
    # every day after it, and nothing at all before it existed
    import datetime as _dt
    rows = pd.DataFrame({
        "Brand": ["Ayushman"] * 2 + ["Zepto 2.0"] * 2,
        "Brand group": ["A"] * 2 + ["B"] * 2,
        "lead": ["L1", "L2", "L3", "L3"],
        "mobile": ["9000000001", "9000000002", "9000000003", "9000000003"],
        "source": ["web"] * 4,
        "status": ["COMPLETE_REGISTRATION", "HARD_REJECT", "PENDING",
                   "HARD_REJECTED"],
        "created_at": ["2026-11-01 10:00", "2026-11-03 10:00",
                       "2026-11-01 10:00", "2026-11-01 10:00"],
        "changed_at": ["2026-11-02 10:00", "2026-11-03 18:00",
                       "2026-11-01 10:00", "2026-11-04 09:00"],
        "on_hold": [False, False, None, None],
        "reason": ["Salary slip pending", None, "NOT_REACHABLE", None],
        "followup_remark": ["asked for payslip", None, "ringing", None]})
    grid, counts = daywise(rows, _dt.date(2026, 11, 1), _dt.date(2026, 11, 5))
    days = ["01-Nov", "02-Nov", "03-Nov", "04-Nov", "05-Nov"]
    assert list(grid.columns)[-5:] == days, grid.columns
    l1 = grid[grid["lead"] == "L1"].iloc[0]
    assert l1["02-Nov"] == "COMPLETE_REGISTRATION", l1.to_dict()
    assert l1["05-Nov"] == "COMPLETE_REGISTRATION", "stuck means unchanged"
    assert l1["01-Nov"] == MOVING, "existed, stage that day not recorded"
    # the reason a lead is sitting must travel with it
    assert l1["Reason"] == "Salary slip pending", l1.to_dict()
    assert l1["Remark"] == "asked for payslip", l1.to_dict()
    l2 = grid[grid["lead"] == "L2"].iloc[0]
    assert l2["01-Nov"] == NOT_YET and l2["02-Nov"] == NOT_YET, l2.to_dict()
    assert l2["03-Nov"] == "HARD_REJECT", l2.to_dict()
    # 8byte keeps the trail, so the stage changes partway through
    l3 = grid[grid["lead"] == "L3"].iloc[0]
    assert l3["01-Nov"] == "PENDING" and l3["03-Nov"] == "PENDING", l3.to_dict()
    assert l3["04-Nov"] == "HARD_REJECTED", l3.to_dict()
    row = counts.set_index(["Brand", "Status"]).loc[
        ("Zepto 2.0", "PENDING")]
    assert row["01-Nov"] == 1 and row["05-Nov"] == 0, row.to_dict()

    # pull 7: one person open at three brands, another at one
    pool = pd.DataFrame({"Brand": ["A", "B", "C", "A"],
                         "mobile": ["9000000001"] * 3 + ["9000000002"]})
    by_brand, rollup = people_across(pool)
    a = by_brand.set_index("Brand").loc["A"]
    assert a["People"] == 2 and a["Also open at another brand"] == 1, a
    assert a["Share also elsewhere %"] == 50.0, a
    counts = rollup.set_index("Open at how many brands")["People"]
    assert counts["2 to 3 brands"] == 1 and counts["1 brand"] == 1, counts

    raw = pd.DataFrame({"mobile": ["9000000001"] * 3 + ["9000000002"],
                        "Brand": ["A", "B", "C", "A"],
                        "disbursed": [0, 1, 0, 0]})
    people, summary = people_table(raw)
    first = people.set_index("mobile").loc["9000000001"]
    assert first["Group"] == "2 to 3 brands" and first["disbursed"] == 1
    assert people.set_index("mobile").loc["9000000002", "Group"] == "1 brand"
    many = summary.set_index("Group").loc["2 to 3 brands"]
    assert many["People"] == 1 and many["People with at least one disbursal"] == 1
    assert list(summary["Group"])[0] == "1 brand", "ordered 1, 2-3, 4-7, 8+"
    # the workbook must come out coloured, totalled and filtered
    import tempfile
    from openpyxl import load_workbook
    with tempfile.TemporaryDirectory() as tmp:
        path = pathlib.Path(tmp) / "x.xlsx"
        sample = pd.DataFrame({"Brand": ["A", "B"],
                               "Applications": [10, 5],
                               "Hours since last change": [3.5, 400.0]})
        with pd.ExcelWriter(path, engine="openpyxl") as writer:
            sample.to_excel(writer, sheet_name="Pull 1", index=False)
        style(path)
        sheet = load_workbook(path)["Pull 1"]
        assert sheet["A1"].fill.fgColor.rgb.endswith("1F2A44"), "header colour"
        assert sheet["A1"].font.bold and sheet.freeze_panes == "A2"
        assert sheet.auto_filter.ref, "filter on"
        assert sheet["A4"].value == "TOTAL", sheet["A4"].value
        assert sheet["B4"].value == 15, sheet["B4"].value
        # an hours-old column must not be summed
        assert sheet["C4"].value is None, sheet["C4"].value
        assert sheet["B2"].number_format == "#,##0"
    print("PASS: six queries build, buckets match the brief, read-only SQL, "
          "workbook styled and totalled")


# Columns that must never be summed: an average, a rate or an hours-old
# figure makes no sense added up down a column.
NEVER_SUM = {"Hours since last change", "Avg minutes to reject",
             "Share with a disbursal", "Brands applied to",
             "Got a disbursal", "Approved amount",
             "Applications per person"}


def style(path, skip_sum=NEVER_SUM):
    """Colour the header, add a total row, freeze it and size the columns.
    Done after pandas writes, so the sheets stay plain data underneath."""
    from openpyxl import load_workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    navy = PatternFill("solid", fgColor="1F2A44")
    sand = PatternFill("solid", fgColor="F3EFE3")
    white = Font(color="FFFFFF", bold=True, size=10)
    bold = Font(bold=True, size=10)
    thin = Side(style="thin", color="D5D0C2")
    edge = Border(top=Side(style="thin", color="1F2A44"))

    book = load_workbook(path)
    for sheet in book.worksheets:
        if sheet.max_row < 1:
            continue
        headers = [c.value for c in sheet[1]]
        for cell in sheet[1]:
            cell.fill, cell.font = navy, white
            cell.alignment = Alignment(vertical="center", wrap_text=True)
        sheet.row_dimensions[1].height = 28
        sheet.freeze_panes = "A2"
        if sheet.max_row > 1:
            sheet.auto_filter.ref = sheet.dimensions

        numeric = []
        for i, name in enumerate(headers, start=1):
            if name in skip_sum or name is None:
                continue
            sample = [sheet.cell(r, i).value
                      for r in range(2, min(sheet.max_row, 400) + 1)]
            if sample and all(isinstance(v, (int, float)) or v is None
                              for v in sample) and any(v is not None
                                                       for v in sample):
                numeric.append(i)
                for r in range(2, min(sheet.max_row, 5000) + 1):
                    sheet.cell(r, i).number_format = "#,##0"

        # one total row, so the sheet answers "how many altogether" on its own
        if numeric and sheet.max_row > 1 and sheet.title != "SQL":
            last = sheet.max_row + 1
            sheet.cell(last, 1, "TOTAL").font = bold
            for i in numeric:
                # a real number, not =SUM(): openpyxl stores no cached result,
                # so a formula shows blank until something recalculates it
                total = sum(sheet.cell(r, i).value or 0
                            for r in range(2, last))
                cell = sheet.cell(last, i, total)
                cell.font, cell.number_format = bold, "#,##0"
            for i in range(1, len(headers) + 1):
                sheet.cell(last, i).fill = sand
                sheet.cell(last, i).border = edge

        for i, name in enumerate(headers, start=1):
            widest = max([len(str(name or ""))]
                         + [len(str(sheet.cell(r, i).value or ""))
                            for r in range(2, min(sheet.max_row, 200) + 1)])
            sheet.column_dimensions[get_column_letter(i)].width = \
                min(max(widest + 2, 10), 46)
    book.save(path)
    return path


TITLES = {
    1: ("Pull1_open_age", "How old are the open applications"),
    2: ("Pull2_source_outcome", "Which source produces which outcome"),
    3: ("Pull3_who_is_rejecting", "Who is rejecting"),
    4: ("Pull4_approved_no_money", "Approved but no money released"),
    5: ("Pull5_why_system_rejects", "Why the system rejects"),
    6: ("Pull6_same_person", "Same person applying to many brands"),
    7: ("Pull7_open_people", "The open pool counted as people, across brands"),
    8: ("Pull8_daywise", "Where each lead sat on each day"),
}

RENAME = {"status": "Status", "age_bucket": "Age bucket",
          "since_last_change": "Since last status change",
          "applications": "Applications", "people": "Distinct mobile numbers",
          "rejected_by": "Rejected by", "remark": "Rejection remark",
          "source": "Source", "avg_minutes_to_reject": "Avg minutes to reject",
          "lender": "Lender or NBFC", "application": "Application",
          "approved_amount": "Approved amount",
          "hours_since_last_change": "Hours since last change"}


def main():
    if "--selftest" in sys.argv:
        selftest()
        return

    pull = next((int(a.split("=", 1)[1]) for a in sys.argv
                 if a.startswith("--pull=")), None)
    if pull not in TITLES:
        sys.exit("Usage: python brief_pulls.py --pull=1 [2026-11-01 2026-11-30]")
    only = next((a.split("=", 1)[1].strip().lower() for a in sys.argv
                 if a.startswith("--only=")), None)

    args = [a for a in sys.argv[1:] if not a.startswith("-")]
    given = len(args) >= 2
    if given:
        first = dt.date.fromisoformat(args[0])
        last = dt.date.fromisoformat(args[1])
    else:
        first, last = dt.date(2026, 11, 1), dt.date(2026, 11, 30)
    dates = windows(first, last)
    span = f"{first:%d-%m-%y}_{last:%d-%m-%y}"
    # 2, 3, 5 and 6 are always about a period; 1 and 4 only when asked
    dated = pull in (2, 3, 5, 6, 7, 8) or given
    window = dates if given else None
    # "--asof=today" keeps the date filter but measures age from now, which
    # answers whether a month's pool is still moving rather than how old its
    # applications were when the month ended
    age_from = None if "--asof=today" in sys.argv else window

    OUT_ROOT.mkdir(parents=True, exist_ok=True)
    s = login()
    databases = s.get(f"{BASE_URL}/api/database?include=tables",
                      timeout=180).json()
    databases = databases.get("data", databases)
    if only:
        databases = [db for db in databases if only in norm(db["name"])]
        if not databases:
            sys.exit(f"No database name contains {only!r}")

    stem, title = TITLES[pull]
    print(f"Pull {pull}: {title}")
    print(f"{len(databases)} database(s)"
          + (f", {first} to {last}" if dated
             else ", the pool as it stands now")
          + "\n")

    collected, problems, used_sql, by_brand = [], [], {}, []
    for db in sorted(databases, key=lambda d: str(d["name"]).lower()):
        name = db["name"]
        kind = schema_of(db)
        if kind is None:
            problems.append((name, "schema not recognised, not queried"))
            print(f"{name:<26} schema not recognised")
            continue
        sql = sql_for(pull, kind, dates, window, age_from)
        started = time.monotonic()
        try:
            frame = run_sql(s, db["id"], sql)
            expected = "mobile" if pull in (6, 7) else (
                "application" if pull == 4 else "status")
            if not frame.empty and expected not in frame.columns:
                raise RuntimeError(
                    "; ".join(str(c) for c in frame.columns)[:200])
        except Exception as exc:
            problems.append((name, str(exc)[:160]))
            print(f"{name:<26} FAILED {str(exc)[:70]}")
            continue
        took = time.monotonic() - started
        used_sql[kind] = sql
        if frame.empty:
            print(f"{name:<26} {kind:<8} nothing")
            continue

        # the brief keeps the two vocabularies apart everywhere, so every
        # per-brand row says which one it is
        if "status" in frame.columns:
            frame.insert(0, "Brand group", group_name(frame["status"]))
        frame.insert(0, "Brand", name)
        collected.append(frame)
        if pull == 1:
            try:
                totals = run_sql(s, db["id"], people_sql(kind, window))
                if "people" in totals.columns and len(totals):
                    by_brand.append({
                        "Brand": name,
                        "Brand group": frame["Brand group"].iloc[0],
                        "Applications": int(totals["applications"].iloc[0]),
                        "People": int(totals["people"].iloc[0])})
            except Exception as exc:
                problems.append((name, f"brand totals: {str(exc)[:120]}"))
        print(f"{name:<26} {kind:<8} {len(frame):>6} rows {took:4.0f}s")

    if not collected:
        sys.exit("Nothing came back.")
    raw = pd.concat(collected, ignore_index=True)

    sheets = {}
    if pull in (1, 3, 4, 5):
        sheets[f"Pull {pull}"] = raw.rename(columns=RENAME)
        if pull == 1 and by_brand:
            people = pd.DataFrame(by_brand)
            people["Applications per person"] = (
                people["Applications"] / people["People"]).round(2)
            sheets["By brand, people"] = people.sort_values(
                "Applications", ascending=False)
        if pull == 1:
            sheets["Pivot by brand"] = pivot_by_age(
                raw, ["Brand group", "Brand"])
            sheets["Pivot by status"] = pivot_by_age(
                raw, ["Brand group", "status"]).rename(
                    columns={"status": "Status"})
            sheets["Pivot brand and status"] = pivot_by_age(
                raw, ["Brand group", "Brand", "status"]).rename(
                    columns={"status": "Status"})
        if pull == 3:
            sheets["Top 30 remarks"] = (
                raw.groupby("remark")["applications"].sum()
                .sort_values(ascending=False).head(30).reset_index()
                .rename(columns={"remark": "Rejection remark",
                                 "applications": "Applications"}))
        if pull == 4:
            sheets["By lender and age"] = (
                raw.groupby(["lender", "age_bucket"])
                .agg(Applications=("application", "count"),
                     Amount=("approved_amount", "sum")).reset_index()
                .rename(columns={"lender": "Lender or NBFC",
                                 "age_bucket": "Age bucket"}))
    elif pull == 2:
        parts = []
        for brand, part in raw.groupby("Brand"):
            group = part["Brand group"].iloc[0]
            wide = outcome_table(part, group)
            wide.insert(0, "Brand group", group)
            wide.insert(0, "Brand", brand)
            parts.append(wide)
        sheets[f"{first:%b} by source"] = pd.concat(parts, ignore_index=True)
    elif pull == 8:
        grid, counts = daywise(raw, first, last)
        sheets["Leads by stage each day"] = counts
        detail = OUT_ROOT / f"Pull8_daywise_{span}_leads.csv"
        grid.to_csv(detail, index=False)
        print(f"   per-lead grid ({len(grid):,} leads) -> {detail.name}")
    elif pull == 7:
        by_brand, rollup = people_across(raw)
        sheets["Open people across brands"] = rollup
        sheets["By brand"] = by_brand
    else:
        people, summary = people_table(raw)
        sheets["Summary"] = summary
        sheets["Person and brand count"] = people.rename(
            columns={"mobile": "Mobile", "brands": "Brands applied to",
                     "disbursed": "Got a disbursal"})

    def write(path):
        with pd.ExcelWriter(path, engine="openpyxl") as writer:
            for sheet, frame in sheets.items():
                frame.to_excel(writer, sheet_name=sheet[:31], index=False)

    out = OUT_ROOT / (f"{stem}_{span}.xlsx" if dated else f"{stem}.xlsx")
    try:
        write(out)
    except PermissionError:
        out = out.with_name(f"{out.stem}_{dt.datetime.now():%H%M%S}.xlsx")
        write(out)
    style(out)

    # the brief asks for the SQL, but not inside the workbook: it goes beside
    # it so the sheets stay data only
    sidecar = out.with_suffix(".sql")
    sidecar.write_text("\n\n".join(f"-- {k}\n{v.strip()}"
                                    for k, v in sorted(used_sql.items())),
                       encoding="utf-8")

    print(f"\n{len(raw)} rows from {raw['Brand'].nunique()} brands")
    if problems:
        print(f"\n{len(problems)} database(s) are NOT in this file:")
        for name, why in problems:
            print(f"  {name:<26} {why}")
    print(f"\n-> {out.resolve()}")
    print(f"   SQL beside it in {sidecar.name}")


if __name__ == "__main__":
    main()
