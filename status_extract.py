"""Application status extract, built to the database-team brief.

    python status_extract.py 2026-11-01 2026-11-06
    python status_extract.py 2026-11-01 2026-11-06 --only=ayushman
    python status_extract.py --selftest

The brief's rules, kept literally:

  * every output row is one brand, never a figure blended across brands
  * two counts on every row: applications, and distinct mobile numbers
  * Group A and Group B brands are marked and never averaged together
  * a brand's group comes from its own data, not from a list: records with
    COMPLETE_REGISTRATION mean Group A, PENDING means Group B
  * raw rows in Excel, no charts, no summaries, no rounding
  * a status that is not in the brief is flagged, never filed by guesswork

Writes one workbook:

    status extract/01-11-26_06-11-26/Status_01-11-26_06-11-26.xlsx
        Status by brand   one row per brand and status
        SQL               the two queries used
        Notes             timezone, flags, brands that failed

Needs affiliate_pull.py and stage_pull.py beside this file, and the same .env.
"""
import datetime as dt
import pathlib
import re
import sys
import time

import pandas as pd

try:
    from affiliate_pull import BASE_URL, login, norm, schema_of, windows
    from stage_pull import pick, probe, run_sql
except ImportError as exc:
    sys.exit(f"Cannot import: {exc}\nKeep affiliate_pull.py and stage_pull.py "
             f"in {pathlib.Path(__file__).resolve().parent}")

OUT_ROOT = pathlib.Path(__file__).resolve().parent / "status extract"

# Every list below is copied from the brief. Nothing is inferred from the
# status text, because the two vocabularies spell outcomes differently.
# SETTLED and HARD_REJECT_ARCHIVE turned up in the data and are not in the
# brief; Nitish confirmed where they belong, so they are marked as agreed
# rather than left flagged.
GROUP_A = {
    "disbursed": ["DISBURSED", "CLOSED", "PARTIAL_PAYMENT", "SETTLED",
                  "PARTIALLY_PAID", "WRITTEN_OFF", "WAIVE_OFF"],
    "rejected": ["HARD_REJECT", "MANUALLY_REJECT", "BRE_MANUALLY_REJECT",
                 "BRE_REJECT", "KYC_MANUALLY_REJECT", "REJECT_AADHAR_KYC",
                 "HARD_REJECT_ARCHIVE"],
    "open": ["PARTIAL_REGISTERED_LEAD", "PENDING_LEAD", "COMPLETE_REGISTRATION",
             "VERIFY_EMAIL_OTP", "AA_FAILED", "ADD_EMPLOYEMENT",
             "PENDING_EMPLOYEMENT_WITH_SELF_EMPLOYEED", "SEND_AADHAAR_OTP",
             "VERIFY_AADHAAR_KYC", "KYC_DOC_UPLOADED", "REFERENCE_ADDED",
             "BRE_APPROVED", "SANCTION_COMPLETED", "MANDATE_REGISTERED",
             "LOAN_REQUESTED", "DISBURSAL_INI", "DISBURSAL_FAILED"],
}
GROUP_B = {
    "disbursed": ["ACTIVE", "COMPLETED", "SETTLED", "PARTIALLY_PAID",
                  "WRITTEN_OFF", "WAIVE_OFF"],
    "rejected": ["HARD_REJECTED", "BRE_REJECTED", "REJECTED", "SOFT_REJECTED"],
    "open": ["PENDING", "DORMANT", "ON_HOLD", "AWAITING_DISBURSEMENT",
             "APPROVED", "BRE_APPROVED", "CANCELLED"],
}

# Group A open statuses as a funnel, in the brief's order. Group B has no
# funnel, so its open rows carry no stage group at all.
STAGE_GROUPS = [
    ("1. Pre-registration", ["PARTIAL_REGISTERED_LEAD", "PENDING_LEAD"]),
    ("2. Registered", ["COMPLETE_REGISTRATION"]),
    ("3. Verification", ["VERIFY_EMAIL_OTP", "AA_FAILED", "SEND_AADHAAR_OTP",
                         "VERIFY_AADHAAR_KYC"]),
    ("4. Employment", ["ADD_EMPLOYEMENT",
                       "PENDING_EMPLOYEMENT_WITH_SELF_EMPLOYEED"]),
    ("5. KYC and references", ["KYC_DOC_UPLOADED", "REFERENCE_ADDED"]),
    ("6. Approved and beyond", ["BRE_APPROVED", "SANCTION_COMPLETED",
                                "MANDATE_REGISTERED", "LOAN_REQUESTED",
                                "DISBURSAL_INI", "DISBURSAL_FAILED"]),
    # 7 and 8 come after disbursal, so unlike 1 to 6 they are not open
    ("7. Written off", ["WRITTEN_OFF"]),
    ("8. Waived off", ["WAIVE_OFF"]),
]

BY_PERSON = {"MANUALLY_REJECT", "BRE_MANUALLY_REJECT", "KYC_MANUALLY_REJECT"}
BY_SYSTEM = {"HARD_REJECT", "BRE_REJECT", "REJECT_AADHAR_KYC", "HARD_REJECTED",
             "BRE_REJECTED", "SOFT_REJECTED"}
# The brief leaves REJECTED in Group B open, so it is reported as unresolved
# rather than quietly counted as one side or the other.
UNRESOLVED = {"REJECTED"}

UNKNOWN = "not in the brief, confirm before using"

INHOUSE_SQL = """
SELECT
    TRIM(LD.lead_stage::text) AS status,
    COUNT(DISTINCT LD.id) AS applications,
    COUNT(DISTINCT {mobile}) AS people,
    COALESCE(SUM(D.amount), 0) AS amount
FROM public."Lead" AS LD
LEFT JOIN public."Disbursal" AS D
    ON D.lead_id = LD.id AND D.is_disbursed = TRUE
WHERE LD.created_at >= TIMESTAMP '{start_ist}'
  AND LD.created_at <  TIMESTAMP '{end_ist}'
  AND NULLIF(TRIM(LD.lead_stage::text), '') IS NOT NULL
GROUP BY 1
ORDER BY 2 DESC;
"""

EIGHTBYTE_SQL = """
SELECT
    TRIM(LN.status::text) AS status,
    COUNT(*) AS applications,
    COUNT(DISTINCT {mobile}) AS people,
    COALESCE(SUM(DS.net_amount), 0) AS amount
FROM public.loans AS LN
INNER JOIN public.users AS U ON U.id = LN."userId"
LEFT JOIN (
    SELECT "loanId", SUM("netAmount") AS net_amount
    FROM public.disbursements
    GROUP BY "loanId"
) AS DS ON DS."loanId" = LN.id
WHERE U."createdAt" >= TIMESTAMPTZ '{start_utc}'
  AND U."createdAt" <  TIMESTAMPTZ '{end_utc}'
  AND NULLIF(TRIM(LN.status::text), '') IS NOT NULL
GROUP BY 1
ORDER BY 2 DESC;
"""


def key(status):
    """Match on letters, digits and underscores only: one brand stores
    SANCTION)_COMPLETED, which is the same status with a stray bracket."""
    return re.sub(r"[^A-Z0-9_]", "", str(status).strip().upper())


def vocabulary(lists):
    return {key(s) for values in lists.values() for s in values}


A_ONLY = vocabulary(GROUP_A) - vocabulary(GROUP_B)
B_ONLY = vocabulary(GROUP_B) - vocabulary(GROUP_A)


def group_of(statuses):
    """The brief: decide from the data. COMPLETE_REGISTRATION means A,
    PENDING means B. BRE_APPROVED is in both, so it decides nothing.

    A small brand can go a week with nobody sitting at either status, so
    after those two the decision falls back to the rest of the vocabulary:
    HARD_REJECT and CLOSED only exist in A, ACTIVE and DORMANT only in B.
    """
    seen = {key(s) for s in statuses}
    if "COMPLETE_REGISTRATION" in seen:
        return "A", "COMPLETE_REGISTRATION present"
    if "PENDING" in seen:
        return "B", "PENDING present"
    a, b = len(seen & A_ONLY), len(seen & B_ONLY)
    if a > b:
        return "A", f"inferred: {a} status(es) exist only in Group A"
    if b > a:
        return "B", f"inferred: {b} status(es) exist only in Group B"
    return "unknown", "neither vocabulary matched"


def counts_as(status, group):
    name = key(status)
    lists = GROUP_A if group == "A" else GROUP_B if group == "B" else None
    if lists is None:
        for candidate in (GROUP_A, GROUP_B):
            for bucket, values in candidate.items():
                if name in values:
                    return bucket.capitalize()
        return UNKNOWN
    for bucket, values in lists.items():
        if name in values:
            return bucket.capitalize()
    return UNKNOWN


def stage_group(status, group):
    if group != "A":
        return ""
    name = key(status)
    for label, values in STAGE_GROUPS:
        if name in values:
            return label
    return ""


def decided_by(status):
    name = key(status)
    if name in BY_PERSON:
        return "A person"
    if name in BY_SYSTEM:
        return "The system or credit rules"
    if name in UNRESOLVED:
        return "Unresolved in the brief, ask"
    return ""


def rows_for(brand, group, frame):
    out = []
    for status, applications, people, amount in zip(
            frame["status"], frame["applications"], frame["people"],
            frame["amount"]):
        bucket = counts_as(status, group)
        out.append({
            "Brand": brand,
            "Brand group": group,
            "Status": str(status),
            "Counts as": bucket,
            "Stage group": stage_group(status, group),
            "Decided by": decided_by(status),
            "Applications": int(applications),
            "Distinct mobile numbers": int(people),
            "Amount on disbursed rows": float(amount or 0),
            "Flag": UNKNOWN if bucket == UNKNOWN else "",
        })
    return out


def selftest():
    # the brief's own lists must land where the brief puts them
    for status in ("DISBURSED", "CLOSED", "PARTIAL_PAYMENT"):
        assert counts_as(status, "A") == "Disbursed", status
    for status in ("HARD_REJECT", "KYC_MANUALLY_REJECT", "REJECT_AADHAR_KYC"):
        assert counts_as(status, "A") == "Rejected", status
    for status in ("ACTIVE", "COMPLETED"):
        assert counts_as(status, "B") == "Disbursed", status
    for status in ("PENDING", "DORMANT", "CANCELLED", "APPROVED"):
        assert counts_as(status, "B") == "Open", status

    # the vocabularies must not bleed into each other
    assert counts_as("HARD_REJECTED", "B") == "Rejected"
    assert counts_as("HARD_REJECTED", "A") == UNKNOWN, "A has no REJECTED form"
    assert counts_as("ACTIVE", "A") == UNKNOWN
    assert counts_as("SOMETHING_NEW", "A") == UNKNOWN

    assert group_of(["COMPLETE_REGISTRATION", "BRE_APPROVED"])[0] == "A"
    assert group_of(["PENDING", "BRE_APPROVED"])[0] == "B"
    # BRE_APPROVED is in both vocabularies, so on its own it decides nothing
    assert group_of(["BRE_APPROVED"])[0] == "unknown"
    # CashHero and Rupee Plant: Group A words, but no COMPLETE_REGISTRATION
    # anywhere in a six-day window
    cashhero = ["HARD_REJECT", "MANUALLY_REJECT", "CLOSED", "DISBURSED",
                "BRE_MANUALLY_REJECT", "SETTLED", "PARTIAL_PAYMENT",
                "BRE_APPROVED", "BRE_REJECT", "ADD_EMPLOYEMENT",
                "VERIFY_EMAIL_OTP", "KYC_MANUALLY_REJECT",
                "HARD_REJECT_ARCHIVE"]
    group, why = group_of(cashhero)
    assert group == "A" and why.startswith("inferred"), (group, why)
    assert all(counts_as(s, group) != UNKNOWN for s in cashhero), cashhero
    group, why = group_of(["ACTIVE", "DORMANT", "HARD_REJECTED"])
    assert group == "B" and why.startswith("inferred"), (group, why)

    assert stage_group("COMPLETE_REGISTRATION", "A") == "2. Registered"
    assert stage_group("DISBURSAL_FAILED", "A") == "6. Approved and beyond"
    assert stage_group("PENDING", "B") == "", "Group B has no funnel"
    assert stage_group("DISBURSED", "A") == "", "plain disbursal is not staged"
    assert stage_group("WRITTEN_OFF", "A") == "7. Written off"
    assert stage_group("WAIVE_OFF", "A") == "8. Waived off"
    for status in ("WRITTEN_OFF", "WAIVE_OFF", "PARTIALLY_PAID"):
        for group in ("A", "B"):
            assert counts_as(status, group) == "Disbursed", (status, group)
    # a stray bracket in the stored value must not hide a known status
    assert counts_as("SANCTION)_COMPLETED", "A") == "Open"
    assert stage_group("SANCTION)_COMPLETED", "A") == "6. Approved and beyond"

    assert decided_by("MANUALLY_REJECT") == "A person"
    assert decided_by("BRE_REJECT") == "The system or credit rules"
    assert decided_by("REJECTED").startswith("Unresolved")
    assert decided_by("PENDING") == ""
    # agreed after the first run, not from the brief
    assert counts_as("SETTLED", "A") == "Disbursed"
    assert counts_as("HARD_REJECT_ARCHIVE", "A") == "Rejected"
    assert decided_by("HARD_REJECT_ARCHIVE") == "", "archive says who, not how"

    frame = pd.DataFrame({"status": ["COMPLETE_REGISTRATION", "WEIRD_ONE"],
                          "applications": [10, 2], "people": [9, 2],
                          "amount": [0, 0]})
    rows = rows_for("Test", "A", frame)
    assert rows[0]["Stage group"] == "2. Registered", rows[0]
    assert rows[0]["Flag"] == "" and rows[1]["Flag"] == UNKNOWN, rows
    assert rows[0]["Distinct mobile numbers"] == 9

    # every status named in the brief must be classified, none left over
    for group, lists in (("A", GROUP_A), ("B", GROUP_B)):
        for values in lists.values():
            for status in values:
                assert counts_as(status, group) != UNKNOWN, (group, status)
    print("PASS: brief's lists honoured, unknown statuses flagged not guessed")


def main():
    if "--selftest" in sys.argv:
        selftest()
        return

    args = [a for a in sys.argv[1:] if not a.startswith("-")]
    if len(args) < 2:
        sys.exit("Usage: python status_extract.py 2026-11-01 2026-11-06")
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

    print(f"{len(databases)} database(s), {first} to {last}\ninto {outdir}\n")

    rows, notes, used_sql = [], [], {}
    for db in sorted(databases, key=lambda d: str(d["name"]).lower()):
        name = db["name"]
        kind = schema_of(db)
        if kind is None:
            notes.append((name, "schema not recognised, not queried"))
            print(f"{name:<26} schema not recognised")
            continue

        started = time.monotonic()
        try:
            found = probe(s, db["id"])
            if kind == "inhouse":
                column = pick(found.get("lead", {}), "mobile")
                sql = INHOUSE_SQL.format(
                    mobile=f'LD."{column}"' if column else "NULL", **dates)
            else:
                column = pick(found.get("users", {}), "mobile")
                sql = EIGHTBYTE_SQL.format(
                    mobile=f'U."{column}"' if column else "NULL", **dates)
            frame = run_sql(s, db["id"], sql)
            if "status" not in frame.columns:
                raise RuntimeError(
                    "; ".join(str(c) for c in frame.columns)[:200])
        except Exception as exc:
            notes.append((name, f"FAILED {str(exc)[:160]}"))
            print(f"{name:<26} FAILED {str(exc)[:70]}")
            continue
        took = time.monotonic() - started
        used_sql[kind] = sql

        if frame.empty:
            print(f"{name:<26} {kind:<8} no applications")
            continue
        if not column:
            notes.append((name, "no mobile column found, distinct count is 0"))

        group, why = group_of(frame["status"])
        if why.startswith("inferred") or group == "unknown":
            notes.append((name, f"group {group}: {why}"))
        brand_rows = rows_for(name, group, frame)
        rows.extend(brand_rows)
        flagged = sum(1 for r in brand_rows if r["Flag"])
        print(f"{name:<26} {kind:<8} group {group:<7} "
              f"{int(frame['applications'].sum()):>8} applications, "
              f"{len(frame):>2} statuses"
              f"{', ' + str(flagged) + ' flagged' if flagged else ''}"
              f" {took:4.0f}s")

    if not rows:
        sys.exit("Nothing came back.")

    table = pd.DataFrame(rows)
    sql_sheet = pd.DataFrame(
        [{"Schema": k, "SQL": v} for k, v in sorted(used_sql.items())])
    notes_sheet = pd.DataFrame(
        [{"Brand": "(all)", "Note": "Timestamps are Asia/Kolkata (IST). "
          "In-house counts the lead creation date, 8byte the user creation "
          "date."},
         {"Brand": "(all)", "Note": "Amount is the disbursal amount on "
          "disbursed rows only, not the loan_amount field the brief still "
          "has open."},
         {"Brand": "(all)", "Note": f"Window {first} to {last}, both days "
          "included."},
         {"Brand": "(all)", "Note": "SETTLED counts as disbursed and "
          "HARD_REJECT_ARCHIVE as rejected. Neither is in the brief; both "
          "were agreed after the first run. WRITTEN_OFF and WAIVE_OFF also "
          "count as disbursed, and carry stage groups 7 and 8, which sit "
          "after disbursal and so are not part of the open funnel."}]
        + [{"Brand": b, "Note": n} for b, n in notes])

    def write(path):
        with pd.ExcelWriter(path, engine="openpyxl") as writer:
            table.to_excel(writer, sheet_name="Status by brand", index=False)
            sql_sheet.to_excel(writer, sheet_name="SQL", index=False)
            notes_sheet.to_excel(writer, sheet_name="Notes", index=False)

    out = outdir / f"Status_{span}.xlsx"
    try:
        write(out)
    except PermissionError:
        out = out.with_name(f"Status_{span}_{dt.datetime.now():%H%M%S}.xlsx")
        write(out)

    flagged = int((table["Flag"] != "").sum())
    counted = table.groupby("Brand group")["Brand"].nunique().to_dict()
    print(f"\n{len(table)} rows, {table['Brand'].nunique()} brands")
    print(f"Group A: {counted.get('A', 0)}, Group B: {counted.get('B', 0)}, "
          f"undecided: {counted.get('unknown', 0)}")
    if flagged:
        print(f"{flagged} row(s) carry a status the brief does not list - "
              f"see the Flag column before using them")
    print(f"-> {out.resolve()}")


if __name__ == "__main__":
    main()
