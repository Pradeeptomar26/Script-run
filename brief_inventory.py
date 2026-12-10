"""Table and column inventory for every brand database.

    python brief_inventory.py
    python brief_inventory.py --only=ayushman
    python brief_inventory.py --selftest

The brief asks for this before anything else: "Send me the table names and
column names you now have access to. The SQL in pull 1 was written from an
older export and the real column names may differ."

Three sheets:

    Coverage           each thing the six pulls need, and how many brands have it
    Interesting        the same per brand, with the real column name found
    Columns by brand   every table and column, unfiltered

Needs affiliate_pull.py and stage_pull.py beside this file, and the same .env.
"""
import datetime as dt
import pathlib
import sys
import time

import pandas as pd

try:
    from affiliate_pull import BASE_URL, login, norm, schema_of
    from stage_pull import run_sql
except ImportError as exc:
    sys.exit(f"Cannot import: {exc}\nKeep affiliate_pull.py and stage_pull.py "
             f"in {pathlib.Path(__file__).resolve().parent}")

OUT_ROOT = pathlib.Path(__file__).resolve().parent / "brief pulls"

# What each pull still needs a real column name for. The point of this file is
# to find out which of these exist and where, instead of guessing in the SQL.
WANTED = {
    "application date": ["created_at", "createdat", "application_date",
                         "applicationdate", "lead_creation_date"],
    "last status change": ["updated_at", "updatedat", "modified_at",
                           "last_updated", "status_updated_at",
                           "lead_stage_updated_at"],
    "status": ["lead_stage", "status", "loan_status"],
    "mobile": ["mobile", "mobile_number", "phone", "phone_number",
               "contact_number"],
    "source": ["source", "utm_source", "utmsource", "lead_source"],
    "who rejected": ["rejected_by", "updated_by", "modified_by", "action_by",
                     "assigned_to", "approved_by", "agent_id"],
    "rejection remark": ["rejection_remarks", "rejection_reason",
                         "reject_reason", "remarks", "reason"],
    "lender or NBFC": ["lender", "lender_name", "nbfc", "nbfc_name",
                       "partner", "partner_name", "lending_partner"],
    "loan amount": ["loan_amount", "approved_amount", "sanctioned_amount",
                    "requested_amount"],
    "disbursal amount": ["amount", "netamount", "disbursed_amount"],
    "disbursal date": ["disbursal_date", "disbursementdate",
                       "disbursed_date"],
}

INVENTORY_SQL = """
SELECT table_schema, table_name, column_name, data_type
FROM information_schema.columns
WHERE table_schema NOT IN ('pg_catalog', 'information_schema')
ORDER BY table_schema, table_name, ordinal_position;
"""


def key(name):
    """Compare on lowercase letters and digits only, so lead_stage,
    leadStage and LEAD_STAGE are one name."""
    return "".join(c for c in str(name).lower() if c.isalnum())


def wanted_hits(frame):
    """Which of the columns the pulls need this brand actually has, and the
    real table.column it is called there."""
    where = {}
    for table, column in zip(frame["Table"], frame["Column"]):
        where.setdefault(key(column), []).append(f"{table}.{column}")

    rows = []
    for need, names in WANTED.items():
        found = []
        for name in names:
            found.extend(where.get(key(name), []))
        found = sorted(set(found))
        rows.append({"Needed for the pulls": need,
                     "Found as": ", ".join(found[:6]),
                     "Present": bool(found)})
    return rows


def selftest():
    frame = pd.DataFrame({
        "Table": ["Lead", "Lead", "Lead", "Disbursal", "Lead"],
        "Column": ["created_at", "leadStage", "updated_by", "amount",
                   "mobile"]})
    rows = {r["Needed for the pulls"]: r for r in wanted_hits(frame)}
    assert rows["status"]["Present"], rows["status"]
    assert rows["status"]["Found as"] == "Lead.leadStage", rows["status"]
    assert rows["who rejected"]["Found as"] == "Lead.updated_by"
    assert rows["mobile"]["Present"] and rows["application date"]["Present"]
    assert rows["disbursal amount"]["Found as"] == "Disbursal.amount"
    # the ones the brief cannot answer without must report absent, not guess
    assert not rows["lender or NBFC"]["Present"], rows["lender or NBFC"]
    assert not rows["last status change"]["Present"]
    assert key("lead_stage") == key("leadStage") == "leadstage"
    print("PASS: column names matched across spellings, missing ones reported")


def main():
    if "--selftest" in sys.argv:
        selftest()
        return
    only = next((a.split("=", 1)[1].strip().lower() for a in sys.argv
                 if a.startswith("--only=")), None)

    OUT_ROOT.mkdir(parents=True, exist_ok=True)
    s = login()
    databases = s.get(f"{BASE_URL}/api/database?include=tables",
                      timeout=180).json()
    databases = databases.get("data", databases)
    if only:
        databases = [db for db in databases if only in norm(db["name"])]
        if not databases:
            sys.exit(f"No database name contains {only!r}")

    print(f"{len(databases)} database(s)\n")
    everything, summary, problems = [], [], []
    for db in sorted(databases, key=lambda d: str(d["name"]).lower()):
        name = db["name"]
        kind = schema_of(db) or "unknown"
        started = time.monotonic()
        try:
            frame = run_sql(s, db["id"], INVENTORY_SQL)
            if "column_name" not in frame.columns:
                raise RuntimeError(
                    "; ".join(str(c) for c in frame.columns)[:200])
        except Exception as exc:
            problems.append((name, str(exc)[:140]))
            print(f"{name:<26} FAILED {str(exc)[:70]}")
            continue
        took = time.monotonic() - started

        frame = frame.rename(columns={"table_schema": "Schema",
                                      "table_name": "Table",
                                      "column_name": "Column",
                                      "data_type": "Type"})
        frame.insert(0, "Schema kind", kind)
        frame.insert(0, "Brand", name)
        everything.append(frame)
        for row in wanted_hits(frame):
            summary.append({"Brand": name, "Schema kind": kind, **row})
        print(f"{name:<26} {kind:<8} {frame['Table'].nunique():>4} tables, "
              f"{len(frame):>5} columns {took:4.0f}s")

    if not everything:
        sys.exit("Nothing came back.")

    columns = pd.concat(everything, ignore_index=True)
    interesting = pd.DataFrame(summary)
    coverage = (interesting.groupby("Needed for the pulls")["Present"]
                .agg(["sum", "count"]).reset_index()
                .rename(columns={"sum": "Brands that have it",
                                 "count": "Brands checked"}))

    def write(path):
        with pd.ExcelWriter(path, engine="openpyxl") as writer:
            coverage.to_excel(writer, sheet_name="Coverage", index=False)
            interesting.to_excel(writer, sheet_name="Interesting", index=False)
            columns.to_excel(writer, sheet_name="Columns by brand", index=False)

    out = OUT_ROOT / "Columns_by_brand.xlsx"
    try:
        write(out)
    except PermissionError:
        out = out.with_name(f"Columns_by_brand_{dt.datetime.now():%H%M%S}.xlsx")
        write(out)

    print("\nWhat the six pulls need, and how many brands have it:")
    for _, row in coverage.iterrows():
        print(f"  {row['Needed for the pulls']:<22} "
              f"{int(row['Brands that have it']):>3} of "
              f"{int(row['Brands checked'])}")
    if problems:
        print(f"\n{len(problems)} database(s) failed:")
        for name, why in problems:
            print(f"  {name:<26} {why}")
    print(f"\n-> {out.resolve()}")


if __name__ == "__main__":
    main()
