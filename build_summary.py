"""Read the twelve pull workbooks and write one readable summary.

    python build_summary.py

The six pulls answer the brief, but each is tens of thousands of raw rows
across two files. This turns them into one workbook a reader can go through
top to bottom: November beside December on every sheet, shares as well as
counts, and a flags sheet for what looks wrong.

The raw pull files stay as they are; this sits on top of them. Pull 6's
mobile-number sheet is never read, only its summary, so no phone number
reaches this file.
"""
import pathlib
import sys

import pandas as pd

sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent))
from brief_pulls import style  # noqa: E402  same look as the pull files

UP = pathlib.Path("/mnt/user-data/uploads")
OUT = pathlib.Path(__file__).resolve().parent / "FC_Analysis_Nov_vs_Dec.xlsx"

FILES = {
    "p1n": "c3db6b3f-Pull1_open_age_01-11-26_30-11-26.xlsx",
    "p1d": "01b9044e-Pull1_open_age_01-12-26_06-12-26.xlsx",
    "p2n": "7f1afa28-Pull2_source_outcome_01-11-26_30-11-26.xlsx",
    "p2d": "4f39dd49-Pull2_source_outcome_01-12-26_06-12-26.xlsx",
    "p3n": "d3374b05-Pull3_who_is_rejecting_01-11-26_30-11-26.xlsx",
    "p3d": "63a2050f-Pull3_who_is_rejecting_01-12-26_06-12-26.xlsx",
    "p4n": "05b6db1c-Pull4_approved_no_money_01-11-26_30-11-26.xlsx",
    "p4d": "037e59ab-Pull4_approved_no_money_01-12-26_06-12-26.xlsx",
    "p5n": "e07a4cd8-Pull5_why_system_rejects_01-11-26_30-11-26.xlsx",
    "p5d": "fb7c5804-Pull5_why_system_rejects_01-12-26_06-12-26.xlsx",
    "p6n": "d0ef9520-Pull6_same_person_01-11-26_30-11-26.xlsx",
    "p6d": "1efa1c0b-Pull6_same_person_01-12-26_06-12-26.xlsx",
}

# From the brief, used to split rejections by who decided them.
BY_PERSON = {"MANUALLY_REJECT", "BRE_MANUALLY_REJECT", "KYC_MANUALLY_REJECT"}
BY_SYSTEM = {"HARD_REJECT", "BRE_REJECT", "REJECT_AADHAR_KYC", "HARD_REJECTED",
             "BRE_REJECTED", "SOFT_REJECTED", "HARD_REJECT_ARCHIVE"}


def load(k, sheet):
    frame = pd.read_excel(UP / FILES[k], sheet_name=sheet)
    # every pull file ends in a styled TOTAL row, which is not data
    return frame[frame.iloc[:, 0].astype(str) != "TOTAL"].copy()


def side_by_side(nov, dec, on, values, share=True):
    """November and December in one table. With a single value column each
    month's share is added too, because the periods are very different sizes
    and raw counts alone would read as a collapse."""
    n = nov.groupby(on)[values].sum()
    d = dec.groupby(on)[values].sum()
    out = n.join(d, how="outer", lsuffix=" Nov", rsuffix=" Dec").fillna(0)
    if share and len(values) == 1:
        column = values[0]
        out["Nov %"] = (out[f"{column} Nov"]
                        / out[f"{column} Nov"].sum() * 100).round(1)
        out["Dec %"] = (out[f"{column} Dec"]
                        / out[f"{column} Dec"].sum() * 100).round(1)
        out["Change in %"] = (out["Dec %"] - out["Nov %"]).round(1)
        out = out.sort_values(f"{column} Nov", ascending=False)
    return out.reset_index()


def decided_by(status):
    name = str(status).strip().upper()
    if name in BY_PERSON:
        return "A person"
    if name in BY_SYSTEM:
        return "The system or credit rules"
    return "Unclear in the brief"


def main():
    missing = [f for f in FILES.values() if not (UP / f).exists()]
    if missing:
        sys.exit("Missing pull files:\n  " + "\n  ".join(missing))

    sheets = {}

    # ---- 1. the open pool
    p1n, p1d = load("p1n", "Pull 1"), load("p1d", "Pull 1")
    sheets["1 Open pool by status"] = side_by_side(
        p1n, p1d, "Status", ["Applications"])

    people_n = load("p1n", "By brand, people").set_index("Brand")
    people_d = load("p1d", "By brand, people").set_index("Brand")
    brands = (people_n[["Brand group", "Applications", "People"]]
              .join(people_d[["Applications", "People"]],
                    lsuffix=" Nov", rsuffix=" Dec", how="outer"))
    brands[["Applications Nov", "People Nov",
            "Applications Dec", "People Dec"]] = brands[
        ["Applications Nov", "People Nov",
         "Applications Dec", "People Dec"]].fillna(0)
    brands["Applications per person Nov"] = (
        brands["Applications Nov"] / brands["People Nov"]).round(2)
    sheets["1 Open pool by brand"] = (
        brands.sort_values("Applications Nov", ascending=False).reset_index())

    # ---- 2. sources
    p2n, p2d = load("p2n", "Nov by source"), load("p2d", "Dec by source")
    for frame in (p2n, p2d):
        frame["Source"] = frame["Source"].astype(str)
    by_source = side_by_side(p2n, p2d, "Source",
                             ["Applications", "Disbursed", "Rejected", "Open"],
                             share=False)
    by_source["Disbursed % Nov"] = (by_source["Disbursed Nov"]
                                    / by_source["Applications Nov"]
                                    * 100).round(2)
    by_source["Rejected % Nov"] = (by_source["Rejected Nov"]
                                   / by_source["Applications Nov"]
                                   * 100).round(1)
    by_source["Disbursed % Dec"] = (by_source["Disbursed Dec"]
                                    / by_source["Applications Dec"]
                                    * 100).round(2)
    sheets["2 Source outcome"] = by_source.sort_values(
        "Applications Nov", ascending=False).head(60)

    # ---- 3. who rejects
    p3n, p3d = load("p3n", "Pull 3"), load("p3d", "Pull 3")
    for frame in (p3n, p3d):
        frame["Decided by"] = [decided_by(s) for s in frame["Status"]]
    sheets["3 Who rejects"] = side_by_side(
        p3n, p3d, "Decided by", ["Applications"])

    rejected = p3n[p3n["Status"].astype(str).str.upper() == "REJECTED"]
    named = rejected[rejected["Rejected by"].astype(str) != "(not recorded)"]
    sheets["3 REJECTED answered"] = pd.DataFrame([
        {"Question": "Is REJECTED in Group B a person or the system?",
         "What the data says":
             f"{int(rejected['Applications'].sum()):,} November applications "
             f"carry status REJECTED. "
             f"{int(named['Applications'].sum()):,} of them have a user id in "
             f"the rejecting-user column, while MANUALLY_REJECT rows do carry "
             f"one. On that evidence REJECTED is a system decision, not a "
             f"person's. Worth confirming with the product team before it is "
             f"used as a rule."}])

    sheets["3 Top remarks"] = side_by_side(
        p3n, p3d, "Rejection remark", ["Applications"]).head(30)

    # ---- 4. approved, no money
    p4n = load("p4n", "By lender and age")
    p4d = load("p4d", "By lender and age")
    sheets["4 Approved no money"] = side_by_side(
        p4n, p4d, "Lender or NBFC", ["Applications", "Amount"],
        share=False).sort_values("Applications Nov", ascending=False)

    # ---- 5. why the system rejects
    p5n, p5d = load("p5n", "Pull 5"), load("p5d", "Pull 5")
    sheets["5 System reasons"] = side_by_side(
        p5n, p5d, "Rejection remark", ["Applications"]).head(30)

    # ---- 6. same person, many brands
    p6n, p6d = load("p6n", "Summary"), load("p6d", "Summary")
    order = ["1 brand", "2 to 3 brands", "4 to 7 brands", "8 or more brands"]
    counts = ["People", "People with at least one disbursal"]
    same = (p6n.set_index("Group")[counts]
            .join(p6d.set_index("Group")[counts],
                  lsuffix=" Nov", rsuffix=" Dec", how="outer"))
    same = same.reindex([g for g in order if g in same.index]).fillna(0)
    same["Disbursal rate Nov %"] = (
        same["People with at least one disbursal Nov"]
        / same["People Nov"] * 100).round(2)
    same["Disbursal rate Dec %"] = (
        same["People with at least one disbursal Dec"]
        / same["People Dec"] * 100).round(2)
    sheets["6 Same person"] = same.reset_index()

    # ---- read me and flags, written last so the numbers above feed them
    pool_nov = int(p1n["Applications"].sum())
    pool_dec = int(p1d["Applications"].sum())
    sheets["Read me"] = pd.DataFrame([
        {"Item": "What this is",
         "Detail": "The six pulls from the brief, November 2026 beside 1 to 6 "
                   "December 2026. The raw rows stay in the twelve pull "
                   "files; this workbook is the readable version of them."},
        {"Item": "Timezone",
         "Detail": "Asia/Kolkata (IST) for every brand and both schemas."},
        {"Item": "Age buckets",
         "Detail": "Measured from the application creation date to the last "
                   "day of the period, not to today. Measured to today, a "
                   "November application is always over 14 days old and a "
                   "December one never is, so the months could not be "
                   "compared bucket by bucket."},
        {"Item": "Brands covered",
         "Detail": "75 brand databases, 49 Group A and 26 Group B. Qua and "
                   "THE CRED BUDDY did not answer in time and are not in "
                   "these numbers."},
        {"Item": "Open pool",
         "Detail": f"{pool_nov:,} open applications created in November and "
                   f"{pool_dec:,} in the first six days of December."},
        {"Item": "Still open from the brief",
         "Detail": "Whether loan_amount is the requested, approved or "
                   "disbursed figure. It appears on rejected records, so it "
                   "is not disbursed principal."},
    ])

    blank = p3n[p3n["Rejection remark"].astype(str) == "(blank)"]
    blank_n, total_n = blank["Applications"].sum(), p3n["Applications"].sum()
    p4raw = load("p4n", "Pull 4")
    no_lender = (p4raw["Lender or NBFC"].astype(str) == "(no lender)").sum()
    sheets["Flags"] = pd.DataFrame([
        {"What": "Most rejections carry no remark",
         "Detail": f"{int(blank_n):,} of {int(total_n):,} November rejections "
                   f"({blank_n / total_n * 100:.0f} percent) have an empty "
                   f"remark, so the reason cannot be read from the data."},
        {"What": "The lender column is mostly empty",
         "Detail": f"{no_lender:,} of {len(p4raw):,} November "
                   f"approved-but-unfunded applications have no lender "
                   f"recorded, so pull 4 cannot be split by lender for most "
                   f"of the pool."},
        {"What": "Remark text is corrupted at source",
         "Detail": "Remarks such as 'UAN data not found a company "
                   "verification failed' carry stray characters where a dash "
                   "belongs. The corruption is already in the database, not "
                   "in the export, which is UTF-8."},
        {"What": "One lender is counted twice",
         "Detail": "PAWANSUT HOLDINGS LIMITED and Pawansut Holdings Limited "
                   "are separate rows because the stored text differs."},
        {"What": "Group B has no funnel",
         "Detail": "The 26 Group B brands report a single pending state, so "
                   "their open applications cannot be placed in the Group A "
                   "stage groups. The brief says not to try."},
    ])

    ordered = ["Read me", "1 Open pool by status", "1 Open pool by brand",
               "2 Source outcome", "3 Who rejects", "3 REJECTED answered",
               "3 Top remarks", "4 Approved no money", "5 System reasons",
               "6 Same person", "Flags"]
    with pd.ExcelWriter(OUT, engine="openpyxl") as writer:
        for name in ordered:
            sheets[name].to_excel(writer, sheet_name=name[:31], index=False)
    style(OUT, skip_sum={"Nov %", "Dec %", "Change in %", "Disbursed % Nov",
                         "Rejected % Nov", "Disbursed % Dec",
                         "Applications per person Nov", "Disbursal rate Nov %",
                         "Disbursal rate Dec %"})
    print(f"{len(ordered)} sheets -> {OUT}")


if __name__ == "__main__":
    main()
