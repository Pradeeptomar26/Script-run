"""One "applications by status" PDF per brand, straight from Metabase.

    python status_report.py 2026-12-01 2026-12-04
    python status_report.py 2026-12-01 2026-12-04 --only=ayushman
    python status_report.py --selftest

Counts only, so it is fast: one GROUP BY per database, no lead-level rows.
Every stage the database reports is shown under its own name - nothing is
dropped and there is no fixed list of stages. A stage lands in a bucket by
its name: REJECT in it means rejected, the disbursed states mean disbursed,
everything else is still open.

Writes:

    status report/01-12-26_04-12-26/Ayushman.pdf

Needs affiliate_pull.py and stage_pull.py beside this file, the same .env,
and reportlab:

    python -m pip install reportlab
"""
import datetime as dt
import pathlib
import sys
import time

try:
    from affiliate_pull import BASE_URL, login, norm, safe, schema_of, windows
    from stage_pull import run_sql
except ImportError as exc:
    sys.exit(f"Cannot import: {exc}\nKeep affiliate_pull.py and stage_pull.py "
             f"in {pathlib.Path(__file__).resolve().parent}")

try:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import mm
    from reportlab.platypus import (PageBreak, Paragraph, SimpleDocTemplate,
                                    Table, TableStyle)
except ImportError:
    sys.exit("reportlab is missing. Run: python -m pip install reportlab")

OUT_ROOT = pathlib.Path(__file__).resolve().parent / "status report"

# Loans that actually went out. Everything else with no REJECT in the name is
# still open - that way a stage nobody has seen before is reported, not lost.
DISBURSED_STATES = {"DISBURSED", "ACTIVE", "COMPLETED", "SETTLED",
                    "PARTIALLY_PAID", "PARTIAL_PAYMENT", "CLOSED"}

# Where an open application is stuck. A stage in neither set is simply not
# counted in the two numbers - better than filing a new stage in the wrong one.
EARLY_STATES = {
    "NEW", "PENDING", "LOAN APPLICATION PENDING", "ONBOARDING",
    "LOAN_REQUESTED", "PARTIAL_REGISTERED_LEAD", "PARTIALLY_REGISTERED_LEAD",
    "COMPLETE_REGISTRATION", "VERIFY_EMAIL_OTP", "VRIFY_EMAIL_OTP",
    "REGISTERED",
}
APPROVED_STATES = {
    "BRE_APPROVED", "APPROVED", "SANCTIONED", "SANCTION_COMPLETED",
    "SEND_AADHAAR_OTP", "VERIFY_AADHAAR_KYC", "REFERENCE_ADDED",
    "KYC_DOC_UPLOADED", "MANDATE_REGISTERED", "AWAITING_DISBURSEMENT",
    "DISBURSAL_INI", "DISBURSAL_FAILED",
}

INHOUSE_COUNT = """
SELECT
    TRIM(LD.lead_stage::text) AS stage,
    -- DISTINCT because a lead with two disbursal rows must still count once
    COUNT(DISTINCT LD.id) AS applications,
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

EIGHTBYTE_COUNT = """
SELECT
    TRIM(LN.status::text) AS stage,
    COUNT(*) AS applications,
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


def bucket(stage):
    name = str(stage).strip().upper()
    if "REJECT" in name or "DECLINE" in name:
        return "Rejected"
    if name in DISBURSED_STATES:
        return "Disbursed"
    return "Open"


def indian(number):
    """1234567 -> 12,34,567, the way the brands read their numbers."""
    digits = str(int(number))
    if len(digits) <= 3:
        return digits
    head, tail = digits[:-3], digits[-3:]
    parts = []
    while len(head) > 2:
        parts.insert(0, head[-2:])
        head = head[:-2]
    if head:
        parts.insert(0, head)
    return ",".join(parts + [tail])


def rupees(amount):
    return "Rs " + indian(round(float(amount or 0)))


def split(counts):
    """counts: {stage: applications} -> per-bucket totals and stage lists."""
    buckets = {"Disbursed": [], "Rejected": [], "Open": []}
    for stage, n in counts.items():
        buckets[bucket(stage)].append((str(stage), int(n)))
    for rows in buckets.values():
        rows.sort(key=lambda row: (-row[1], row[0]))
    totals = {name: sum(n for _, n in rows) for name, rows in buckets.items()}
    return buckets, totals, sum(totals.values())


def highlights(buckets, totals):
    """The two numbers, the manual share, and what fits neither number."""
    open_rows = dict(buckets["Open"])
    approved = sum(n for stage, n in open_rows.items()
                   if stage.strip().upper() in APPROVED_STATES)
    early = sum(n for stage, n in open_rows.items()
                if stage.strip().upper() in EARLY_STATES)
    approved_states = sum(1 for stage in open_rows
                          if stage.strip().upper() in APPROVED_STATES)
    manual = sum(n for stage, n in buckets["Rejected"]
                 if "MANUAL" in stage.strip().upper())
    return {
        "approved": approved,
        "approved_states": approved_states,
        "early": early,
        "elsewhere": totals["Open"] - approved - early,
        "manual": manual,
        "manual_share": manual / totals["Rejected"] if totals["Rejected"] else 0,
    }


NAVY = colors.HexColor("#1F2A44")
RULE = colors.HexColor("#C9C4B4")


def table(rows, widths, text_last=False):
    """text_last keeps the final column left-aligned: it holds words, not a
    number, and a right-aligned sentence reads badly."""
    t = Table(rows, colWidths=widths, hAlign="LEFT")
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), NAVY),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 8.5),
        ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
        ("GRID", (0, 0), (-1, -1), 0.4, RULE),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ] + ([("ALIGN", (-1, 0), (-1, -1), "LEFT")] if text_last else [])))
    return t


def brand_story(brand, first, last, counts, amounts=None):
    """The flowables for one brand, so the same page can go into its own PDF
    and into the all-brands one without building the report twice."""
    buckets, totals, grand = split(counts)
    amounts = amounts or {}
    # only money against a disbursed stage counts as disbursed
    disbursed_amount = sum(float(amounts.get(stage, 0) or 0)
                           for stage, _ in buckets["Disbursed"])
    styles = getSampleStyleSheet()
    title = ParagraphStyle("t", parent=styles["Title"], fontSize=17,
                           alignment=0, textColor=NAVY, spaceAfter=2)
    sub = ParagraphStyle("s", parent=styles["Normal"], fontSize=8.5,
                         textColor=colors.HexColor("#6B6B6B"), spaceAfter=10)
    head = ParagraphStyle("h", parent=styles["Heading2"], fontSize=11,
                          textColor=colors.HexColor("#8A6D3B"),
                          spaceBefore=12, spaceAfter=5)

    note = ParagraphStyle("n", parent=styles["Normal"], fontSize=8,
                          textColor=colors.HexColor("#4A4A4A"),
                          spaceBefore=4, leading=11)
    marks = highlights(buckets, totals)

    def share(n):
        return f"{n / grand * 100:.1f}%" if grand else "-"

    story = [
        Paragraph(f"{first:%d %b %Y} to {last:%d %b %Y}: "
                  f"every application by status", title),
        Paragraph(f"Fintech Cloud &middot; Marketing &middot; {brand}", sub),
        Paragraph("The three-way split", head),
        table([["", "Applications", "Share", "Amount disbursed"],
               ["Disbursed", indian(totals["Disbursed"]),
                share(totals["Disbursed"]), rupees(disbursed_amount)],
               ["Rejected", indian(totals["Rejected"]),
                share(totals["Rejected"]), ""],
               ["Open, neither disbursed nor rejected",
                indian(totals["Open"]), share(totals["Open"]), ""],
               ["Total applications", indian(grand), "",
                rupees(disbursed_amount)]],
              [70 * mm, 28 * mm, 23 * mm, 44 * mm]),
    ]

    for name in ("Disbursed", "Rejected", "Open"):
        rows = buckets[name]
        if not rows:
            continue
        heading = f"{name}, {indian(totals[name])}"
        if name == "Disbursed":
            heading += f" - {rupees(disbursed_amount)}"
        story.append(Paragraph(heading, head))
        if name == "Disbursed":
            story.append(table(
                [["Status", "Applications", "Amount disbursed"]]
                + [[stage, indian(n), rupees(amounts.get(stage, 0))]
                   for stage, n in rows],
                [85 * mm, 40 * mm, 40 * mm]))
        else:
            story.append(table([["Status", "Applications"]]
                               + [[stage, indian(n)] for stage, n in rows],
                               [125 * mm, 40 * mm]))
        if name == "Rejected" and marks["manual"]:
            story.append(Paragraph(
                f"The manual states total {indian(marks['manual'])}, or "
                f"{marks['manual_share'] * 100:.0f}%. Those are applications "
                f"a person declined, not the credit engine.", note))

    story.append(Paragraph("The two numbers that matter", head))
    story.append(table(
        [["", "Applications", "What it is"],
         ["Approved or beyond, no money released", indian(marks["approved"]),
          f"{marks['approved_states']} states, led by BRE_APPROVED"
          if marks["approved_states"] else "none"],
         ["Stopped at or before registration", indian(marks["early"]),
          "Never reached employment details"]],
        [70 * mm, 30 * mm, 65 * mm], text_last=True))

    return story


def write_pdf(path, story, title):
    doc = SimpleDocTemplate(str(path), pagesize=A4,
                            leftMargin=18 * mm, rightMargin=18 * mm,
                            topMargin=16 * mm, bottomMargin=16 * mm,
                            title=title)
    doc.build(story)
    return path


def build_pdf(path, brand, first, last, counts, amounts=None):
    return write_pdf(path, brand_story(brand, first, last, counts, amounts),
                     f"{brand} applications by status")


def selftest():
    assert indian(1171998) == "11,71,998", indian(1171998)
    assert indian(683) == "683" and indian(2271) == "2,271"

    for stage in ("HARD_REJECTED", "bre_manually_reject", "SOFT_REJECTED",
                  "KYC_MANUALLY_REJECT", "HARD_REJECT_ARCHIVE"):
        assert bucket(stage) == "Rejected", stage
    for stage in ("DISBURSED", "ACTIVE", "Settled"):
        assert bucket(stage) == "Disbursed", stage
    # a stage nobody has seen before must still be reported, not dropped
    for stage in ("PENDING", "SOMETHING_BRAND_NEW", "(no stage recorded)",
                  "WAIVE_OFF", "BRE_APPROVED"):
        assert bucket(stage) == "Open", stage

    counts = {"HARD_REJECTED": 10, "DISBURSED": 5, "PENDING": 85,
              "BRAND_NEW_STAGE": 1}
    buckets, totals, _ = split(counts)
    marks = highlights(buckets, totals)
    assert marks["early"] == 85, marks          # PENDING
    assert marks["approved"] == 0, marks
    assert marks["elsewhere"] == 1, marks       # the unknown stage
    assert marks["manual"] == 0, marks

    rich = {"MANUALLY_REJECT": 30, "HARD_REJECTED": 70, "BRE_APPROVED": 20,
            "SANCTION_COMPLETED": 5, "COMPLETE_REGISTRATION": 40,
            "DISBURSED": 10}
    buckets, totals, grand = split(rich)
    marks = highlights(buckets, totals)
    assert marks["approved"] == 25 and marks["approved_states"] == 2, marks
    assert marks["early"] == 40 and marks["elsewhere"] == 0, marks
    assert marks["manual"] == 30 and abs(marks["manual_share"] - 0.3) < 1e-9
    # a brand with nothing disbursed must still render, not divide by zero
    nothing = {"HARD_REJECTED": 4, "PENDING": 6}
    out = build_pdf(pathlib.Path("/tmp/_zero.pdf"), "Zero Brand",
                    dt.date(2026, 12, 1), dt.date(2026, 12, 4), nothing)
    assert out.exists()
    out.unlink()
    buckets, totals, grand = split(counts)
    assert grand == 101, grand
    assert totals == {"Disbursed": 5, "Rejected": 10, "Open": 86}, totals
    assert sum(len(v) for v in buckets.values()) == len(counts), buckets

    assert rupees(2015000) == "Rs 20,15,000", rupees(2015000)
    assert rupees(None) == "Rs 0" and rupees(1234.6) == "Rs 1,235"

    out = build_pdf(pathlib.Path("/tmp/_selftest.pdf"), "Test Brand",
                    dt.date(2026, 12, 1), dt.date(2026, 12, 4), counts,
                    {"DISBURSED": 500000, "HARD_REJECTED": 999})
    assert out.exists() and out.stat().st_size > 1200, out.stat().st_size
    out.unlink()
    print("PASS: every stage kept, buckets by name, PDF renders")


def main():
    if "--selftest" in sys.argv:
        selftest()
        return

    args = [a for a in sys.argv[1:] if not a.startswith("-")]
    if len(args) < 2:
        sys.exit("Usage: python status_report.py 2026-12-01 2026-12-04")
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

    made, problems, every_page = [], [], []
    for db in sorted(databases, key=lambda d: str(d["name"]).lower()):
        name = db["name"]
        kind = schema_of(db)
        if kind is None:
            print(f"{name:<26} schema not recognised")
            continue
        sql = (INHOUSE_COUNT if kind == "inhouse"
               else EIGHTBYTE_COUNT).format(**dates)
        started = time.monotonic()
        try:
            df = run_sql(s, db["id"], sql)
            if "stage" not in df.columns:
                raise RuntimeError("; ".join(str(c) for c in df.columns)[:200])
        except Exception as exc:
            problems.append((name, str(exc)[:140]))
            print(f"{name:<26} FAILED {str(exc)[:70]}")
            continue
        took = time.monotonic() - started

        counts = dict(zip(df["stage"], df["applications"]))
        amounts = (dict(zip(df["stage"], df["amount"]))
                   if "amount" in df.columns else {})
        total = int(sum(counts.values()))
        if not total:
            print(f"{name:<26} {kind:<8} no applications")
            continue
        story = brand_story(name, first, last, counts, amounts)
        if every_page:
            every_page.append(PageBreak())
        every_page.extend(story)
        path = outdir / f"{safe(name)}.pdf"
        title = f"{name} applications by status"
        try:
            write_pdf(path, list(story), title)
        except PermissionError:
            path = path.with_name(f"{safe(name)}_{dt.datetime.now():%H%M%S}.pdf")
            write_pdf(path, list(story), title)
        made.append(path)
        print(f"{name:<26} {kind:<8} {indian(total):>10} applications, "
              f"{len(counts):>2} stages {took:4.0f}s")

    if problems:
        print(f"\n{len(problems)} database(s) failed:")
        for name, why in problems:
            print(f"  {name:<26} {why}")
    if not made:
        sys.exit("No PDFs written.")

    # one book of the lot, a brand to a page, for reading straight through
    book = outdir / f"All_Brands_{span}.pdf"
    try:
        write_pdf(book, every_page, f"All brands, {first} to {last}")
    except PermissionError:
        book = book.with_name(f"{book.stem}_{dt.datetime.now():%H%M%S}.pdf")
        write_pdf(book, every_page, f"All brands, {first} to {last}")

    print(f"\n{len(made)} brand PDF(s) -> {outdir.resolve()}")
    print(f"all of them in one file -> {book.name}")


if __name__ == "__main__":
    main()
