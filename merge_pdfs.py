"""Join the per-brand PDFs already on disk into one file.

    python merge_pdfs.py "status report\\01-12-26_04-12-26"
    python merge_pdfs.py                 <- newest folder under "status report"
    python merge_pdfs.py --selftest

Nothing is re-queried: it only reads the PDFs that are there, in name order,
and writes All_Brands_<folder>.pdf beside them. An existing All_Brands file
is skipped, so running it twice does not nest the book inside itself.

Needs pypdf:

    python -m pip install pypdf
"""
import pathlib
import sys

try:
    from pypdf import PdfWriter
except ImportError:
    sys.exit("pypdf is missing. Run: python -m pip install pypdf")

HERE = pathlib.Path(__file__).resolve().parent
DEFAULT_ROOT = HERE / "status report"


def parts(folder):
    """Every PDF in the folder except a book written by an earlier run."""
    return sorted((p for p in folder.glob("*.pdf")
                   if not p.name.startswith("All_Brands")),
                  key=lambda p: p.name.lower())


def merge(folder, out=None):
    pdfs = parts(folder)
    if not pdfs:
        raise FileNotFoundError(f"No brand PDFs in {folder}")
    out = out or folder / f"All_Brands_{folder.name}.pdf"
    writer = PdfWriter()
    for pdf in pdfs:
        writer.append(str(pdf), outline_item=pdf.stem)  # a bookmark per brand
    try:
        with open(out, "wb") as handle:
            writer.write(handle)
    except PermissionError:
        out = out.with_name(f"{out.stem}_new.pdf")
        with open(out, "wb") as handle:
            writer.write(handle)
    return out, pdfs


def newest(root):
    folders = [p for p in root.iterdir() if p.is_dir()] if root.exists() else []
    if not folders:
        sys.exit(f"No date folder under {root}")
    return max(folders, key=lambda p: p.stat().st_mtime)


def selftest():
    import tempfile
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas
    from pypdf import PdfReader

    with tempfile.TemporaryDirectory() as tmp:
        folder = pathlib.Path(tmp) / "01-12-26_04-12-26"
        folder.mkdir()
        for name in ("Beta", "Alpha"):
            c = canvas.Canvas(str(folder / f"{name}.pdf"), pagesize=A4)
            c.drawString(60, 760, name)
            c.showPage()
            c.save()
        # a leftover book must not be swallowed into the new one
        (folder / "All_Brands_old.pdf").write_bytes(
            (folder / "Alpha.pdf").read_bytes())

        out, used = merge(folder)
        assert [p.stem for p in used] == ["Alpha", "Beta"], used
        reader = PdfReader(str(out))
        assert len(reader.pages) == 2, len(reader.pages)
        assert "Alpha" in reader.pages[0].extract_text()
        assert "Beta" in reader.pages[1].extract_text()
    print("PASS: merged in name order, old book skipped")


def main():
    if "--selftest" in sys.argv:
        selftest()
        return
    args = [a for a in sys.argv[1:] if not a.startswith("-")]
    folder = pathlib.Path(args[0]) if args else newest(DEFAULT_ROOT)
    if not folder.is_dir():
        sys.exit(f"Not a folder: {folder}")
    out, used = merge(folder)
    print(f"{len(used)} PDF(s) joined -> {out.resolve()}")


if __name__ == "__main__":
    main()
