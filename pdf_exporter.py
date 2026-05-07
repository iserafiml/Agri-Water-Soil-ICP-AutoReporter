"""
Converts a filled Excel report to PDF.

Strategy (in priority order):
  1. xlwings  — controls the running Excel engine directly; respects print
     areas and page setup exactly as configured in the workbook.
     Requires Excel + xlwings (both already used by report_filler).
  2. LibreOffice CLI — respects print areas; requires LibreOffice installed.
  3. macOS AppleScript (Microsoft Excel) — save-as-PDF via Excel AppleScript.
  4. reportlab fallback — plain-text table; no Excel formatting preserved.

Returns the Path of the generated PDF.
"""

import subprocess
import shutil
from pathlib import Path


_LIBREOFFICE_PATHS = [
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    "/usr/bin/soffice",
    "/usr/local/bin/soffice",
]


def export(xlsx_path: str | Path, output_dir: str | Path | None = None,
           data: dict | None = None, title: str = "Report") -> Path:
    """
    Convert `xlsx_path` to PDF.  `output_dir` defaults to the same folder
    as the Excel file.  `data` is only used by the reportlab fallback.
    """
    xlsx_path = Path(xlsx_path)
    output_dir = Path(output_dir) if output_dir else xlsx_path.parent
    output_dir.mkdir(parents=True, exist_ok=True)
    pdf_path = output_dir / (xlsx_path.stem + ".pdf")

    if _try_xlwings_pdf(xlsx_path, pdf_path):
        return pdf_path

    if _try_libreoffice(xlsx_path, output_dir, pdf_path):
        return pdf_path

    if _try_applescript(xlsx_path, pdf_path):
        return pdf_path

    print("[pdf_exporter] Falling back to reportlab plain-text PDF.")
    _reportlab_fallback(data or {}, pdf_path, title)
    return pdf_path


# ---------------------------------------------------------------------------
# Strategy 1: xlwings (Excel engine — respects print area / page setup)
# ---------------------------------------------------------------------------

def _try_xlwings_pdf(xlsx_path: Path, pdf_path: Path) -> bool:
    # Delete any existing PDF first — prevents "file in use" errors when
    # the previous PDF is still open in Preview or another viewer.
    if pdf_path.exists():
        try:
            pdf_path.unlink()
        except Exception as e:
            print(f"[pdf_exporter] Could not remove old PDF: {e}")

    app = None
    try:
        import xlwings as xw
        app = xw.App(visible=False, add_book=False)
        wb = app.books.open(str(xlsx_path.resolve()))
        wb.to_pdf(str(pdf_path))
        wb.close()
        if pdf_path.exists():
            print(f"[pdf_exporter] xlwings → {pdf_path}")
            return True
        print("[pdf_exporter] xlwings: to_pdf completed but PDF not found")
    except Exception as exc:
        print(f"[pdf_exporter] xlwings PDF failed: {exc}")
    finally:
        if app:
            try:
                app.quit()
            except Exception:
                pass
    return False


# ---------------------------------------------------------------------------
# Strategy 1: LibreOffice
# ---------------------------------------------------------------------------

def _find_libreoffice() -> str | None:
    if shutil.which("soffice"):
        return "soffice"
    for p in _LIBREOFFICE_PATHS:
        if Path(p).exists():
            return p
    return None


def _try_libreoffice(xlsx_path: Path, output_dir: Path, pdf_path: Path) -> bool:
    soffice = _find_libreoffice()
    if not soffice:
        return False
    if pdf_path.exists():
        try:
            pdf_path.unlink()
        except Exception:
            pass
    try:
        result = subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf",
             "--outdir", str(output_dir), str(xlsx_path)],
            capture_output=True, text=True, timeout=60,
        )
        if result.returncode == 0 and pdf_path.exists():
            print(f"[pdf_exporter] LibreOffice → {pdf_path}")
            return True
        print(f"[pdf_exporter] LibreOffice error: {result.stderr.strip()}")
    except Exception as exc:
        print(f"[pdf_exporter] LibreOffice exception: {exc}")
    return False


# ---------------------------------------------------------------------------
# Strategy 2: macOS AppleScript (opens Excel/Numbers, prints to PDF)
# ---------------------------------------------------------------------------

def _try_applescript(xlsx_path: Path, pdf_path: Path) -> bool:
    import platform
    if platform.system() != "Darwin":
        return False
    script = f'''
    tell application "Microsoft Excel"
        open POSIX file "{xlsx_path}"
        set wb to active workbook
        save wb as "{pdf_path}" file format (PDF file format)
        close wb saving no
    end tell
    '''
    try:
        result = subprocess.run(
            ["osascript", "-e", script],
            capture_output=True, text=True, timeout=60,
        )
        if result.returncode == 0 and pdf_path.exists():
            print(f"[pdf_exporter] AppleScript/Excel → {pdf_path}")
            return True
        print(f"[pdf_exporter] AppleScript stderr: {result.stderr.strip()}")
    except Exception as exc:
        print(f"[pdf_exporter] AppleScript exception: {exc}")
    return False


# ---------------------------------------------------------------------------
# Strategy 3: reportlab plain-text fallback
# ---------------------------------------------------------------------------

def _reportlab_fallback(data: dict, pdf_path: Path, title: str) -> None:
    from reportlab.lib.pagesizes import letter
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.lib.units import inch
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
    from reportlab.lib import colors

    doc = SimpleDocTemplate(str(pdf_path), pagesize=letter,
                            leftMargin=0.75 * inch, rightMargin=0.75 * inch,
                            topMargin=0.75 * inch, bottomMargin=0.75 * inch)
    styles = getSampleStyleSheet()
    story = []

    story.append(Paragraph(title, styles["Title"]))
    story.append(Spacer(1, 0.2 * inch))

    rows = [["Field", "Value"]]
    for k, v in data.items():
        rows.append([str(k), str(v) if v is not None else ""])

    table = Table(rows, colWidths=[3 * inch, 3.5 * inch])
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#4472C4")),
        ("TEXTCOLOR",  (0, 0), (-1, 0), colors.white),
        ("FONTNAME",   (0, 0), (-1, 0), "Helvetica-Bold"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#EBF3FB")]),
        ("GRID",       (0, 0), (-1, -1), 0.5, colors.grey),
        ("FONTSIZE",   (0, 0), (-1, -1), 9),
        ("PADDING",    (0, 0), (-1, -1), 4),
    ]))
    story.append(table)
    doc.build(story)
    print(f"[pdf_exporter] reportlab fallback → {pdf_path}")
