"""
Fills data cells in an Excel template and saves the result.

Primary path  — xlwings (preferred):
  Opens the template through the real Excel engine.  Drawings, logos, charts,
  and formula recalculation are handled natively by Excel; no XML is touched.

Fallback path — openpyxl:
  Used automatically if xlwings / Excel is unavailable.  Produces a valid
  file; formula cells will need one manual Cmd+= to refresh cached values,
  and template drawings may show an "unrelated content" repair notice.

Usage:
    output_path = fill(data, mapping, template_path, output_path, logo_path=None)
"""

import io
import shutil
import zipfile
from datetime import date, datetime
from pathlib import Path

import openpyxl


# ---------------------------------------------------------------------------
# Public entry point
# ---------------------------------------------------------------------------

def fill(data: dict, mapping: dict,
         template_path: str | Path, output_path: str | Path,
         logo_path: str | Path | None = None,
         bacteria_photo_path: str | Path | None = None) -> Path:
    """Write data values into cells, preserving template formulas and drawings."""
    bact = Path(bacteria_photo_path) if bacteria_photo_path else None
    try:
        return _fill_xlwings(data, mapping,
                             Path(template_path), Path(output_path),
                             Path(logo_path) if logo_path else None,
                             bact)
    except ImportError:
        print("[report_filler] xlwings not found; using openpyxl fallback")
    except Exception as exc:
        print(f"[report_filler] xlwings error ({exc}); using openpyxl fallback")
    return _fill_openpyxl(data, mapping,
                          Path(template_path), Path(output_path),
                          Path(logo_path) if logo_path else None,
                          bact)


# ---------------------------------------------------------------------------
# Path 1: xlwings  (Excel engine — zero XML manipulation)
# ---------------------------------------------------------------------------

def _fill_xlwings(data: dict, mapping: dict,
                  template_path: Path, output_path: Path,
                  logo_path: Path | None,
                  bacteria_photo_path: Path | None = None) -> Path:
    import xlwings as xw                        # raises ImportError if absent

    if not template_path.exists():
        raise FileNotFoundError(f"Template not found: {template_path}")
    output_path.parent.mkdir(parents=True, exist_ok=True)

    # Copy template → output BEFORE opening with xlwings.
    # Opening the copy and saving in-place (Save, not Save As) preserves modern
    # chart formats (chartEx / xl/metadata.xml) that Excel silently strips when
    # performing a Save-As to a new location — which is what causes the LSI
    # gauge needle to disappear whenever the output folder is changed.
    shutil.copy2(template_path, output_path)

    cell_map = _build_cell_map(mapping)
    written, skipped = [], []

    app = xw.App(visible=False, add_book=False)
    try:
        wb = app.books.open(str(output_path.resolve()))   # open the copy, not the template
        ws = wb.sheets[0]

        for key, field_cfg in cell_map.items():
            value = data.get(key)
            if value is None:
                skipped.append(key)
                continue
            cell_addr = field_cfg["cell"]
            prefix    = field_cfg.get("prefix") or ""
            coerced   = prefix + str(value) if prefix else _coerce_value(value)
            try:
                ws[cell_addr].value = coerced
                written.append((key, cell_addr, coerced))
            except Exception as exc:
                skipped.append(f"{key}({cell_addr}): {exc}")

        if bacteria_photo_path and bacteria_photo_path.exists():
            _insert_bacteria_photo_xlwings(ws, bacteria_photo_path)

        wb.save(str(output_path.resolve()))
        wb.close()
    finally:
        app.quit()

    # Replace cell-image logo (Rich Value stored in xl/media/image1.png) — safe zip media swap
    if logo_path and logo_path.exists():
        _replace_logo_media(output_path, logo_path)

    if skipped:
        print(f"[report_filler] Skipped (no data): {skipped}")
    print(f"[report_filler] [xlwings] Wrote {len(written)} fields → {output_path}")
    return output_path


def _replace_logo_media(output_path: Path, logo_path: Path) -> None:
    """
    Replace xl/media/image1.png in the saved xlsx with the user's logo.

    The water template stores its logo as an Excel 365 'cell image' (Rich Value)
    whose actual bytes live at xl/media/image1.png.  ws.pictures is blind to this
    type of image, so the only reliable approach is a direct media-file swap after
    xlwings has already saved the workbook.  Only the PNG bytes change; all XML
    relationships and cell references stay intact.
    """
    print(f"[report_filler] DEBUG: logo path = {logo_path}")
    try:
        from PIL import Image as PILImage

        # Convert logo to PNG bytes (Rich Value slot always holds a PNG)
        with PILImage.open(str(logo_path)) as img:
            if img.mode not in ("RGB", "RGBA"):
                img = img.convert("RGBA")
            buf = io.BytesIO()
            img.save(buf, format="PNG")
            logo_png = buf.getvalue()

        # Verify the target slot exists in the saved file
        with zipfile.ZipFile(output_path, "r") as zf:
            if "xl/media/image1.png" not in zf.namelist():
                print("[report_filler] image1.png slot not found — skipping logo swap")
                return

        # Swap image1.png, copy all other entries unchanged
        tmp = output_path.with_suffix(".logo_tmp.xlsx")
        with zipfile.ZipFile(output_path, "r") as src:
            with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as dst:
                for name in src.namelist():
                    dst.writestr(name,
                                 logo_png if name == "xl/media/image1.png"
                                 else src.read(name))
        tmp.replace(output_path)
        print("[report_filler] Logo media swapped successfully")

    except Exception as exc:
        print(f"[report_filler] Logo media swap failed: {exc}")


def _insert_bacteria_photo_xlwings(ws, photo_path: Path) -> None:
    """
    Embed bacteria photo as a floating picture anchored to cell B38.
    Sizes the picture to fill the merged cell area exactly.
    """
    try:
        rng   = ws.range("B38")
        merge = rng.merge_area          # full merged range (e.g. B38:H45)
        left   = merge.left
        top    = merge.top
        width  = merge.width
        height = merge.height
        ws.pictures.add(
            str(photo_path),
            name="BacteriaPhoto",
            update=True,
            left=left,
            top=top,
            width=width,
            height=height,
        )
        print("[report_filler] Bacteria photo embedded at B38 (xlwings)")
    except Exception as exc:
        print(f"[report_filler] Bacteria photo (xlwings) failed: {exc}")


def _insert_bacteria_photo_openpyxl(ws, photo_path: Path) -> None:
    """
    Embed bacteria photo anchored to B38 via openpyxl.
    Resizes the image proportionally to fit within 360×270 pt.
    """
    try:
        from openpyxl.drawing.image import Image as OXLImage
        from PIL import Image as PILImage

        MAX_W, MAX_H = 360, 270
        with PILImage.open(str(photo_path)) as pil_img:
            pil_img.thumbnail((MAX_W, MAX_H))
            buf = io.BytesIO()
            pil_img.save(buf, format="PNG")
            buf.seek(0)

        xl_img = OXLImage(buf)
        xl_img.anchor = "B38"
        ws.add_image(xl_img)
        print("[report_filler] Bacteria photo embedded at B38 (openpyxl)")
    except Exception as exc:
        print(f"[report_filler] Bacteria photo (openpyxl) failed: {exc}")


# ---------------------------------------------------------------------------
# Path 2: openpyxl fallback  (no zip manipulation — safe but limited)
# ---------------------------------------------------------------------------

def _fill_openpyxl(data: dict, mapping: dict,
                   template_path: Path, output_path: Path,
                   logo_path: Path | None = None,
                   bacteria_photo_path: Path | None = None) -> Path:
    if not template_path.exists():
        raise FileNotFoundError(f"Template not found: {template_path}")
    output_path.parent.mkdir(parents=True, exist_ok=True)

    shutil.copy2(template_path, output_path)
    wb = openpyxl.load_workbook(output_path, keep_links=False)
    ws = wb.active

    cell_map = _build_cell_map(mapping)
    written, skipped = [], []

    for key, field_cfg in cell_map.items():
        value = data.get(key)
        if value is None:
            skipped.append(key)
            continue
        cell_addr = field_cfg["cell"]
        prefix    = field_cfg.get("prefix") or ""
        coerced   = prefix + str(value) if prefix else _coerce_value(value)
        try:
            ws[cell_addr] = coerced
            written.append((key, cell_addr, coerced))
        except Exception as exc:
            skipped.append(f"{key}({cell_addr}): {exc}")

    if bacteria_photo_path and bacteria_photo_path.exists():
        _insert_bacteria_photo_openpyxl(ws, bacteria_photo_path)

    wb.save(output_path)
    wb.close()

    if logo_path and logo_path.exists():
        _replace_logo_media(output_path, logo_path)

    if skipped:
        print(f"[report_filler] Skipped (no data): {skipped}")
    print(f"[report_filler] [openpyxl] Wrote {len(written)} fields → {output_path}")
    return output_path


# ---------------------------------------------------------------------------
# Shared helpers
# ---------------------------------------------------------------------------

def _build_cell_map(mapping: dict) -> dict:
    """Flatten nested mapping sections into {key: {"cell": addr, "prefix": …}}."""
    result = {}
    for section_val in mapping.values():
        if not isinstance(section_val, dict):
            continue
        for key, cfg in section_val.items():
            if isinstance(cfg, dict) and "cell" in cfg:
                result[key] = {"cell": cfg["cell"], "prefix": cfg.get("prefix")}
    return result


def _coerce_value(val):
    """Convert date strings to date objects; leave numbers and other strings."""
    if isinstance(val, (date, datetime)):
        return val
    if isinstance(val, str):
        for fmt in ("%m/%d/%Y", "%Y-%m-%d", "%d/%m/%Y"):
            try:
                return datetime.strptime(val, fmt).date()
            except ValueError:
                pass
    return val
