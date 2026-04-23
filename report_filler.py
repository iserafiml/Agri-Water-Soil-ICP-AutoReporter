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

import shutil
from datetime import date, datetime
from pathlib import Path

import openpyxl


# ---------------------------------------------------------------------------
# Public entry point
# ---------------------------------------------------------------------------

def fill(data: dict, mapping: dict,
         template_path: str | Path, output_path: str | Path,
         logo_path: str | Path | None = None) -> Path:
    """Write data values into cells, preserving template formulas and drawings."""
    try:
        return _fill_xlwings(data, mapping,
                             Path(template_path), Path(output_path),
                             Path(logo_path) if logo_path else None)
    except ImportError:
        print("[report_filler] xlwings not found; using openpyxl fallback")
    except Exception as exc:
        print(f"[report_filler] xlwings error ({exc}); using openpyxl fallback")
    return _fill_openpyxl(data, mapping,
                          Path(template_path), Path(output_path))


# ---------------------------------------------------------------------------
# Path 1: xlwings  (Excel engine — zero XML manipulation)
# ---------------------------------------------------------------------------

def _fill_xlwings(data: dict, mapping: dict,
                  template_path: Path, output_path: Path,
                  logo_path: Path | None) -> Path:
    import xlwings as xw                        # raises ImportError if absent

    if not template_path.exists():
        raise FileNotFoundError(f"Template not found: {template_path}")
    output_path.parent.mkdir(parents=True, exist_ok=True)

    cell_map = _build_cell_map(mapping)
    written, skipped = [], []

    app = xw.App(visible=False, add_book=False)
    try:
        wb = app.books.open(str(template_path.resolve()))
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

        # Replace template's first picture with the user logo (if provided)
        if logo_path and logo_path.exists():
            _replace_logo_xlwings(ws, logo_path)

        wb.save(str(output_path.resolve()))
        wb.close()
    finally:
        app.quit()

    if skipped:
        print(f"[report_filler] Skipped (no data): {skipped}")
    print(f"[report_filler] [xlwings] Wrote {len(written)} fields → {output_path}")
    return output_path


def _replace_logo_xlwings(ws, logo_path: Path) -> None:
    """Swap the first picture in the sheet for the user's logo at the same position."""
    try:
        pics = ws.pictures
        if len(pics) > 0:
            p = pics[0]
            left, top, w, h = p.left, p.top, p.width, p.height
            p.delete()
            ws.pictures.add(str(logo_path.resolve()),
                            name="Logo",
                            left=left, top=top, width=w, height=h)
        else:
            ws.pictures.add(str(logo_path.resolve()), name="Logo", left=0, top=0)
    except Exception as exc:
        print(f"[report_filler] Logo insertion skipped: {exc}")


# ---------------------------------------------------------------------------
# Path 2: openpyxl fallback  (no zip manipulation — safe but limited)
# ---------------------------------------------------------------------------

def _fill_openpyxl(data: dict, mapping: dict,
                   template_path: Path, output_path: Path) -> Path:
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

    wb.save(output_path)
    wb.close()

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
