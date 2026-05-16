"""
Parser for ICP-OES CSV exports (PerkinElmer / Syngistix format).

CSV structure:
  Row 1:  "Worksheet exported from: ..."
  Row 2:  "Instrument name", ""
  Row 3:  "Software version", ...
  Row 4:  "Firmware version", ...
  Rows 5-6: blank
  Row 7:  "Label","Rack:Tube","Type","Date Time","Element","Element Label",
           "Flags","Unadjusted Data","Concentration","Unit", ...
  Rows 8+: one row per (sample × wavelength × element)

Key conventions:
  - Sample label "{name}"     = undiluted original solution
  - Sample label "{name}*N"   = N× diluted solution (N is parsed from the label)
  - Flags column: "" = normal, "u" = under detection, "o" = over range
  - Concentration: numeric string | "Uncal" | "####" (all non-numeric = invalid)

Wavelength selection (per element):
  Score each wavelength by how useful its original+diluted pair is:
    3  — both original and diluted are valid numeric (ideal for ratio check)
    2  — original over-range ("o") AND diluted is valid  (scale diluted × N)
    1  — original valid AND diluted below detection ("u") (use original directly)
    0  — at least one side is "Uncal"/"####" (useless)
  Ties broken by which side has no flag.

Correction logic (per chosen wavelength):
  Case A: original is "o", diluted is valid → value = diluted × N
  Case B: both valid, ratio within 5% of N  → value = original
  Case C: both valid, ratio deviated > 5%   → background correction
              x = (original − diluted) / (1 − 1/N)
  Case D: diluted is "u" (below detection)  → value = original  (no correction)
  Case E: all readings invalid or all "u"   → value = "nd"

Method blank subtraction:
  If blank_values dict is provided to parse(), each element's blank concentration
  is subtracted from orig_conc and dil_conc (clamped to 0) before correction.
  Use parse_blank() to extract blank concentrations from a separate blank CSV.
"""

from __future__ import annotations

import csv
import math
import re
from pathlib import Path


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

def is_icp_csv(file_path: str | Path) -> bool:
    """Return True if the file looks like an ICP-OES CSV export."""
    try:
        with open(file_path, "r", encoding="utf-8-sig", errors="replace") as f:
            first = f.readline()
        return "Worksheet exported from" in first or ".esws" in first
    except Exception:
        return False


def parse(file_path: str | Path,
          blank_values: dict[str, float] | None = None,
          tolerance: float = 0.05) -> dict:
    """
    Parse and correct an ICP-OES CSV file.

    The dilution factor is auto-detected from the diluted sample label
    (e.g. "Sample*10" → 10, "Sample*100" → 100).

    Parameters
    ----------
    file_path    : path to PerkinElmer Syngistix CSV
    blank_values : per-element method blank concentrations from parse_blank().
                   Subtracted from both orig and dil before correction.
    tolerance    : acceptable ratio deviation for "direct" case (default 5%)

    Returns
    -------
    Flat dict {element_symbol: corrected_ppm_or_"nd", "_icp_log": {...}}

    Values are concentration in the *solution as measured* (ppm).
    For soil Mehlich-3 reports, the caller must multiply by the
    extraction factor (typically 10) to convert to mg/kg.
    """
    blank_values = blank_values or {}
    rows = _read_data_rows(file_path)
    orig_label, dil_label, dilution_factor = _identify_sample_pair(rows)
    grouped = _group(rows, orig_label, dil_label)

    # Preferred wavelength overrides: keep only the specified wavelength when
    # it is present in the data.  Na 588.995 is used because 589.592 saturates
    # at typical sample concentrations and yields falsely low readings.
    _WL_PREFERRED: dict[str, str] = {
        "Na": "588.995",
    }
    for _elem, _wl in _WL_PREFERRED.items():
        if _elem in grouped and _wl in grouped[_elem]:
            grouped[_elem] = {_wl: grouped[_elem][_wl]}

    result: dict     = {}
    log: dict        = {}
    log_struct: dict = {}

    for elem, wavelengths in sorted(grouped.items()):
        wl, data, score = _best_wavelength(wavelengths)
        if score == 0:
            result[elem] = "nd"
            log[elem] = f"wl={wl}: all readings invalid → nd"
            log_struct[elem] = {
                "wl": wl, "orig": None, "dil": None,
                "value": "nd", "method": "nd",
            }
            continue

        orig_conc = data.get("orig_conc")
        orig_flag = data.get("orig_flag", "")
        dil_conc  = data.get("dil_conc")
        dil_flag  = data.get("dil_flag", "")

        # Method blank subtraction (clamp to 0)
        blank_orig = blank_values.get(elem, 0.0)
        blank_dil  = blank_orig / dilution_factor
        if isinstance(orig_conc, float):
            orig_conc = max(orig_conc - blank_orig, 0.0)
        if isinstance(dil_conc, float):
            dil_conc = max(dil_conc - blank_dil, 0.0)

        value, method = _correct(
            orig_conc, orig_flag,
            dil_conc,  dil_flag,
            dilution_factor, tolerance,
        )
        result[elem] = value
        log[elem] = (
            f"wl={wl}  orig={orig_conc}[{orig_flag}]  "
            f"dil={dil_conc}[{dil_flag}]  → {method}  value={value}"
        )
        log_struct[elem] = {
            "wl":    wl,
            "orig":  orig_conc,
            "dil":   dil_conc,
            "value": value,
            "method": method,
        }

    result["_icp_log"]            = log
    result["_icp_log_structured"] = log_struct
    return result


def parse_blank(file_path: str | Path) -> dict[str, float]:
    """
    Parse a method blank CSV (same PerkinElmer format) and return
    {element_symbol: concentration} using the best available wavelength.

    The blank label is the first non-diluted sample found in the file
    (i.e. no '*' in the label).  If all labels contain '*', the first
    label is used as-is.
    """
    rows = _read_data_rows(file_path)
    labels: list[str] = list({r["Label"] for r in rows if r.get("Label")})
    non_dil = [l for l in labels if "*" not in l]
    blank_label = sorted(non_dil)[0] if non_dil else sorted(labels)[0]

    # Collect per-element, per-wavelength readings for the blank label
    grouped: dict[str, dict[str, float | None]] = {}
    for row in rows:
        if row.get("Label") != blank_label:
            continue
        elem    = row.get("Element Label", "").strip()
        wl_full = row.get("Element", "").strip()
        conc    = _parse_conc(row.get("Concentration", ""))
        flag    = row.get("Flags", "").strip()
        if not elem or not wl_full:
            continue
        parts = wl_full.split(" ", 1)
        wl = parts[1] if len(parts) == 2 else wl_full
        if elem not in grouped:
            grouped[elem] = {}
        # Prefer non-flagged readings; last valid wins per wavelength
        if conc is not None and "u" not in flag:
            grouped[elem][wl] = conc

    # Pick best wavelength per element (highest valid concentration value)
    blanks: dict[str, float] = {}
    for elem, wl_map in grouped.items():
        if wl_map:
            best = max(wl_map.values())
            blanks[elem] = best

    return blanks


# ---------------------------------------------------------------------------
# CSV reading
# ---------------------------------------------------------------------------

def _read_data_rows(file_path: str | Path) -> list[dict]:
    """
    Read the CSV, locate the 'Label' header row, and return
    all subsequent rows as list-of-dicts.
    """
    path = Path(file_path)
    with open(path, "r", encoding="utf-8-sig", errors="replace", newline="") as f:
        raw = list(csv.reader(f))

    # Find header row (first row where first cell == "Label")
    header_idx = None
    for i, row in enumerate(raw):
        if row and row[0].strip().strip('"') == "Label":
            header_idx = i
            break

    if header_idx is None:
        raise ValueError("Could not find 'Label' header row in ICP CSV.")

    headers = [c.strip().strip('"') for c in raw[header_idx]]
    data_rows = []
    for row in raw[header_idx + 1:]:
        if not row or not row[0].strip():
            continue
        rec = {}
        for i, h in enumerate(headers):
            rec[h] = row[i].strip().strip('"') if i < len(row) else ""
        data_rows.append(rec)

    return data_rows


# ---------------------------------------------------------------------------
# Sample identification
# ---------------------------------------------------------------------------

def _identify_sample_pair(rows: list[dict]) -> tuple[str, str, float]:
    """
    Find the original and diluted sample labels and auto-detect the
    dilution factor from the label (e.g. "Sample*100" → 100.0).

    Returns (original_label, diluted_label, dilution_factor).
    """
    labels: set[str] = {r["Label"] for r in rows if r.get("Label")}

    dil_labels  = {l for l in labels if "*" in l}
    orig_labels = labels - dil_labels

    if not dil_labels:
        raise ValueError(
            "Cannot find a diluted sample label (expected a label containing '*')."
        )
    if not orig_labels:
        raise ValueError("Cannot find an undiluted sample label.")

    orig_label = sorted(orig_labels)[0]
    dil_label  = sorted(dil_labels)[0]

    # Auto-detect dilution factor from the '*N' suffix
    m = re.search(r"\*(\d+(?:\.\d+)?)", dil_label)
    dilution_factor = float(m.group(1)) if m else 10.0

    return orig_label, dil_label, dilution_factor


# ---------------------------------------------------------------------------
# Grouping
# ---------------------------------------------------------------------------

def _group(rows: list[dict],
           orig_label: str,
           dil_label:  str) -> dict[str, dict[str, dict]]:
    """
    Returns: {element_label: {wavelength: {orig_conc, orig_flag, dil_conc, dil_flag}}}
    """
    grouped: dict[str, dict[str, dict]] = {}

    for row in rows:
        label   = row.get("Label", "")
        elem    = row.get("Element Label", "").strip()
        wl_full = row.get("Element", "").strip()    # e.g. "Ca 393.366"
        flag    = row.get("Flags", "").strip()
        conc    = row.get("Concentration", "").strip()

        if not elem or not wl_full:
            continue
        # wavelength as string (after space)
        parts = wl_full.split(" ", 1)
        wl = parts[1] if len(parts) == 2 else wl_full

        if elem not in grouped:
            grouped[elem] = {}
        if wl not in grouped[elem]:
            grouped[elem][wl] = {}

        if label == orig_label:
            grouped[elem][wl]["orig_conc"] = _parse_conc(conc)
            grouped[elem][wl]["orig_flag"] = flag
        elif label == dil_label:
            grouped[elem][wl]["dil_conc"]  = _parse_conc(conc)
            grouped[elem][wl]["dil_flag"]  = flag

    return grouped


# ---------------------------------------------------------------------------
# Wavelength selection
# ---------------------------------------------------------------------------

def _best_wavelength(
    wavelengths: dict[str, dict]
) -> tuple[str, dict, int]:
    """
    Score each wavelength and return (best_wl, data_dict, score).
    Score meanings — see module docstring.
    """
    best_wl    = None
    best_data  = {}
    best_score = -1

    for wl, data in wavelengths.items():
        oc = data.get("orig_conc")
        of = data.get("orig_flag", "")
        dc = data.get("dil_conc")
        df = data.get("dil_flag", "")

        orig_valid = isinstance(oc, float)
        dil_valid  = isinstance(dc, float)
        orig_over  = "o" in of
        dil_under  = "u" in df

        if orig_valid and not orig_over and dil_valid and not dil_under:
            score = 3
        elif orig_over and dil_valid and not dil_under:
            score = 2
        elif orig_valid and not orig_over and dil_under:
            score = 1
        elif dil_valid and not dil_under:
            score = 1
        else:
            score = 0

        if score > best_score:
            best_score = score
            best_wl    = wl
            best_data  = data

    return best_wl or list(wavelengths.keys())[0], best_data, best_score


# ---------------------------------------------------------------------------
# Correction
# ---------------------------------------------------------------------------

def _correct(
    orig_conc, orig_flag: str,
    dil_conc,  dil_flag:  str,
    dilution_factor: float = 10.0,
    tolerance:       float = 0.05,
) -> tuple[float | str, str]:
    """
    Apply ICP correction.  Returns (value, method_description).
    value is float or "nd".
    """
    orig_valid = isinstance(orig_conc, float)
    dil_valid  = isinstance(dil_conc,  float)
    orig_over  = "o" in orig_flag
    orig_under = "u" in orig_flag
    dil_under  = "u" in dil_flag

    # Case E: nothing usable
    if not orig_valid and not dil_valid:
        return "nd", "both_invalid"

    # Case E: original under-detection and diluted also useless
    if orig_under and (not dil_valid or dil_under):
        return "nd", "below_detection"

    # Case A: original over-range → scale diluted
    if orig_over and dil_valid and not dil_under:
        val = round(dil_conc * dilution_factor, 4)
        return val, f"orig_over_range → diluted×{dilution_factor:.0f}"

    # Case D: diluted below detection → use original directly
    if orig_valid and not orig_over and not orig_under and dil_under:
        return round(orig_conc, 4), "diluted_below_det → use_original"

    # Both valid and usable
    if orig_valid and not orig_over and not orig_under and dil_valid and not dil_under:
        if dil_conc == 0:
            return round(orig_conc, 4), "diluted_zero → use_original"

        ratio = orig_conc / dil_conc
        deviation = abs(ratio - dilution_factor) / dilution_factor

        if deviation <= tolerance:
            return round(orig_conc, 4), f"ratio={ratio:.2f} ≈ {dilution_factor:.0f} → direct"

        # Background correction: x + n = orig, (x/N) + n = dil → x = (orig−dil)/(1−1/N)
        x = (orig_conc - dil_conc) / (1 - 1 / dilution_factor)
        n = orig_conc - x
        x = max(x, 0.0)
        return round(x, 4), (
            f"ratio={ratio:.2f} ≠ {dilution_factor:.0f} → bg_correction "
            f"x={x:.4f} n={n:.4f}"
        )

    # Fallback: use whichever side is available
    if dil_valid and not dil_under:
        return round(dil_conc * dilution_factor, 4), "fallback_diluted_scaled"
    return round(orig_conc, 4), "fallback_orig"


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _parse_conc(s: str) -> float | None:
    """
    Convert concentration string to float.
    Returns None for "Uncal", "####", empty, or un-parseable strings.
    """
    s = s.strip()
    if not s or s in ("Uncal", "####") or s.startswith("####"):
        return None
    try:
        return float(s)
    except ValueError:
        return None
