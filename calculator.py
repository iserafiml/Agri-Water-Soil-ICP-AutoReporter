"""
Full data pipeline:

  1. Detect input source type (ICP CSV vs generic Excel).
  2. For ICP CSV: correction already done; apply extraction factor + key mapping.
     For generic Excel: run icp_corrector on original/diluted column pairs.
  3. Add manual inputs (pH, EC, Temperature, etc.) — override raw data.
  4. Derive missing meq/L ↔ ppm values.
  5. Calculate pHc (Doneen lookup table).
  6. Calculate LSI (Langelier lookup table) if temperature provided.

Returns a flat {field_key: value} dict ready for report_filler.
"""

from __future__ import annotations

import json
from pathlib import Path

import icp_corrector
import lookup_tables


_EW: dict[str, float] = {
    "Ca":   20.04, "Mg":   12.15, "K":  39.10, "Na": 22.99,
    "HCO3": 61.02, "CO3":  30.00, "SO4": 48.03,
    "Cl":   35.45, "NO3":  62.00, "PO4": 31.67,
}


# ---------------------------------------------------------------------------
# Public entry point
# ---------------------------------------------------------------------------

def process(raw: dict, mapping: dict,
            manual_inputs: dict | None = None) -> dict:
    """
    Parameters
    ----------
    raw           : output of data_parser.parse()
    mapping       : loaded mapping JSON
    manual_inputs : values typed in the GUI (overrides raw data)

    Returns
    -------
    Flat dict {field_key: value} ready for report_filler.fill()
    """
    manual_inputs  = manual_inputs or {}
    result: dict   = {}
    icp_log: dict  = {}
    icp_log_struct: dict = {}

    # ── Detect source type ────────────────────────────────────────────────
    is_icp_csv = "_icp_log" in raw   # set by icp_csv_parser

    if is_icp_csv:
        icp_log        = raw.pop("_icp_log", {})
        icp_log_struct = raw.pop("_icp_log_structured", {})
        result.update(_apply_icp_csv(raw, mapping))
    else:
        # Generic Excel with original/diluted column pairs
        icp_section = mapping.get("icp_elements", {})
        _clean = {k: v for k, v in icp_section.items()
                  if not k.startswith("_")}
        if _clean:
            corrected      = icp_corrector.correct_all(raw, _clean)
            icp_log        = corrected.pop("_icp_log", {})
            icp_log_struct = {}
            result.update(corrected)

        # Direct field mapping (non-ICP fields)
        for key, cfg in _flatten_mapping(mapping).items():
            if key in result:
                continue
            raw_field = cfg.get("raw_field")
            if raw_field:
                val = raw.get(raw_field)
                if val is not None:
                    result[key] = val

    # ── Manual inputs override ────────────────────────────────────────────
    for k, v in manual_inputs.items():
        if v not in (None, ""):
            result[k] = v

    # ── Alkalinity → HCO3_CO3_ppm sync (water reports) ───────────────────
    # User enters alkalinity as CaCO3; treat same value as HCO3+CO3 ppm
    if _num(result.get("Alkalinity_ppm")) is not None and result.get("HCO3_CO3_ppm") is None:
        result["HCO3_CO3_ppm"] = result["Alkalinity_ppm"]

    # ── meq/L ↔ ppm derivation ───────────────────────────────────────────
    ion_pairs = [
        ("Ca_meqL",       "Ca_ppm",       "Ca"),
        ("Mg_meqL",       "Mg_ppm",       "Mg"),
        ("K_meqL",        "K_ppm",        "K"),
        ("Na_meqL",       "Na_ppm",       "Na"),
        ("HCO3_CO3_meqL", "HCO3_CO3_ppm", "HCO3"),
        ("PO4_meqL",      "PO4_ppm",      "PO4"),
        ("SO4_meqL",      "SO4_ppm",      "SO4"),
        ("NO3_meqL",      "NO3_ppm",      "NO3"),
        ("Cl_meqL",       "Cl_ppm",       "Cl"),
    ]
    for meq_key, ppm_key, ion in ion_pairs:
        meq = _num(result.get(meq_key))
        ppm = _num(result.get(ppm_key))
        ew  = _EW[ion]
        if meq is not None and ppm is None:
            result[ppm_key] = round(meq * ew, 3)
        elif ppm is not None and meq is None:
            result[meq_key] = round(ppm / ew, 4)

    # ── pHc (Doneen lookup table) ─────────────────────────────────────────
    ca   = _num(result.get("Ca_meqL"))
    mg   = _num(result.get("Mg_meqL"))
    na   = _num(result.get("Na_meqL"))
    hco3 = _num(result.get("HCO3_CO3_meqL"))

    if all(v is not None for v in (ca, mg, na, hco3)):
        result.setdefault("pHc", lookup_tables.calc_phc(ca, mg, na, hco3))

    # ── Adjusted SAR (Doneen formula, requires pHc) ───────────────────────
    phc = _num(result.get("pHc"))
    if phc is not None and all(v is not None for v in (na, ca, mg)):
        result.setdefault(
            "Adjusted_SAR",
            lookup_tables.calc_adjusted_sar_doneen(na, ca, mg, phc),
        )

    # ── LSI (Langelier lookup table) ──────────────────────────────────────
    ph       = _num(result.get("PH"))
    temp_f   = _num(result.get("Temperature_F"))
    ca_ppm   = _num(result.get("Ca_ppm"))
    hco3_ppm = _num(result.get("HCO3_CO3_ppm"))

    alk_caco3 = _num(result.get("Alkalinity_ppm"))
    if alk_caco3 is not None:
        alk_caco3 = lookup_tables.hco3_ppm_to_alkalinity(alk_caco3)
    elif hco3_ppm is not None:
        alk_caco3 = lookup_tables.hco3_ppm_to_alkalinity(hco3_ppm)

    ca_hardness = lookup_tables.ca_ppm_to_hardness(ca_ppm) if ca_ppm else None

    tds = _num(result.get("TDS"))
    if tds is None:
        # Derive from EC when TDS is not directly available (1 dS/m ≈ 640 mg/L)
        ec = _num(result.get("EC"))
        if ec is not None:
            tds = round(ec * 640, 1)

    if all(v is not None for v in (ph, temp_f, ca_hardness, alk_caco3, tds)):
        lsi = lookup_tables.calc_lsi(ph, temp_f, ca_hardness, alk_caco3, tds)
        lsi_val = lsi["lsi"]
        if lsi_val > 0.3:
            lsi_status = "Scale Tendency"
        elif lsi_val < -0.3:
            lsi_status = "Corrosive"
        else:
            lsi_status = "Balanced"
        result.update({
            "LSI":              lsi_val,
            "LSI_TF":           lsi["tf"],
            "LSI_CF":           lsi["cf"],
            "LSI_AF":           lsi["af"],
            "LSI_TDSF":         lsi["tdsf"],
            "LSI_interpretation": lsi["interpretation"],
            "LSI_status":       lsi_status,
        })

    result["_icp_log"]            = icp_log
    result["_icp_log_structured"] = icp_log_struct
    return result


# ---------------------------------------------------------------------------
# ICP CSV → field key mapping
# ---------------------------------------------------------------------------

def _apply_icp_csv(raw: dict, mapping: dict) -> dict:
    """
    Map element symbols (from icp_csv_parser) to report field keys.
    Applies extraction_factor (e.g. ×10 for soil Mehlich-3 mg/kg).
    Skips "nd" values (not detected) — they are passed through as "nd".
    """
    result = {}
    icp_section = mapping.get("icp_elements", {})

    for elem, cfg in icp_section.items():
        if elem.startswith("_"):
            continue
        target = cfg.get("target_key")
        factor = float(cfg.get("extraction_factor", 1))
        if not target:
            continue

        raw_val = raw.get(elem)
        if raw_val is None:
            continue
        if raw_val == "nd":
            result[target] = "nd"
        else:
            try:
                result[target] = round(float(raw_val) * factor, 4)
            except (TypeError, ValueError):
                result[target] = raw_val

    # Also pass through non-ICP direct-mapped fields
    all_fields = _flatten_mapping(mapping)
    for key, cfg in all_fields.items():
        if key in result:
            continue
        raw_field = cfg.get("raw_field")
        if raw_field:
            val = raw.get(raw_field)
            if val is not None:
                result[key] = val

    return result


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _flatten_mapping(mapping: dict) -> dict:
    result = {}
    for section_val in mapping.values():
        if isinstance(section_val, dict):
            for key, cfg in section_val.items():
                if isinstance(cfg, dict) and "raw_field" in cfg:
                    result[key] = cfg
    return result


def _num(val) -> float | None:
    if val is None:
        return None
    try:
        return float(val)
    except (TypeError, ValueError):
        return None


def load_mapping(path: str | Path) -> dict:
    with open(path, encoding="utf-8") as f:
        return json.load(f)
