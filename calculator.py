"""
Full data pipeline:

  1. Detect input source type (ICP CSV vs generic Excel).
  2. For ICP CSV: correction already done; apply extraction factor + key mapping.
     For generic Excel: run icp_corrector on original/diluted column pairs.
  3. Add manual inputs (pH, EC, Temperature, etc.) — override raw data.
  4. Derive missing meq/L ↔ ppm values.
  5. Calculate pHc (Doneen lookup table).
  6. Calculate LSI (Langelier lookup table) if temperature provided.
  7. For soil reports: calculate SE meq/L, SAR, gypsum requirement, Al toxicity.

Returns a flat {field_key: value} dict ready for report_filler.
"""

from __future__ import annotations

import json
import math
import re
from pathlib import Path

import icp_corrector
import lookup_tables

# Matches: "nd", "ND", "bdl", "n.d.", "n/d", "<0.01", "< 5", "<DL", etc.
_ND_PATTERN = re.compile(r'^\s*(nd|bdl|n\.d\.|n/d|<\s*\S+)\s*$', re.IGNORECASE)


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
    raw           : output of data_parser.parse() or data_parser.parse_soil()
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
        # Carry SE ICP logs separately so GUI can show them
        result["_se_icp_log"]            = raw.pop("_se_icp_log", {})
        result["_se_icp_log_structured"] = raw.pop("_se_icp_log_structured", {})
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

    # ── Normalize nd / ND / <* / empty → 0.0 for numeric fields ─────────
    # Applies to any key whose suffix indicates a numeric concentration or
    # measurement.  Prevents "nd" strings from breaking downstream float math.
    _NUMERIC_SUFFIXES = ("_ppm", "_meqL", "_mgkg", "_pct", "_NTU", "_mV")
    for _k, _v in list(result.items()):
        if not isinstance(_v, str):
            continue
        if not any(_k.endswith(_s) for _s in _NUMERIC_SUFFIXES):
            continue
        _s = _v.strip()
        if not _s or _ND_PATTERN.match(_s):
            result[_k] = 0.0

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

    # ── Report-type-specific calculations ────────────────────────────────
    report_type = mapping.get("report_type", "")
    if report_type == "soil":
        result = _process_soil(result)
    elif report_type == "wastewater":
        result = _process_wastewater(result)

    result["_icp_log"]            = icp_log
    result["_icp_log_structured"] = icp_log_struct
    return result


# ---------------------------------------------------------------------------
# Soil-specific calculations
# ---------------------------------------------------------------------------

def _process_soil(result: dict) -> dict:
    """
    Compute saturation-extract meq/L values, SAR, ionic sums,
    gypsum requirement, and Al toxicity for soil reports.
    Called only when mapping["report_type"] == "soil".
    """
    # SE major cations ppm → meq/L
    _EW_SE = {"Ca": 20.04, "Mg": 12.15, "Na": 22.99, "K": 39.10}
    for ion, ew in _EW_SE.items():
        ppm = _num(result.get(f"SE_{ion}_ppm"))
        if ppm is not None:
            result[f"SE_{ion}_meqL"] = round(ppm / ew, 3)

    # Sulfate-as-S → meq/L  (1 meq SO4 = 16 mg S in SO4²⁻ form)
    se_s = _num(result.get("SE_S_ppm"))
    if se_s is not None:
        result["SE_SO4S_meqL"] = round(se_s / 16.0, 3)

    # Manual Cl and NO3-N → meq/L
    se_cl = _num(result.get("SE_Cl_ppm"))
    if se_cl is not None:
        result["SE_Cl_meqL"] = round(se_cl / 35.45, 3)
    se_no3n = _num(result.get("SE_NO3N_ppm"))
    if se_no3n is not None:
        result["SE_NO3N_meqL"] = round(se_no3n / 14.0, 3)

    # Cation and anion sums (meq/L)
    cation_sum = sum(
        _num(result.get(k)) or 0.0
        for k in ("SE_Ca_meqL", "SE_Mg_meqL", "SE_Na_meqL", "SE_K_meqL")
    )
    anion_sum = sum(
        _num(result.get(k)) or 0.0
        for k in ("SE_Cl_meqL", "SE_NO3N_meqL", "SE_SO4S_meqL")
    )
    result["SE_cation_sum_meqL"] = round(cation_sum, 2)
    result["SE_anion_sum_meqL"]  = round(anion_sum, 2)

    # SAR from saturation extract
    se_na = _num(result.get("SE_Na_meqL"))
    se_ca = _num(result.get("SE_Ca_meqL"))
    se_mg = _num(result.get("SE_Mg_meqL"))
    if all(v is not None for v in (se_na, se_ca, se_mg)):
        denom_sq = (se_ca + se_mg) / 2.0
        if denom_sq > 0:
            result["SE_SAR"] = round(se_na / math.sqrt(denom_sq), 2)
        else:
            result["SE_SAR"] = 0.0

    # Gypsum requirement — based on Na base saturation from M3 mg/kg values
    # Na_BS% < 5% → maintain at 10 lbs/1000 sq ft; otherwise flag for calculation
    na_mgkg = _num(result.get("Na_mgkg"))
    k_mgkg  = _num(result.get("K_mgkg"))
    ca_mgkg = _num(result.get("Ca_mgkg"))
    mg_mgkg = _num(result.get("Mg_mgkg"))
    if all(v is not None for v in (na_mgkg, k_mgkg, ca_mgkg, mg_mgkg)):
        na_meq = (na_mgkg / 10.0) / 22.99
        k_meq  = (k_mgkg  / 10.0) / 39.10
        ca_meq = (ca_mgkg / 10.0) / 20.04
        mg_meq = (mg_mgkg / 10.0) / 12.15
        total_meq = na_meq + k_meq + ca_meq + mg_meq
        na_bs_pct = (na_meq / total_meq * 100.0) if total_meq > 0 else 0.0
        result["Gypsum_req"] = "10 as maintain" if na_bs_pct < 5.0 else f"{na_bs_pct:.1f}%"
        result["Na_BS_pct"]  = round(na_bs_pct, 2)

    # Al toxicity threshold — depends on soil/extract pH
    ph = _num(result.get("SE_pH")) or _num(result.get("PH"))
    if ph is not None:
        # Al is a concern only in acidic soils (pH < 5.5)
        result["Al_toxic_flag"] = "Low Risk" if ph >= 5.5 else "Potentially Toxic"

    # Calcareous soil note (pH > 7.5 AND lime present)
    lime = str(result.get("Lime", "")).strip().lower()
    if ph is not None and ph > 7.5 and lime in ("exist", "yes", "present", "y"):
        result["CEC_note"] = (
            "Calcareous soil — CEC may be overestimated due to carbonate buffering. "
            "Use elemental sulfur to improve nutrient availability."
        )

    return result


# ---------------------------------------------------------------------------
# Wastewater-specific calculations
# ---------------------------------------------------------------------------

def _process_wastewater(result: dict) -> dict:
    """
    Additional calculations for wastewater reports:
      - RSC  (Residual Sodium Carbonate, meq/L)
      - Total Hardness (as CaCO3, mg/L)
      - SAR  (from solution meq/L — same formula as water SAR)
      - Duplicate key mirrors for nutrients section (NO3, NO2, BOD5, COD, TOC)
    """
    # Major cation meq/L are already derived by the ion_pairs loop (Ca, Mg, Na, K).
    # RSC = (HCO3 + CO3) − (Ca + Mg)  [all in meq/L]
    # HCO3_CO3_meqL covers the combined alkalinity; CO3_ppm may be entered separately.
    hco3_co3 = _num(result.get("HCO3_CO3_meqL"))
    co3_ppm  = _num(result.get("CO3_ppm"))
    co3_meq  = round(co3_ppm / 30.00, 4) if co3_ppm is not None else None
    ca_meq   = _num(result.get("Ca_meqL"))
    mg_meq   = _num(result.get("Mg_meqL"))

    if all(v is not None for v in (hco3_co3, ca_meq, mg_meq)):
        rsc = hco3_co3 - ca_meq - mg_meq
        result["WW_RSC"] = round(rsc, 3)

    # Total Hardness = (Ca + Mg) × 50  [mg/L as CaCO3]
    if all(v is not None for v in (ca_meq, mg_meq)):
        result["Total_Hardness"] = round((ca_meq + mg_meq) * 50.0, 1)

    # SAR from solution (simple, no pHc adjustment)
    na_meq = _num(result.get("Na_meqL"))
    if all(v is not None for v in (na_meq, ca_meq, mg_meq)):
        denom_sq = (ca_meq + mg_meq) / 2.0
        if denom_sq > 0:
            result["WW_SAR"] = round(na_meq / math.sqrt(denom_sq), 2)

    # Mirror-fill nutrients section: NO3, NO2, BOD5, COD, TOC may appear in both
    # physical_chemical (H column) and nutrients (B column) sections of the report.
    for src_key, mirror_key in [
        ("NO3_ppm",  "NO3N_repr"),
        ("NO2N_ppm", "NO2N_repr"),
        ("BOD5_ppm", "BOD5_repr"),
        ("COD_ppm",  "COD_repr"),
        ("TOC_ppm",  "TOC_repr"),
    ]:
        val = result.get(src_key)
        if val is not None and result.get(mirror_key) is None:
            result[mirror_key] = val

    # Also mirror Oil & Grease into the biological section
    og = result.get("Oil_Grease_ppm")
    if og is not None and result.get("Oil_Grease_repr") is None:
        result["Oil_Grease_repr"] = og

    return result


# ---------------------------------------------------------------------------
# ICP CSV → field key mapping
# ---------------------------------------------------------------------------

def _apply_icp_csv(raw: dict, mapping: dict) -> dict:
    """
    Map element symbols (from icp_csv_parser) to report field keys.
    Handles both M3 ICP elements (icp_elements) and SE ICP elements
    (icp_se_elements). Applies extraction_factor for unit conversion.
    Skips "nd" values — they are passed through as "nd".
    """
    result = {}

    for section_name in ("icp_elements", "icp_se_elements"):
        icp_section = mapping.get(section_name, {})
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
