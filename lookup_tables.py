"""
Lookup tables and interpolation for pHc (Doneen) and LSI (Langelier).

pHc (Table 1 — Doneen / irrigation water):
    pHc = (pK2' - pKc') + p(Ca+Mg) + pAlk
    All concentrations in me/L (meq/L).

LSI (Table 2 — Langelier Saturation Index / pool / drinking water):
    LSI = pH + TF + CF + AF - TDSF
    Where:
        TF  = Temperature Factor        (lookup by °F)
        CF  = Calcium Hardness Factor   (lookup by Ca hardness as CaCO3, ppm)
        AF  = Alkalinity Factor         (lookup by alkalinity as CaCO3, ppm)
        TDSF = TDS Factor               (lookup by TDS ppm)
"""

import bisect


# ---------------------------------------------------------------------------
# Generic interpolation helper
# ---------------------------------------------------------------------------

def _interp(table: list[tuple[float, float]], x: float) -> float:
    """
    Linear interpolation / extrapolation from a sorted (x, y) table.
    Clamps to the nearest endpoint if x is outside the table range.
    """
    xs = [row[0] for row in table]
    ys = [row[1] for row in table]

    if x <= xs[0]:
        return ys[0]
    if x >= xs[-1]:
        return ys[-1]

    i = bisect.bisect_right(xs, x) - 1
    x0, y0 = xs[i], ys[i]
    x1, y1 = xs[i + 1], ys[i + 1]
    return y0 + (y1 - y0) * (x - x0) / (x1 - x0)


# ===========================================================================
# TABLE 1  —  pHc (Doneen, irrigation water)
# ===========================================================================

# (Ca+Mg+Na  me/L)  →  (pK2' - pKc')
_PHC_A: list[tuple[float, float]] = [
    (0.5, 2.11), (0.7, 2.12), (0.9, 2.13), (1.2, 2.14), (1.6, 2.15),
    (1.9, 2.16), (2.4, 2.17), (2.8, 2.18), (3.3, 2.19), (3.9, 2.20),
    (4.5, 2.21), (5.1, 2.22), (5.8, 2.23), (6.6, 2.24), (7.4, 2.25),
    (8.3, 2.26), (9.2, 2.27), (11,  2.28), (13,  2.30), (15,  2.32),
    (18,  2.34), (22,  2.36), (25,  2.38), (29,  2.40), (34,  2.42),
    (39,  2.44), (45,  2.46), (51,  2.48), (59,  2.50), (67,  2.52),
    (76,  2.54),
]

# (Ca+Mg  me/L)  →  p(Ca+Mg)
_PHC_B: list[tuple[float, float]] = [
    (0.05, 4.60), (0.10, 4.30), (0.15, 4.12), (0.20, 4.00), (0.25, 3.90),
    (0.32, 3.80), (0.39, 3.70), (0.50, 3.60), (0.63, 3.50), (0.79, 3.40),
    (1.00, 3.30), (1.25, 3.20), (1.58, 3.10), (1.98, 3.00), (2.49, 2.90),
    (3.14, 2.80), (3.90, 2.70), (4.97, 2.60), (6.30, 2.50), (7.90, 2.40),
    (10.00, 2.30), (12.50, 2.20), (15.80, 2.10), (19.80, 2.00),
]

# (CO3+HCO3  me/L)  →  pAlk
_PHC_C: list[tuple[float, float]] = [
    (0.05, 4.30), (0.10, 4.00), (0.15, 3.82), (0.20, 3.70), (0.25, 3.60),
    (0.31, 3.51), (0.40, 3.40), (0.50, 3.30), (0.63, 3.20), (0.79, 3.10),
    (0.99, 3.00), (1.25, 2.90), (1.57, 2.80), (1.98, 2.70), (2.49, 2.60),
    (3.13, 2.50), (4.0,  2.40), (5.0,  2.30), (6.3,  2.20), (7.9,  2.10),
    (9.9,  2.00), (12.5, 1.90), (15.7, 1.80), (39.8, 1.70),
]


def calc_phc(ca_meq: float, mg_meq: float, na_meq: float,
             hco3_meq: float) -> float:
    """
    Calculate pHc (Doneen theoretical pH) from lookup tables.

    Parameters (all in meq/L):
        ca_meq   — calcium
        mg_meq   — magnesium
        na_meq   — sodium
        hco3_meq — bicarbonate + carbonate

    Returns:
        pHc  (float, rounded to 2 d.p.)
    """
    ca_mg_na = ca_meq + mg_meq + na_meq
    ca_mg    = ca_meq + mg_meq

    pk2_pkc = _interp(_PHC_A, ca_mg_na)
    p_ca_mg = _interp(_PHC_B, ca_mg)
    p_alk   = _interp(_PHC_C, hco3_meq)

    return round(pk2_pkc + p_ca_mg + p_alk, 2)


def calc_adjusted_sar_doneen(na_meq: float, ca_meq: float, mg_meq: float,
                              phc: float) -> float:
    """
    Adjusted SAR using the Doneen formula (from lookup-table image):
        adj.SAR = (Na / √((Ca+Mg)/2)) × [1 + (8.4 - pHc)]
    """
    denom = ((ca_meq + mg_meq) / 2) ** 0.5
    if denom == 0:
        return 0.0
    sar = na_meq / denom
    return round(sar * (1 + (8.4 - phc)), 2)


# ===========================================================================
# TABLE 2  —  LSI (Langelier Saturation Index)
# ===========================================================================

# Temperature (°F) → Temperature Factor (TF)
_LSI_TF: list[tuple[float, float]] = [
    (32,  0.0), (37,  0.1), (46,  0.2), (53,  0.3), (60,  0.4),
    (66,  0.5), (76,  0.6), (84,  0.7), (94,  0.8), (105, 0.9),
]

# Calcium Hardness (ppm as CaCO3) → Calcium Hardness Factor (CF)
_LSI_CF: list[tuple[float, float]] = [
    (5,   0.3), (25,  1.0), (50,  1.3), (75,  1.5), (100, 1.6),
    (150, 1.8), (200, 1.9), (300, 2.1), (400, 2.2), (800, 2.5),
]

# Alkalinity (ppm as CaCO3) → Alkalinity Factor (AF)
_LSI_AF: list[tuple[float, float]] = [
    (5,   0.7), (25,  1.4), (50,  1.7), (75,  1.9), (100, 2.0),
    (150, 2.2), (200, 2.3), (300, 2.5), (500, 2.6), (800, 2.9),
]

# TDS (ppm) → TDS Factor (TDSF)
_LSI_TDSF: list[tuple[float, float]] = [
    (0,    12.10),
    (1000, 12.19),
    (2000, 12.29),
    (3000, 12.35),
    (4000, 12.41),
]


def calc_lsi(ph: float, temp_f: float, ca_hardness_ppm: float,
             alkalinity_ppm: float, tds_ppm: float) -> dict:
    """
    Calculate the Langelier Saturation Index.

    Parameters:
        ph               — measured water pH
        temp_f           — water temperature in °F
        ca_hardness_ppm  — calcium hardness as CaCO3 (ppm)
        alkalinity_ppm   — total alkalinity as CaCO3 (ppm)
        tds_ppm          — total dissolved solids (ppm)

    Returns dict with:
        lsi, tf, cf, af, tdsf, interpretation
    """
    tf   = _interp(_LSI_TF,   temp_f)
    cf   = _interp(_LSI_CF,   ca_hardness_ppm)
    af   = _interp(_LSI_AF,   alkalinity_ppm)
    # TDS < 1000 ppm: use constant 12.10 (no interpolation per water chemistry convention)
    tdsf = 12.10 if tds_ppm < 1000 else _interp(_LSI_TDSF, tds_ppm)

    lsi = round(ph + tf + cf + af - tdsf, 2)

    if lsi > 0.5:
        interpretation = "Scale forming (结垢倾向)"
    elif lsi < -0.5:
        interpretation = "Corrosive (腐蚀倾向)"
    else:
        interpretation = "Balanced (平衡)"

    return {
        "lsi":            lsi,
        "tf":             round(tf, 2),
        "cf":             round(cf, 2),
        "af":             round(af, 2),
        "tdsf":           round(tdsf, 2),
        "interpretation": interpretation,
    }


# Convenience: convert Ca ppm → Ca hardness as CaCO3
def ca_ppm_to_hardness(ca_ppm: float) -> float:
    """Ca (mg/L) → Ca hardness as CaCO3 (mg/L).  Factor = 100/40.08 ≈ 2.497"""
    return round(ca_ppm * 2.497, 1)


# Convenience: convert HCO3 ppm → alkalinity as CaCO3
def hco3_ppm_to_alkalinity(hco3_ppm: float) -> float:
    """HCO3 (mg/L) → alkalinity as CaCO3 (mg/L).  Factor = 50/61 ≈ 0.820"""
    return round(hco3_ppm * (50 / 61.02), 1)
