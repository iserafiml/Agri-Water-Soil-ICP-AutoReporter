"""
ICP instrument background-interference correction.

For each element the instrument produces two readings:
  - original: concentration measured in undiluted sample
  - diluted:  concentration measured after 10× dilution

Decision rule (5% tolerance):
  If |original / diluted - 10| / 10 ≤ 0.05  →  no significant background;
      use `original` as the true value.
  Else  →  constant background interference n exists.
      Solve:
          x + n = original
          0.1x + n = diluted
      ⟹  x = (original - diluted) / 0.9

Returns x (true concentration).  If x comes out negative (rare, instrument
noise), returns 0.
"""

from __future__ import annotations


def correct_single(original: float, diluted: float,
                   tolerance: float = 0.05) -> tuple[float, str]:
    """
    Correct one element reading.

    Returns:
        (corrected_value, method)
        method is 'direct' or 'corrected'
    """
    if diluted == 0:
        if original == 0:
            return 0.0, "direct"
        # diluted is zero but original is not — treat as no background
        return float(original), "direct"

    ratio = original / diluted
    if abs(ratio - 10) / 10 <= tolerance:
        return float(original), "direct"

    x = (original - diluted) / 0.9
    return max(x, 0.0), "corrected"


def correct_all(raw_data: dict, icp_elements: dict,
                tolerance: float = 0.05) -> dict:
    """
    Apply ICP correction to all elements defined in `icp_elements`.

    Parameters
    ----------
    raw_data : dict
        Flat dict from data_parser.parse().
    icp_elements : dict
        From mapping JSON "icp_elements" section.  Each entry:
        {
            "Ca": {
                "original_field": "Ca orig",   # column name in raw Excel
                "diluted_field":  "Ca dil",    # column name in raw Excel
                "target_key":     "Ca_ppm"     # key written to output dict
            },
            ...
        }
    tolerance : float
        Allowed fractional deviation from ×10 ratio (default 5%).

    Returns
    -------
    dict
        {target_key: corrected_value, ...}
        Also includes "_icp_log" key with a per-element correction report.
    """
    result = {}
    log = {}

    for element, cfg in icp_elements.items():
        orig_field = cfg.get("original_field")
        dil_field = cfg.get("diluted_field")
        target = cfg.get("target_key", f"{element}_ppm")

        orig = raw_data.get(orig_field)
        dil = raw_data.get(dil_field)

        if orig is None and dil is None:
            log[element] = "missing"
            continue

        if orig is None:
            result[target] = float(dil)
            log[element] = f"only diluted available: {dil}"
            continue

        if dil is None or dil == 0:
            result[target] = float(orig)
            log[element] = f"only original available: {orig}"
            continue

        value, method = correct_single(float(orig), float(dil), tolerance)
        result[target] = round(value, 4)
        log[element] = (
            f"orig={orig}, dil={dil}, ratio={orig/dil:.2f} → "
            f"{method}, true={value:.4f}"
        )

    result["_icp_log"] = log
    return result
