"""
Reads raw lab data files and returns a normalized dict.

Routing:
  .csv  + ICP-OES header  →  icp_csv_parser  (returns element-keyed dict)
  .xlsx / .xls            →  generic Excel parser (column or row layout)
  .csv  (generic)         →  generic CSV parser (column or row layout)

For soil reports with two ICP runs, use parse_soil() instead of parse().
"""

from __future__ import annotations

from pathlib import Path

import pandas as pd


def parse_soil(
    m3_path: str | Path,
    se_path: str | Path | None = None,
    blank_path: str | Path | None = None,
) -> dict:
    """
    Parse both M3 (Mehlich-3) and SE (Saturated Paste Extract) ICP files
    for a soil report, with optional method blank subtraction.

    Parameters
    ----------
    m3_path    : Mehlich-3 ICP CSV — elements become P, K, Ca, … mg/kg keys
    se_path    : Saturated Paste ICP CSV — elements become SE_Ca, SE_Mg, … ppm keys
    blank_path : Method blank CSV — concentrations subtracted from both ICP files

    Returns
    -------
    Merged flat dict ready for calculator.process().
    M3 elements use their plain symbol (e.g. "Ca").
    SE elements are prefixed "SE_" (e.g. "SE_Ca").
    Both _icp_log and _se_icp_log are included.
    """
    import icp_csv_parser

    blank_values: dict[str, float] = {}
    if blank_path is not None:
        blank_path = Path(blank_path)
        if blank_path.exists():
            blank_values = icp_csv_parser.parse_blank(blank_path)

    m3_path = Path(m3_path)
    if not m3_path.exists():
        raise FileNotFoundError(f"M3 ICP file not found: {m3_path}")
    m3_raw = icp_csv_parser.parse(m3_path, blank_values=blank_values)

    result = dict(m3_raw)

    if se_path is not None:
        se_path = Path(se_path)
        if se_path.exists():
            se_raw = icp_csv_parser.parse(se_path, blank_values=blank_values)
            se_log        = se_raw.pop("_icp_log", {})
            se_log_struct = se_raw.pop("_icp_log_structured", {})
            for k, v in se_raw.items():
                result[f"SE_{k}"] = v
            result["_se_icp_log"]            = se_log
            result["_se_icp_log_structured"] = se_log_struct

    return result


def parse(file_path: str | Path, layout: str = "auto") -> dict:
    """
    Parse a raw lab data file.

    Returns a flat dict.  For ICP-OES CSV files the keys are element
    symbols (e.g. "Ca", "Mg") plus "_icp_log".  For generic files the
    keys are column/field names from the spreadsheet.
    """
    path = Path(file_path)
    if not path.exists():
        raise FileNotFoundError(f"File not found: {path}")

    suffix = path.suffix.lower()

    # ── ICP-OES CSV ───────────────────────────────────────────────────────
    if suffix == ".csv":
        import icp_csv_parser
        if icp_csv_parser.is_icp_csv(path):
            return icp_csv_parser.parse(path)
        # Generic CSV (field names in row 0, values in row 1)
        df = pd.read_csv(path, header=None, encoding="utf-8-sig")
        detected = layout if layout != "auto" else _detect_layout(df)
        return _parse_layout(df, detected)

    # ── Excel ─────────────────────────────────────────────────────────────
    df = pd.read_excel(path, header=None)
    detected = layout if layout != "auto" else _detect_layout(df)
    return _parse_layout(df, detected)


# ---------------------------------------------------------------------------
# Generic layout helpers (unchanged from original)
# ---------------------------------------------------------------------------

def _detect_layout(df: pd.DataFrame) -> str:
    col_a = df.iloc[:, 0].dropna()
    str_count = sum(isinstance(v, str) for v in col_a)
    if str_count >= len(col_a) * 0.5:
        return "column"
    return "row"


def _parse_layout(df: pd.DataFrame, layout: str) -> dict:
    if layout == "column":
        return _parse_column_layout(df)
    elif layout == "row":
        return _parse_row_layout(df)
    raise ValueError(f"Unknown layout: {layout!r}. Use 'column' or 'row'.")


def _parse_column_layout(df: pd.DataFrame) -> dict:
    result = {}
    for _, row in df.iterrows():
        key = row.iloc[0]
        val = row.iloc[1] if len(row) > 1 else None
        if pd.isna(key) or str(key).strip() == "":
            continue
        result[str(key).strip()] = _clean_value(val)
    return result


def _parse_row_layout(df: pd.DataFrame) -> dict:
    headers = [str(h).strip() for h in df.iloc[0]]
    values  = df.iloc[1]
    result  = {}
    for header, val in zip(headers, values):
        if header and header != "nan":
            result[header] = _clean_value(val)
    return result


def _clean_value(val):
    if pd.isna(val):
        return None
    if isinstance(val, float) and val == int(val):
        return int(val)
    return val
