"""
Reads raw lab data files and returns a normalized dict.

Routing:
  .csv  + ICP-OES header  →  icp_csv_parser  (returns element-keyed dict)
  .xlsx / .xls            →  generic Excel parser (column or row layout)
  .csv  (generic)         →  generic CSV parser (column or row layout)
"""

from __future__ import annotations

from pathlib import Path

import pandas as pd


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
