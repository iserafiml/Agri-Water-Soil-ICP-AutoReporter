"""
Generate templates/wastewater_template.xlsx.
Run once from the project root: python3 scripts/create_wastewater_template.py
"""

from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, GradientFill
)
from openpyxl.utils import get_column_letter

OUT = Path(__file__).parent.parent / "templates" / "wastewater_template.xlsx"

# ─── Color palette ───────────────────────────────────────────────────────────
C_NAVY   = "1F6AA5"   # primary blue (GUI header)
C_BLUE   = "2D7DB5"   # section headers
C_LBLUE  = "D6E8F5"   # sub-headers / alternating light
C_VLIGHT = "EEF5FB"   # alternating row fill
C_ALERT  = "FFC7CE"   # limit exceeded
C_PASS   = "C6EFCE"   # within limit
C_WHITE  = "FFFFFF"
C_BORDER = "A8C4DC"

def fill(hex_: str) -> PatternFill:
    return PatternFill("solid", fgColor=hex_)

def font(bold=False, color="000000", size=10, italic=False) -> Font:
    return Font(name="Calibri", bold=bold, color=color, size=size, italic=italic)

thin = Side(style="thin", color=C_BORDER)
bdr  = Border(left=thin, right=thin, top=thin, bottom=thin)
no_bdr = Border()

def center(wrap=False) -> Alignment:
    return Alignment(horizontal="center", vertical="center", wrap_text=wrap)

def left(wrap=False) -> Alignment:
    return Alignment(horizontal="left", vertical="center", wrap_text=wrap)


def style(ws, cell_ref, value=None, fill_=None, fnt=None,
          align=None, border=None, number_format=None):
    c = ws[cell_ref]
    if value is not None:
        c.value = value
    if fill_:
        c.fill = fill_
    if fnt:
        c.font = fnt
    if align:
        c.alignment = align
    if border:
        c.border = border
    if number_format:
        c.number_format = number_format
    return c


def section_header(ws, cell_ref, text, span_end=None):
    c = style(ws, cell_ref, text,
              fill_=fill(C_NAVY),
              fnt=font(bold=True, color=C_WHITE, size=11),
              align=center(wrap=True),
              border=bdr)
    if span_end:
        row = int(''.join(filter(str.isdigit, cell_ref)))
        col = ''.join(filter(str.isalpha, cell_ref))
        ws.merge_cells(f"{cell_ref}:{span_end}")
    return c


def sub_header(ws, cell_ref, text, span_end=None, color=C_BLUE):
    c = style(ws, cell_ref, text,
              fill_=fill(color),
              fnt=font(bold=True, color=C_WHITE, size=10),
              align=center(wrap=True),
              border=bdr)
    if span_end:
        ws.merge_cells(f"{cell_ref}:{span_end}")
    return c


def col_hdr(ws, cell_ref, text):
    style(ws, cell_ref, text,
          fill_=fill(C_LBLUE),
          fnt=font(bold=True, size=9),
          align=center(), border=bdr)


def label(ws, cell_ref, text):
    style(ws, cell_ref, text,
          fnt=font(bold=True, size=9),
          align=left(), border=bdr)


def value_cell(ws, cell_ref, formula_or_val=None, light=False, fmt=None):
    style(ws, cell_ref, formula_or_val,
          fill_=fill(C_VLIGHT if light else C_WHITE),
          fnt=font(size=10),
          align=center(), border=bdr,
          number_format=fmt)


def ref_cell(ws, cell_ref, text, light=False):
    style(ws, cell_ref, text,
          fill_=fill(C_VLIGHT if light else C_WHITE),
          fnt=font(size=9, italic=True, color="555555"),
          align=center(), border=bdr)


def status_formula(ws, cell_ref, formula):
    c = ws[cell_ref]
    c.value = formula
    c.font = font(size=9, bold=True)
    c.alignment = center()
    c.border = bdr


# ─── Build workbook ──────────────────────────────────────────────────────────

wb = Workbook()
ws = wb.active
ws.title = "Wastewater Report"
ws.sheet_view.showGridLines = False

# Column widths (A-L)
widths = {
    "A": 26, "B": 12, "C": 10, "D": 18, "E": 20,
    "F": 2,
    "G": 26, "H": 12, "I": 10, "J": 18, "K": 20, "L": 3,
}
for col, w in widths.items():
    ws.column_dimensions[col].width = w

# Row heights (set globally for data rows later)
ws.row_dimensions[1].height = 14
ws.row_dimensions[2].height = 22
ws.row_dimensions[3].height = 18
ws.row_dimensions[4].height = 18
ws.row_dimensions[5].height = 18
ws.row_dimensions[6].height = 6   # spacer


# ══════════════════════════════════════════════════════════════════════════════
# HEADER (rows 1-5)
# ══════════════════════════════════════════════════════════════════════════════

# Row 1: Title bar
ws.merge_cells("A1:L1")
style(ws, "A1", "WASTEWATER ANALYSIS REPORT",
      fill_=fill(C_NAVY),
      fnt=font(bold=True, color=C_WHITE, size=16),
      align=center())

# Row 2: Logo placeholder + sub-title
ws.merge_cells("A2:B2")
style(ws, "A2", "[LOGO]",
      fill_=fill(C_LBLUE),
      fnt=font(italic=True, color="888888", size=10),
      align=center())
ws.merge_cells("C2:L2")
style(ws, "C2", "Capacity Chemical Laboratory — Wastewater & Recycled Water Analysis",
      fill_=fill(C_LBLUE),
      fnt=font(italic=True, color=C_NAVY, size=10),
      align=left())

# Rows 3-5: Metadata
meta_rows = [
    ("A3", "Sample ID:",   "B3",  "C3", "Client Name:", "D3",  "E3", "Tester:",      "F3"),
    ("A4", "Analysis Date:","B4", "C4", "Source / Location:", "D4", "E4", "Lab Name:", "F4"),
    ("A5", "Date Sampled:", "B5", "C5", "Date Received:", "D5", "E5", "", ""),
]
for lbl1, key1, val1, lbl2, key2, val2, lbl3, key3, val3 in meta_rows:
    for lbl_cell, lbl_text in [(lbl1, key1), (lbl2, key2), (lbl3, key3)]:
        style(ws, lbl_cell, lbl_text,
              fill_=fill(C_LBLUE),
              fnt=font(bold=True, size=9),
              align=left(), border=bdr)
    for val_cell in [val1, val2, val3]:
        if val_cell:
            style(ws, val_cell, None,
                  fill_=fill(C_WHITE),
                  fnt=font(size=10),
                  align=left(), border=bdr)
    # Merge D column wider for location
    if lbl2 == "C4":
        ws.merge_cells(f"D4:F4")

ws.merge_cells("D3:F3")   # Client Name value spans wider


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 1 — PHYSICAL & CHEMICAL PARAMETERS (rows 7-19)
# ══════════════════════════════════════════════════════════════════════════════

ws.row_dimensions[7].height = 20
section_header(ws, "A7", "PHYSICAL & CHEMICAL PARAMETERS", span_end="L7")

ws.row_dimensions[8].height = 16
for cell, text in [("A8","Parameter"),("B8","Result"),("C8","Unit"),
                    ("D8","Range / Limit"),("E8","Status"),
                    ("G8","Parameter"),("H8","Result"),("I8","Unit"),
                    ("J8","Range / Limit"),("K8","Status")]:
    col_hdr(ws, cell, text)
style(ws, "F8", None, fill_=fill(C_WHITE))

PHYS_LEFT = [
    # (row, label, B_key, unit, range_)
    (9,  "pH",                      "B9",  "—",      "6.5 – 8.5"),
    (10, "EC",                      "B10", "dS/m",   "< 3.0"),
    (11, "Temperature",             "B11", "°F",     "—"),
    (12, "Turbidity",               "B12", "NTU",    "< 5"),
    (13, "TDS",                     "B13", "mg/L",   "—"),
    (14, "TSS",                     "B14", "mg/L",   "< 30"),
    (15, "Dissolved Oxygen (DO)",   "B15", "mg/L",   "> 5.0"),
    (16, "ORP",                     "B16", "mV",     "> 100"),
]
PHYS_RIGHT = [
    (9,  "Residual Cl₂",           "H9",  "mg/L",   "0.5 – 4.0"),
    (10, "Color",                   "H10", "Pt-Co",  "< 15"),
    (11, "BOD₅",                    "H11", "mg/L",   "< 30"),
    (12, "COD",                     "H12", "mg/L",   "< 75"),
    (13, "TOC",                     "H13", "mg/L",   "—"),
    (14, "Oil & Grease",            "H14", "mg/L",   "< 10"),
]

for row, lbl, val_cell, unit, rng in PHYS_LEFT:
    ws.row_dimensions[row].height = 16
    light = (row % 2 == 0)
    label(ws, f"A{row}", lbl)
    value_cell(ws, val_cell, light=light)
    ref_cell(ws, f"C{row}", unit, light=light)
    ref_cell(ws, f"D{row}", rng, light=light)
    style(ws, f"E{row}", None, fill_=fill(C_VLIGHT if light else C_WHITE), border=bdr)
    style(ws, f"F{row}", None, fill_=fill(C_WHITE))

for row, lbl, val_cell, unit, rng in PHYS_RIGHT:
    light = (row % 2 == 0)
    label(ws, f"G{row}", lbl)
    value_cell(ws, val_cell, light=light)
    ref_cell(ws, f"I{row}", unit, light=light)
    ref_cell(ws, f"J{row}", rng, light=light)
    style(ws, f"K{row}", None, fill_=fill(C_VLIGHT if light else C_WHITE), border=bdr)

# Fill empty right cells for rows 15-16
for row in (15, 16):
    light = (row % 2 == 0)
    for col in "GHIJK":
        style(ws, f"{col}{row}", None,
              fill_=fill(C_VLIGHT if light else C_WHITE), border=bdr)
    style(ws, f"F{row}", None, fill_=fill(C_WHITE))

ws.row_dimensions[17].height = 6  # spacer


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 2 — MAJOR IONS  (rows 18-32)
# ══════════════════════════════════════════════════════════════════════════════

ws.row_dimensions[18].height = 20
section_header(ws, "A18", "MAJOR IONS", span_end="L18")

ws.row_dimensions[19].height = 16
sub_header(ws, "A19", "CATIONS", span_end="E19", color=C_BLUE)
style(ws, "F19", None, fill_=fill(C_WHITE))
sub_header(ws, "G19", "ANIONS", span_end="K19", color=C_BLUE)
style(ws, "L19", None, fill_=fill(C_WHITE))

ws.row_dimensions[20].height = 14
for cell, text in [("A20","Ion"),("B20","ppm (mg/L)"),("C20","meq/L"),
                    ("D20","EW"),("E20","% of total"),
                    ("G20","Ion"),("H20","ppm (mg/L)"),("I20","meq/L"),
                    ("J20","EW"),("K20","% of total")]:
    col_hdr(ws, cell, text)
style(ws, "F20", None, fill_=fill(C_WHITE))

CATIONS = [
    # (row, name, B_cell, EW, meq_formula)
    (21, "Calcium (Ca)",     "B21", 20.04, '=IF(B21="","",ROUND(B21/20.04,3))'),
    (22, "Magnesium (Mg)",   "B22", 12.15, '=IF(B22="","",ROUND(B22/12.15,3))'),
    (23, "Potassium (K)",    "B23", 39.10, '=IF(B23="","",ROUND(B23/39.10,3))'),
    (24, "Sodium (Na)",      "B24", 22.99, '=IF(B24="","",ROUND(B24/22.99,3))'),
    (25, "Ammonium-N (NH₄)", "B25", 14.01, '=IF(B25="","",ROUND(B25/14.01,3))'),
]
ANIONS = [
    (21, "Bicarbonate (HCO₃)", "H21", 61.02, '=IF(H21="","",ROUND(H21/61.02,3))'),
    (22, "Carbonate (CO₃)",    "H22", 30.00, '=IF(H22="","",ROUND(H22/30.00,3))'),
    (23, "Sulfate (SO₄)",      "H23", 48.03, '=IF(H23="","",ROUND(H23/48.03,3))'),
    (24, "Chloride (Cl)",      "H24", 35.45, '=IF(H24="","",ROUND(H24/35.45,3))'),
    (25, "Nitrate-N (NO₃-N)",  "H25", 14.01, '=IF(H25="","",ROUND(H25/14.01,3))'),
    (26, "Nitrite-N (NO₂-N)",  "H26", 14.01, '=IF(H26="","",ROUND(H26/14.01,3))'),
    (27, "Phosphate-P (PO₄)",  "H27", 31.67, '=IF(H27="","",ROUND(H27/31.67,3))'),
    (28, "Fluoride (F)",       "H28", 19.00, '=IF(H28="","",ROUND(H28/19.00,3))'),
]

# Cation rows
cation_sum_row = 26
for row, name, val_cell, ew, meq_f in CATIONS:
    ws.row_dimensions[row].height = 15
    light = (row % 2 == 0)
    label(ws, f"A{row}", name)
    value_cell(ws, val_cell, light=light)
    value_cell(ws, f"C{row}", meq_f, light=light, fmt="0.000")
    ref_cell(ws, f"D{row}", ew, light=light)
    value_cell(ws, f"E{row}",
               f'=IF(C26=0,"",IFERROR(ROUND(C{row}/C26*100,1),""))',
               light=light, fmt="0.0")

# Cation sum row
ws.row_dimensions[cation_sum_row].height = 15
style(ws, f"A{cation_sum_row}", "Cation Sum",
      fill_=fill(C_LBLUE), fnt=font(bold=True, size=9), align=left(), border=bdr)
value_cell(ws, f"B{cation_sum_row}", '=IFERROR(SUM(B21:B25),"")' , light=True, fmt="0.00")
value_cell(ws, f"C{cation_sum_row}", '=IFERROR(SUM(C21:C25),"")', light=True, fmt="0.000")
ref_cell(ws, f"D{cation_sum_row}", "—", light=True)
ref_cell(ws, f"E{cation_sum_row}", "100%", light=True)

# Anion rows
anion_sum_row = 29
for row, name, val_cell, ew, meq_f in ANIONS:
    ws.row_dimensions[row].height = 15
    light = (row % 2 == 0)
    label(ws, f"G{row}", name)
    value_cell(ws, val_cell, light=light)
    value_cell(ws, f"I{row}", meq_f, light=light, fmt="0.000")
    ref_cell(ws, f"J{row}", ew, light=light)
    value_cell(ws, f"K{row}",
               f'=IF(I{anion_sum_row}=0,"",IFERROR(ROUND(I{row}/I{anion_sum_row}*100,1),""))',
               light=light, fmt="0.0")
    style(ws, f"F{row}", None, fill_=fill(C_WHITE))

# Anion sum row
ws.row_dimensions[anion_sum_row].height = 15
style(ws, f"G{anion_sum_row}", "Anion Sum",
      fill_=fill(C_LBLUE), fnt=font(bold=True, size=9), align=left(), border=bdr)
value_cell(ws, f"H{anion_sum_row}", '=IFERROR(SUM(H21:H28),"")', light=True, fmt="0.00")
value_cell(ws, f"I{anion_sum_row}", '=IFERROR(SUM(I21:I28),"")', light=True, fmt="0.000")
ref_cell(ws, f"J{anion_sum_row}", "—", light=True)
ref_cell(ws, f"K{anion_sum_row}", "100%", light=True)
style(ws, f"F{anion_sum_row}", None, fill_=fill(C_WHITE))

# Fill left-side empty cells for anion rows (27-28)
for row in range(27, 30):
    for col in "ABCDE":
        if ws[f"{col}{row}"].value is None and ws[f"{col}{row}"].fill.fgColor.rgb in ("00000000", "000000"):
            style(ws, f"{col}{row}", None,
                  fill_=fill(C_VLIGHT if row % 2 == 0 else C_WHITE), border=bdr)

# Other trace elements row
ws.row_dimensions[30].height = 15
sub_header(ws, "A30", "OTHER (mg/L)", span_end="E30", color="5A8DB5")
sub_header(ws, "G30", "OTHER (mg/L)", span_end="K30", color="5A8DB5")
style(ws, "F30", None, fill_=fill(C_WHITE))

OTHER_LEFT = [("A31","Iron (Fe)","B31"), ("A32","Manganese (Mn)","B32")]
OTHER_RIGHT = [("G31","Boron (B)","H31"), ("G32","Silicate (Si)","H32")]

for row_num, (lbl_c, lbl_t, val_c) in enumerate(OTHER_LEFT):
    row = 31 + row_num
    ws.row_dimensions[row].height = 15
    light = (row % 2 == 0)
    label(ws, lbl_c, lbl_t)
    value_cell(ws, val_c, light=light)
    for col in "CDE":
        style(ws, f"{col}{row}", None,
              fill_=fill(C_VLIGHT if light else C_WHITE), border=bdr)

for row_num, (lbl_c, lbl_t, val_c) in enumerate(OTHER_RIGHT):
    row = 31 + row_num
    light = (row % 2 == 0)
    label(ws, lbl_c, lbl_t)
    value_cell(ws, val_c, light=light)
    for col in "IJK":
        style(ws, f"{col}{row}", None,
              fill_=fill(C_VLIGHT if light else C_WHITE), border=bdr)
    style(ws, f"F{row}", None, fill_=fill(C_WHITE))

ws.row_dimensions[33].height = 6  # spacer


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 3 — CALCULATED INDICES  (rows 34-43)
# ══════════════════════════════════════════════════════════════════════════════

ws.row_dimensions[34].height = 20
section_header(ws, "A34", "CALCULATED INDICES", span_end="L34")

ws.row_dimensions[35].height = 14
for cell, text in [("A35","Index"),("B35","Value"),("C35","Unit"),
                    ("D35","—"),("E35","Interpretation")]:
    col_hdr(ws, cell, text)
for cell, text in [("G35","Index"),("H35","Value"),("I35","Unit"),
                    ("J35","—"),("K35","Interpretation")]:
    col_hdr(ws, cell, text)
style(ws, "F35", None, fill_=fill(C_WHITE))

INDICES_LEFT = [
    (36, "SAR (Sodium Adsorption Ratio)", "B36", "—",
     '=IF(OR(C24="",C21="",C22=""),"",ROUND(C24/SQRT((C21+C22)/2),2))',
     '=IF(B36="","",IF(B36<3,"Low – Suitable",IF(B36<9,"Medium – Monitor","High – Concern")))'),
    (37, "RSC (Residual Sodium Carbonate)", "B37", "meq/L",
     '=IF(OR(I21="",I22="",C21="",C22=""),"",ROUND((I21+I22)-(C21+C22),2))',
     '=IF(B37="","",IF(B37<1.25,"Suitable (< 1.25)",IF(B37<2.5,"Marginal (1.25–2.5)","Unsuitable (> 2.5)")))'),
    (38, "Total Hardness (as CaCO₃)", "B38", "mg/L",
     '=IF(OR(C21="",C22=""),"",ROUND((C21+C22)*50,1))',
     '=IF(B38="","",IF(B38<75,"Soft (< 75)",IF(B38<150,"Mod. Hard (75–150)",IF(B38<300,"Hard (150–300)","Very Hard (> 300)"))))'),
]
INDICES_RIGHT = [
    (36, "pHc (Doneen)", "H36", "—", None, None),
    (37, "Langelier SI (LSI)", "H37", "—", None, None),
    (38, "LSI Status", "H38", "—", None, None),
    (39, "Adjusted SAR (Doneen)", "H39", "—", None, None),
]

for row, name, val_cell, unit, formula, interp_f in INDICES_LEFT:
    ws.row_dimensions[row].height = 16
    light = (row % 2 == 0)
    label(ws, f"A{row}", name)
    value_cell(ws, val_cell, formula, light=light, fmt="0.00")
    ref_cell(ws, f"C{row}", unit, light=light)
    style(ws, f"D{row}", None, fill_=fill(C_VLIGHT if light else C_WHITE), border=bdr)
    if interp_f:
        status_formula(ws, f"E{row}", interp_f)
        ws[f"E{row}"].fill = fill(C_VLIGHT if light else C_WHITE)
    else:
        style(ws, f"E{row}", None, fill_=fill(C_VLIGHT if light else C_WHITE), border=bdr)

for row, name, val_cell, unit, _, __ in INDICES_RIGHT:
    ws.row_dimensions[row].height = 16
    light = (row % 2 == 0)
    label(ws, f"G{row}", name)
    value_cell(ws, val_cell, light=light)
    ref_cell(ws, f"I{row}", unit, light=light)
    for col in "JK":
        style(ws, f"{col}{row}", None,
              fill_=fill(C_VLIGHT if light else C_WHITE), border=bdr)
    style(ws, f"F{row}", None, fill_=fill(C_WHITE))

# Fill unused right rows 40
for row in (40,):
    for col in "GHIJK":
        style(ws, f"{col}{row}", None, fill_=fill(C_VLIGHT), border=bdr)
    style(ws, f"F{row}", None, fill_=fill(C_WHITE))

ws.row_dimensions[40].height = 6  # unused / spacer


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 4 — NUTRIENTS  (rows 41-51, left side) +
# SECTION 5 — BIOLOGICAL (rows 41-51, right side)
# ══════════════════════════════════════════════════════════════════════════════

ws.row_dimensions[41].height = 20
sub_header(ws, "A41", "NUTRIENTS", span_end="E41", color=C_NAVY)
style(ws, "F41", None, fill_=fill(C_WHITE))
sub_header(ws, "G41", "BIOLOGICAL INDICATORS", span_end="K41", color=C_NAVY)
style(ws, "L41", None, fill_=fill(C_WHITE))

ws.row_dimensions[42].height = 14
for cell, text in [("A42","Parameter"),("B42","mg/L"),("C42","Range"),("D42","—"),("E42","Status")]:
    col_hdr(ws, cell, text)
for cell, text in [("G42","Parameter"),("H42","Result"),("I42","Unit"),("J42","CA Limit"),("K42","Status")]:
    col_hdr(ws, cell, text)
style(ws, "F42", None, fill_=fill(C_WHITE))

NUTRIENTS = [
    (43, "Total Nitrogen (TN)",      "B43", "< 10 mg/L"),
    (44, "Ammonia-N (NH₃-N)",        "B44", "< 1 mg/L"),
    (45, "Nitrate-N (NO₃-N)",        "B45", "< 10 mg/L"),
    (46, "Nitrite-N (NO₂-N)",        "B46", "< 1 mg/L"),
    (47, "Total Phosphorus (TP)",     "B47", "< 1 mg/L"),
    (48, "BOD₅ (5-day)",             "B48", "< 30 mg/L"),
    (49, "COD",                      "B49", "< 75 mg/L"),
    (50, "TOC",                      "B50", "—"),
]
BIOLOGICAL = [
    (43, "Total Coliform",           "H43", "CFU/100mL",  "< 23"),
    (44, "E. coli",                  "H44", "CFU/100mL",  "< 126"),
    (45, "Fecal Coliform",           "H45", "CFU/100mL",  "< 23"),
    (46, "Oil & Grease",             "H46", "mg/L",       "< 10"),
    (47, "Turbidity (filtered)",     "H47", "NTU",        "< 2"),
]

for row, name, val_cell, rng in NUTRIENTS:
    ws.row_dimensions[row].height = 15
    light = (row % 2 == 0)
    label(ws, f"A{row}", name)
    value_cell(ws, val_cell, light=light)
    ref_cell(ws, f"C{row}", rng, light=light)
    for col in "DE":
        style(ws, f"{col}{row}", None,
              fill_=fill(C_VLIGHT if light else C_WHITE), border=bdr)

for row, name, val_cell, unit, limit in BIOLOGICAL:
    ws.row_dimensions[row].height = 15
    light = (row % 2 == 0)
    label(ws, f"G{row}", name)
    value_cell(ws, val_cell, light=light)
    ref_cell(ws, f"I{row}", unit, light=light)
    ref_cell(ws, f"J{row}", limit, light=light)
    style(ws, f"K{row}", None, fill_=fill(C_VLIGHT if light else C_WHITE), border=bdr)
    style(ws, f"F{row}", None, fill_=fill(C_WHITE))

# Fill empty biological rows (48-50)
for row in range(48, 51):
    for col in "GHIJK":
        style(ws, f"{col}{row}", None,
              fill_=fill(C_VLIGHT if row % 2 == 0 else C_WHITE), border=bdr)
    style(ws, f"F{row}", None, fill_=fill(C_WHITE))

ws.row_dimensions[51].height = 6  # spacer


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 6 — TRACE METALS  (rows 52-67)
# ══════════════════════════════════════════════════════════════════════════════

ws.row_dimensions[52].height = 20
section_header(ws, "A52", "TRACE METALS  (mg/L)", span_end="L52")

ws.row_dimensions[53].height = 14
for cell, text in [("A53","Metal"),("B53","Result"),("C53","CA/EPA Limit"),("D53","—"),("E53","Status"),
                    ("G53","Metal"),("H53","Result"),("I53","CA/EPA Limit"),("J53","—"),("K53","Status")]:
    col_hdr(ws, cell, text)
style(ws, "F53", None, fill_=fill(C_WHITE))

# CA Title 22 / EPA limits for irrigation use (mg/L)
METALS_LEFT = [
    (54, "Aluminum (Al)",    "B54", 5.00),
    (55, "Arsenic (As)",     "B55", 0.10),
    (56, "Barium (Ba)",      "B56", 1.00),
    (57, "Beryllium (Be)",   "B57", 0.10),
    (58, "Cadmium (Cd)",     "B58", 0.01),
    (59, "Chromium (Cr)",    "B59", 0.10),
    (60, "Cobalt (Co)",      "B60", 0.05),
    (61, "Copper (Cu)",      "B61", 0.20),
]
METALS_RIGHT = [
    (54, "Lead (Pb)",         "H54", 5.00),
    (55, "Mercury (Hg)",      "H55", 0.001),
    (56, "Molybdenum (Mo)",   "H56", 0.01),
    (57, "Nickel (Ni)",       "H57", 0.20),
    (58, "Selenium (Se)",     "H58", 0.02),
    (59, "Silver (Ag)",       "H59", 0.10),
    (60, "Zinc (Zn)",         "H60", 2.00),
    (61, "Lithium (Li)",      "H61", 2.50),
    (62, "Vanadium (V)",      "H62", 0.10),
]

for row, name, val_cell, limit in METALS_LEFT:
    ws.row_dimensions[row].height = 14
    light = (row % 2 == 0)
    label(ws, f"A{row}", name)
    value_cell(ws, val_cell, light=light)
    ref_cell(ws, f"C{row}", limit, light=light)
    style(ws, f"D{row}", None, fill_=fill(C_VLIGHT if light else C_WHITE), border=bdr)
    status_formula(ws, f"E{row}",
                   f'=IF(OR({val_cell}="",{val_cell}="nd"),"nd",IF({val_cell}<={limit},"Pass","Fail"))')
    ws[f"E{row}"].fill = fill(C_VLIGHT if light else C_WHITE)

for row, name, val_cell, limit in METALS_RIGHT:
    ws.row_dimensions[row].height = 14
    light = (row % 2 == 0)
    label(ws, f"G{row}", name)
    value_cell(ws, val_cell, light=light)
    ref_cell(ws, f"I{row}", limit, light=light)
    style(ws, f"J{row}", None, fill_=fill(C_VLIGHT if light else C_WHITE), border=bdr)
    status_formula(ws, f"K{row}",
                   f'=IF(OR({val_cell}="",{val_cell}="nd"),"nd",IF({val_cell}<={limit},"Pass","Fail"))')
    ws[f"K{row}"].fill = fill(C_VLIGHT if light else C_WHITE)
    style(ws, f"F{row}", None, fill_=fill(C_WHITE))

# Fill empty left cells for rows 62
for row in (62,):
    for col in "ABCDE":
        style(ws, f"{col}{row}", None,
              fill_=fill(C_VLIGHT if row % 2 == 0 else C_WHITE), border=bdr)
    style(ws, f"F{row}", None, fill_=fill(C_WHITE))

ws.row_dimensions[63].height = 6  # spacer


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 7 — NOTES  (rows 64-68)
# ══════════════════════════════════════════════════════════════════════════════

ws.row_dimensions[64].height = 20
section_header(ws, "A64", "NOTES & INTERPRETATION", span_end="L64")
ws.merge_cells("A65:L68")
style(ws, "A65", None,
      fill_=fill(C_WHITE),
      fnt=font(size=10),
      align=Alignment(horizontal="left", vertical="top", wrap_text=True),
      border=bdr)
for row in range(65, 69):
    ws.row_dimensions[row].height = 18


# ══════════════════════════════════════════════════════════════════════════════
# FOOTER
# ══════════════════════════════════════════════════════════════════════════════

ws.row_dimensions[69].height = 14
ws.merge_cells("A69:L69")
style(ws, "A69",
      "Limits: CA Title 22 Recycled Water / EPA 503 / FAO Irrigation Water Quality Guidelines",
      fill_=fill(C_LBLUE),
      fnt=font(italic=True, size=8, color="444444"),
      align=center())


# ── Print settings ─────────────────────────────────────────────────────────
from openpyxl.worksheet.page import PageMargins
ws.page_setup.orientation  = "landscape"
ws.page_setup.paperSize    = 9   # A4
ws.page_setup.fitToWidth   = 1
ws.page_setup.fitToHeight  = 0
ws.page_margins = PageMargins(left=0.4, right=0.4, top=0.5, bottom=0.5)

# ── Save ───────────────────────────────────────────────────────────────────
OUT.parent.mkdir(parents=True, exist_ok=True)
wb.save(OUT)
print(f"Created: {OUT}")
