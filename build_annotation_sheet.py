"""Build the HausaCS annotation workbook."""

from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, GradientFill
)
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule, Rule, FormulaRule
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
import openpyxl

# ── colour palette ────────────────────────────────────────────────────────────
NAVY      = "1F3864"
BLUE_HDR  = "2E75B6"
BLUE_LITE = "D6E4F0"
GREEN     = "1F7038"
GREEN_LT  = "E2EFDA"
AMBER     = "C65911"
AMBER_LT  = "FCE4D6"
GRAY_HDR  = "404040"
GRAY_LT   = "F2F2F2"
WHITE     = "FFFFFF"
YELLOW    = "FFF2CC"
PURPLE    = "7030A0"
PURPLE_LT = "EAD1DC"

def hfill(color): return PatternFill("solid", fgColor=color)
def bold(size=10, color="000000", italic=False):
    return Font(name="Arial", bold=True, size=size, color=color, italic=italic)
def reg(size=10, color="000000", italic=False):
    return Font(name="Arial", size=size, color=color, italic=italic)
def border_thin(sides="all"):
    s = Side(style="thin", color="BFBFBF")
    none = Side(style=None)
    if sides == "all":
        return Border(left=s, right=s, top=s, bottom=s)
    b = Border()
    for side in sides.split(","):
        setattr(b, side.strip(), s)
    return b
def center(): return Alignment(horizontal="center", vertical="center", wrap_text=True)
def left():   return Alignment(horizontal="left",   vertical="center", wrap_text=True)

wb = Workbook()

# ══════════════════════════════════════════════════════════════════════════════
# SHEET 1 — INSTRUCTIONS
# ══════════════════════════════════════════════════════════════════════════════
ws_inst = wb.active
ws_inst.title = "📋 Instructions"

ws_inst.column_dimensions["A"].width = 4
ws_inst.column_dimensions["B"].width = 28
ws_inst.column_dimensions["C"].width = 60
ws_inst.column_dimensions["D"].width = 40

def inst_row(ws, row, label, value, note="", label_bold=True):
    ws.merge_cells(f"B{row}:B{row}")
    ws.merge_cells(f"C{row}:C{row}")
    c_b = ws.cell(row=row, column=2, value=label)
    c_b.font = bold(10) if label_bold else reg(10)
    c_b.fill = hfill(BLUE_LITE)
    c_b.border = border_thin()
    c_b.alignment = left()
    c_c = ws.cell(row=row, column=3, value=value)
    c_c.font = reg(10)
    c_c.border = border_thin()
    c_c.alignment = left()
    if note:
        c_d = ws.cell(row=row, column=4, value=note)
        c_d.font = reg(9, italic=True, color="595959")
        c_d.border = border_thin()
        c_d.alignment = left()
    ws.row_dimensions[row].height = 28

# Title banner
ws_inst.merge_cells("A1:D1")
t = ws_inst.cell(1, 1, "HausaCS — Annotation Guidelines & Workbook Instructions")
t.font = bold(14, WHITE)
t.fill = hfill(NAVY)
t.alignment = center()
ws_inst.row_dimensions[1].height = 36

ws_inst.merge_cells("A2:D2")
s = ws_inst.cell(2, 1, "Hausa-English Code-Switched Social Media Corpus  |  v1.0  |  CC-BY 4.0")
s.font = reg(10, "FFFFFF", italic=True)
s.fill = hfill(BLUE_HDR)
s.alignment = center()

# ── Section headers helper ───────────────────────────────────────────────────
def section(ws, row, title):
    ws.merge_cells(f"A{row}:D{row}")
    c = ws.cell(row, 1, f"  {title}")
    c.font = bold(11, WHITE)
    c.fill = hfill(BLUE_HDR)
    c.alignment = left()
    ws.row_dimensions[row].height = 24

section(ws_inst, 4,  "1.  OVERVIEW")
inst_row(ws_inst, 5,  "Purpose",           "Annotate 2,000 social media sentences for Language ID and Sentiment.")
inst_row(ws_inst, 6,  "Your sheets",       "'📝 Annotate' — enter labels here.\n'📊 Dashboard' — live progress.\n'⚖️ IAA' — agreement calculator.")
inst_row(ws_inst, 7,  "Column cheat-sheet","See column descriptions below and in row 1 of the Annotate sheet.")
inst_row(ws_inst, 8,  "When in doubt",     "Use the Notes column. Leave Confidence = 1 for uncertain rows.")

section(ws_inst, 10, "2.  LANGUAGE IDENTIFICATION")
inst_row(ws_inst, 11, "HAUSA-ONLY",        "All words are Hausa (proper nouns, numbers, loan-words count as Hausa).",
         "Example: 'Sannu, kina kwana?'")
inst_row(ws_inst, 12, "ENGLISH-ONLY",      "All words are English (proper nouns / numbers excluded).",
         "Example: 'How are you today? I'm doing great!'")
inst_row(ws_inst, 13, "CODE-SWITCHED",     "Sentence contains both Hausa AND English words.",
         "Example: 'Ina son this movie'")
inst_row(ws_inst, 14, "Loan-words",        "Hausa-ised English words count as HAUSA.",
         "'fimu' (film), 'tebur' (table) → Hausa")
inst_row(ws_inst, 15, "Discourse markers", "Hausa markers in English context → CODE-SWITCHED.",
         "'kai' (excl.), 'kuma' (and) in English sentence")
inst_row(ws_inst, 16, "Transliteration",   "Romanised Hausa (not typed in ajami) → still Hausa.",
         "No change to label")
inst_row(ws_inst, 17, "Emojis / numbers",  "Ignore when deciding the language class.",
         "'I have 10 naira' → English (ignore '10')")

section(ws_inst, 19, "3.  SENTIMENT")
inst_row(ws_inst, 20, "POSITIVE",          "Approval, joy, gratitude, agreement, praise.",
         "Hausa cues: Na gode, Kyakkyawa, Alhamdu")
inst_row(ws_inst, 21, "NEGATIVE",          "Disapproval, frustration, criticism, anger.",
         "Hausa cues: Mummunar, Banza, Wahala")
inst_row(ws_inst, 22, "NEUTRAL",           "Factual / informational — no evaluative stance.",
         "Example: 'The match is on Saturday at 3 PM.'")
inst_row(ws_inst, 23, "MIXED",             "Sentence contains BOTH positive AND negative valence.",
         "Example: 'I love the song but the video is bad'")
inst_row(ws_inst, 24, "Sarcasm",           "Mark as the INTENDED sentiment (usually NEGATIVE).",
         "Add note: 'sarcastic'")
inst_row(ws_inst, 25, "Emoji hints",       "😂👍❤️🔥 → usually POSITIVE  |  😤🤦💔😒 → usually NEGATIVE",
         "Context overrides emoji if they conflict")

section(ws_inst, 27, "4.  TOKEN TAGS (code-switched rows only)")
inst_row(ws_inst, 28, "Format",            "List Hausa tokens, separated by commas, in 'Hausa Tokens' column.",
         "Do the same for English. Leave 'Ambiguous' for borderline cases.")
inst_row(ws_inst, 29, "Loan-words",        "Put in 'Hausa Tokens' — NOT in Ambiguous.",
         "'fimu', 'mota', 'tebur'")
inst_row(ws_inst, 30, "Intra-word CS",     "Put the whole word in Ambiguous and add a note.",
         "Example: 'lovin' → [AMB] + note 'HAU-suffix on ENG stem'")
inst_row(ws_inst, 31, "Named entities",    "People / place names → Ambiguous.",
         "'Amina', 'Abuja', 'Kano'")

section(ws_inst, 33, "5.  CONFIDENCE SCORES")
inst_row(ws_inst, 34, "3 — High",          "You are certain about both labels.",  "Aim for ≥ 80% of rows")
inst_row(ws_inst, 35, "2 — Medium",        "One label is uncertain; add a note.", "Flag for discussion")
inst_row(ws_inst, 36, "1 — Low",           "Both labels uncertain; add a note.",  "Will go to 3rd annotator")

section(ws_inst, 38, "6.  INTER-ANNOTATOR AGREEMENT (IAA)")
inst_row(ws_inst, 39, "Overlap rows",      "20% of rows (IDs 1–400) will be annotated by ALL annotators.",
         "Do NOT skip these even if assigned to another annotator")
inst_row(ws_inst, 40, "Target κ",          "Language ID: κ ≥ 0.75  |  Sentiment: κ ≥ 0.65",
         "Use the '⚖️ IAA' sheet to check your agreement")
inst_row(ws_inst, 41, "Disagreements",     "Discuss with team. Use Notes column to record rationale.",
         "3rd annotator breaks ties on Confidence=1 rows")

# ══════════════════════════════════════════════════════════════════════════════
# SHEET 2 — MAIN ANNOTATION SHEET
# ══════════════════════════════════════════════════════════════════════════════
ws_ann = wb.create_sheet("📝 Annotate")

# Column widths
col_widths = {
    "A": 6,   # ID
    "B": 55,  # Raw Text
    "C": 14,  # Platform
    "D": 12,  # LID Label
    "E": 30,  # Hausa Tokens
    "F": 30,  # English Tokens
    "G": 20,  # Ambiguous Tokens
    "H": 12,  # Sentiment
    "I": 10,  # Annotator
    "J": 8,   # Confidence
    "K": 35,  # Notes
    "L": 12,  # IAA overlap?
}
for col, width in col_widths.items():
    ws_ann.column_dimensions[col].width = width

# Freeze panes
ws_ann.freeze_panes = "B2"

# Header row
headers = [
    ("A1", "ID",              NAVY),
    ("B1", "Raw Text",        NAVY),
    ("C1", "Platform",        NAVY),
    ("D1", "Language Class\n(HAUSA-ONLY / ENGLISH-ONLY / CODE-SWITCHED)", BLUE_HDR),
    ("E1", "Hausa Tokens\n(CS rows — comma separated)", BLUE_HDR),
    ("F1", "English Tokens\n(CS rows — comma separated)", BLUE_HDR),
    ("G1", "Ambiguous Tokens\n(loan-words, names, intra-word)", BLUE_HDR),
    ("H1", "Sentiment\n(POSITIVE / NEGATIVE / NEUTRAL / MIXED)", GREEN),
    ("I1", "Annotator",       GRAY_HDR),
    ("J1", "Confidence\n(1 Low / 2 Med / 3 High)", AMBER),
    ("K1", "Notes / Rationale", GRAY_HDR),
    ("L1", "IAA Overlap?\n(Y = annotate even if not yours)", PURPLE),
]
for cell_ref, label, color in headers:
    c = ws_ann[cell_ref]
    c.value = label
    c.font = bold(9, WHITE)
    c.fill = hfill(color)
    c.alignment = center()
    c.border = border_thin()
ws_ann.row_dimensions[1].height = 40

# ── Data validations ──────────────────────────────────────────────────────────
dv_lid  = DataValidation(type="list",
    formula1='"HAUSA-ONLY,ENGLISH-ONLY,CODE-SWITCHED"', allow_blank=True)
dv_sent = DataValidation(type="list",
    formula1='"POSITIVE,NEGATIVE,NEUTRAL,MIXED"', allow_blank=True)
dv_conf = DataValidation(type="list",
    formula1='"1,2,3"', allow_blank=True)
dv_platf = DataValidation(type="list",
    formula1='"Facebook,Twitter/X,Instagram,TikTok,Nairaland,Other"', allow_blank=True)
dv_iaa  = DataValidation(type="list", formula1='"Y,N"', allow_blank=True)
dv_ann  = DataValidation(type="list",
    formula1='"Annotator 1,Annotator 2,Annotator 3"', allow_blank=True)

for dv in [dv_lid, dv_sent, dv_conf, dv_platf, dv_iaa, dv_ann]:
    ws_ann.add_data_validation(dv)

# Apply to 2,001 rows (1 header + 2,000 data rows)
dv_lid.sqref  = "D2:D2001"
dv_sent.sqref = "H2:H2001"
dv_conf.sqref = "J2:J2001"
dv_platf.sqref = "C2:C2001"
dv_iaa.sqref  = "L2:L2001"
dv_ann.sqref  = "I2:I2001"

# ── Sample annotation rows ────────────────────────────────────────────────────
sample_data = [
    [1,  'Na gode for this amazing tutorial, really helped me! 🙏',
     "Twitter/X", "CODE-SWITCHED",
     "Na gode, wannan", "for this amazing tutorial, really helped me!",
     "", "POSITIVE", "Annotator 1", 3,
     "Na gode = thank you (Hausa)", "Y"],

    [2,  'This political situation is mummunar, mun kasa mai hankali. So frustrated!',
     "Facebook", "CODE-SWITCHED",
     "mummunar, mun kasa mai hankali", "This political situation is, So frustrated!",
     "", "NEGATIVE", "Annotator 1", 3,
     "mummunar=terrible; mun kasa mai hankali=we cannot think clearly", "Y"],

    [3,  'The meeting is on Friday, kuma mun aiki da 3pm.',
     "Facebook", "CODE-SWITCHED",
     "kuma mun aiki da", "The meeting is on Friday,",
     "", "NEUTRAL", "Annotator 1", 3,
     "kuma mun aiki da = and we work at", "Y"],

    [4,  'Sannu, kina kwana? Ai na fine, alhamdulillah.',
     "Facebook", "HAUSA-ONLY",
     "", "", "", "POSITIVE", "Annotator 1", 3,
     "Pure Hausa. Alhamdulillah = praise be to God", "Y"],

    [5,  'How are you doing today? I\'m doing great, honestly!',
     "Twitter/X", "ENGLISH-ONLY",
     "", "", "", "POSITIVE", "Annotator 1", 3,
     "Pure English", "Y"],

    [6,  'Ba su like this idea ba, dan Allah.',
     "Twitter/X", "CODE-SWITCHED",
     "Ba su, ba, dan Allah", "like this idea",
     "", "NEGATIVE", "Annotator 1", 3,
     "Hausa negation Ba...ba wraps English VP. Dan Allah = please", "Y"],

    [7,  'Kai, wannan film is really something else. Kyakkyawa!',
     "Instagram", "CODE-SWITCHED",
     "Kai, wannan, Kyakkyawa", "film is really something else.",
     "", "POSITIVE", "Annotator 1", 3,
     "Kai=wow (excl.); Kyakkyawa=beautiful", "Y"],

    [8,  'Na gode for this amazing song, but the video is mummunar.',
     "Facebook", "CODE-SWITCHED",
     "Na gode, mummunar", "for this amazing song but the video is",
     "", "MIXED", "Annotator 1", 2,
     "MIXED: positive about song, negative about video", "Y"],

    [9,  'I went to the kasuwa yesterday to buy tomatoes.',
     "Twitter/X", "CODE-SWITCHED",
     "kasuwa", "I went to the yesterday to buy tomatoes.",
     "", "NEUTRAL", "Annotator 1", 3,
     "kasuwa = market (Hausa). Single Hausa noun = CS", "Y"],

    [10, 'Wannan ranar tana da kyau, I\'m really happy today! 😊',
     "Instagram", "CODE-SWITCHED",
     "Wannan ranar tana da kyau", "I'm really happy today!",
     "", "POSITIVE", "Annotator 1", 3,
     "Wannan ranar tana da kyau = Today is beautiful", "Y"],
]

row_colors = [WHITE, GRAY_LT]
for i, row in enumerate(sample_data):
    r = i + 2
    fill_color = row_colors[i % 2]
    for j, val in enumerate(row):
        col = j + 1
        c = ws_ann.cell(r, col, val)
        c.border = border_thin()
        c.font = reg(9)
        c.alignment = left()
        if fill_color != WHITE:
            c.fill = hfill(fill_color)
    ws_ann.row_dimensions[r].height = 22

# ── Conditional formatting ────────────────────────────────────────────────────
# LID column: colour by class
for lang, color in [("HAUSA-ONLY", "E2EFDA"), ("ENGLISH-ONLY", "DDEBF7"), ("CODE-SWITCHED", "FFF2CC")]:
    ws_ann.conditional_formatting.add(
        f"D2:D2001",
        FormulaRule(formula=[f'D2="{lang}"'], fill=hfill(color)))

# Sentiment column
for sent, color in [("POSITIVE", "E2EFDA"), ("NEGATIVE", "FCE4D6"),
                     ("NEUTRAL", "DDEBF7"), ("MIXED", "EAD1DC")]:
    ws_ann.conditional_formatting.add(
        f"H2:H2001",
        FormulaRule(formula=[f'H2="{sent}"'], fill=hfill(color)))

# Confidence: low = amber highlight
ws_ann.conditional_formatting.add(
    "J2:J2001",
    FormulaRule(formula=['J2=1'], fill=hfill(AMBER_LT)))

# IAA overlap = Y: purple highlight
ws_ann.conditional_formatting.add(
    "L2:L2001",
    FormulaRule(formula=['L2="Y"'], fill=hfill(PURPLE_LT)))

# ══════════════════════════════════════════════════════════════════════════════
# SHEET 3 — DASHBOARD
# ══════════════════════════════════════════════════════════════════════════════
ws_dash = wb.create_sheet("📊 Dashboard")
ws_dash.column_dimensions["A"].width = 3
ws_dash.column_dimensions["B"].width = 32
ws_dash.column_dimensions["C"].width = 16
ws_dash.column_dimensions["D"].width = 16
ws_dash.column_dimensions["E"].width = 16
ws_dash.column_dimensions["F"].width = 22

# Banner
ws_dash.merge_cells("A1:F1")
c = ws_dash.cell(1, 1, "HausaCS  |  Annotation Progress Dashboard")
c.font = bold(14, WHITE); c.fill = hfill(NAVY); c.alignment = center()
ws_dash.row_dimensions[1].height = 36

ws_dash.merge_cells("A2:F2")
c = ws_dash.cell(2, 1, "Formulas update automatically as you annotate. Target: 2,000 sentences.")
c.font = reg(10, "595959", italic=True); c.fill = hfill(BLUE_LITE); c.alignment = center()

def dash_section(ws, row, title):
    ws.merge_cells(f"A{row}:F{row}")
    c = ws.cell(row, 1, f"  {title}")
    c.font = bold(10, WHITE); c.fill = hfill(BLUE_HDR); c.alignment = left()
    ws.row_dimensions[row].height = 22

def dash_row(ws, row, label, formula_c, formula_d="", formula_e="", note=""):
    ws.cell(row, 2, label).font = reg(10); ws.cell(row, 2).border = border_thin()
    ws.cell(row, 2).fill = hfill(BLUE_LITE); ws.cell(row, 2).alignment = left()
    for col, formula in [(3, formula_c), (4, formula_d), (5, formula_e)]:
        c = ws.cell(row, col, formula)
        c.font = bold(11, NAVY) if formula else reg(10)
        c.border = border_thin(); c.alignment = center()
        c.fill = hfill(WHITE)
    if note:
        c2 = ws.cell(row, 6, note)
        c2.font = reg(9, "595959", italic=True); c2.border = border_thin(); c2.alignment = left()
    ws.row_dimensions[row].height = 22

# ── Overall progress ──────────────────────────────────────────────────────────
# Section header on row 4
ws_dash.merge_cells("A4:B4")
c4 = ws_dash.cell(4, 1, "  OVERALL PROGRESS")
c4.font = bold(10, WHITE); c4.fill = hfill(BLUE_HDR); c4.alignment = left()
ws_dash.row_dimensions[4].height = 22
# Sub-headers in separate columns (not merged)
for col, label in [(3, "Count"), (4, "% of 2000"), (5, "Target"), (6, "Notes")]:
    c = ws_dash.cell(4, col, label)
    c.font = bold(9, WHITE); c.fill = hfill(BLUE_HDR); c.alignment = center()

dash_row(ws_dash, 5,  "Total rows entered",
    '=COUNTA(\'📝 Annotate\'!A2:A2001)',
    '=IFERROR(C5/2000,0)',
    "2,000", "Includes sample rows 1-10")
dash_row(ws_dash, 6,  "Rows with LID label",
    '=COUNTIF(\'📝 Annotate\'!D2:D2001,"<>"&"")',
    '=IFERROR(C6/2000,0)', "2,000")
dash_row(ws_dash, 7,  "Rows with Sentiment label",
    '=COUNTIF(\'📝 Annotate\'!H2:H2001,"<>"&"")',
    '=IFERROR(C7/2000,0)', "2,000")
dash_row(ws_dash, 8,  "Rows with both labels complete",
    '=SUMPRODUCT((\'📝 Annotate\'!D2:D2001<>"")*'
    '(\'📝 Annotate\'!H2:H2001<>""))',
    '=IFERROR(C8/2000,0)', "2,000")
dash_row(ws_dash, 9, "Low confidence rows (flag 1)",
    '=COUNTIF(\'📝 Annotate\'!J2:J2001,1)',
    '=IFERROR(C9/C8,0)', "<5%", "Send to 3rd annotator")

# ── LID distribution ──────────────────────────────────────────────────────────
ws_dash.merge_cells("A11:B11")
c11 = ws_dash.cell(11, 1, "  LANGUAGE CLASS DISTRIBUTION")
c11.font = bold(10, WHITE); c11.fill = hfill(BLUE_HDR); c11.alignment = left()
ws_dash.row_dimensions[11].height = 22
for col, label in [(3, "Count"), (4, "% of labelled"), (5, "Target %")]:
    c = ws_dash.cell(11, col, label)
    c.font = bold(9, WHITE); c.fill = hfill(BLUE_HDR); c.alignment = center()

dash_row(ws_dash, 12, "HAUSA-ONLY",
    '=COUNTIF(\'📝 Annotate\'!D2:D2001,"HAUSA-ONLY")',
    '=IFERROR(C12/C6,0)', "30%")
dash_row(ws_dash, 13, "ENGLISH-ONLY",
    '=COUNTIF(\'📝 Annotate\'!D2:D2001,"ENGLISH-ONLY")',
    '=IFERROR(C13/C6,0)', "30%")
dash_row(ws_dash, 14, "CODE-SWITCHED",
    '=COUNTIF(\'📝 Annotate\'!D2:D2001,"CODE-SWITCHED")',
    '=IFERROR(C14/C6,0)', "40%")

# ── Sentiment distribution ────────────────────────────────────────────────────
ws_dash.merge_cells("A16:B16")
c16 = ws_dash.cell(16, 1, "  SENTIMENT DISTRIBUTION")
c16.font = bold(10, WHITE); c16.fill = hfill(BLUE_HDR); c16.alignment = left()
ws_dash.row_dimensions[16].height = 22
for col, label in [(3, "Count"), (4, "% of labelled"), (5, "Target %")]:
    c = ws_dash.cell(16, col, label)
    c.font = bold(9, WHITE); c.fill = hfill(BLUE_HDR); c.alignment = center()

for r, (label, pct) in enumerate([
    ("POSITIVE", "25%"), ("NEGATIVE", "20%"), ("NEUTRAL", "45%"), ("MIXED", "10%")
], start=17):
    dash_row(ws_dash, r, label,
        f'=COUNTIF(\'📝 Annotate\'!H2:H2001,"{label}")',
        f'=IFERROR(C{r}/C7,0)', pct)

# ── Platform breakdown ────────────────────────────────────────────────────────
ws_dash.merge_cells("A22:B22")
c22 = ws_dash.cell(22, 1, "  PLATFORM BREAKDOWN")
c22.font = bold(10, WHITE); c22.fill = hfill(BLUE_HDR); c22.alignment = left()
ws_dash.row_dimensions[22].height = 22
for col, label in [(3, "Count"), (4, "% of total"), (5, "Target %")]:
    c = ws_dash.cell(22, col, label)
    c.font = bold(9, WHITE); c.fill = hfill(BLUE_HDR); c.alignment = center()

for r, (plat, tgt) in enumerate([
    ("Facebook", "40%"), ("Twitter/X", "35%"), ("Instagram", "15%"),
    ("TikTok", "5%"), ("Other", "5%")
], start=23):
    dash_row(ws_dash, r, plat,
        f'=COUNTIF(\'📝 Annotate\'!C2:C2001,"{plat}")',
        f'=IFERROR(C{r}/C5,0)', tgt)

# ── Annotator workload ────────────────────────────────────────────────────────
ws_dash.merge_cells("A29:B29")
c29 = ws_dash.cell(29, 1, "  ANNOTATOR WORKLOAD")
c29.font = bold(10, WHITE); c29.fill = hfill(BLUE_HDR); c29.alignment = left()
ws_dash.row_dimensions[29].height = 22
for col, label in [(3, "Rows labelled"), (4, "Target")]:
    c = ws_dash.cell(29, col, label)
    c.font = bold(9, WHITE); c.fill = hfill(BLUE_HDR); c.alignment = center()

for r, (ann, tgt) in enumerate([
    ("Annotator 1", "800"), ("Annotator 2", "600"), ("Annotator 3", "600")
], start=30):
    dash_row(ws_dash, r, ann,
        f'=COUNTIF(\'📝 Annotate\'!I2:I2001,"{ann}")', tgt)

# Number format for percentage cells
for row in range(5, 33):
    for col in [4]:
        c = ws_dash.cell(row, col)
        c.number_format = "0.0%"

# ══════════════════════════════════════════════════════════════════════════════
# SHEET 4 — IAA CALCULATOR
# ══════════════════════════════════════════════════════════════════════════════
ws_iaa = wb.create_sheet("⚖️ IAA Calculator")
ws_iaa.column_dimensions["A"].width = 4
ws_iaa.column_dimensions["B"].width = 32
ws_iaa.column_dimensions["C"].width = 20
ws_iaa.column_dimensions["D"].width = 20
ws_iaa.column_dimensions["E"].width = 20
ws_iaa.column_dimensions["F"].width = 28

ws_iaa.merge_cells("A1:F1")
c = ws_iaa.cell(1, 1, "Inter-Annotator Agreement Calculator  (Cohen's κ)")
c.font = bold(13, WHITE); c.fill = hfill(NAVY); c.alignment = center()
ws_iaa.row_dimensions[1].height = 36

ws_iaa.merge_cells("A2:F2")
c = ws_iaa.cell(2, 1,
    "Paste your overlap rows (IDs 1–400) below. Enter each annotator's labels in columns C and D.")
c.font = reg(10, "595959", italic=True); c.fill = hfill(BLUE_LITE); c.alignment = center()

# Instructions
section_text = [
    (4,  "HOW TO USE THIS SHEET"),
    (5,  "1. Copy rows 1–400 from the '📝 Annotate' sheet."),
    (6,  "2. Paste Annotator 1's Language Class labels in column C."),
    (7,  "3. Paste Annotator 2's Language Class labels in column D."),
    (8,  "4. Paste their Sentiment labels in columns E and F respectively."),
    (9,  "5. Scroll to the summary table at the bottom to see κ."),
    (10, "   κ ≥ 0.75 = good for LID  |  κ ≥ 0.65 = acceptable for Sentiment"),
    (11, "   If κ < target: review your disagreements and update guidelines."),
]
for row, text in section_text:
    ws_iaa.merge_cells(f"B{row}:F{row}")
    c = ws_iaa.cell(row, 2, text)
    c.font = bold(10) if row == 4 else reg(10)
    c.fill = hfill(BLUE_LITE if row == 4 else WHITE)
    c.border = border_thin()
    c.alignment = left()
    ws_iaa.row_dimensions[row].height = 22

# Header for data entry
ws_iaa.merge_cells("A13:F13")
c = ws_iaa.cell(13, 1, "  OVERLAP DATA (rows 1–400)  — Paste annotator labels below")
c.font = bold(10, WHITE); c.fill = hfill(BLUE_HDR); c.alignment = left()
ws_iaa.row_dimensions[13].height = 22

iaa_hdrs = [("B14","Row ID"), ("C14","Ann 1 — LID"), ("D14","Ann 2 — LID"),
            ("E14","Ann 1 — Sentiment"), ("F14","Ann 2 — Sentiment")]
for ref, label in iaa_hdrs:
    c = ws_iaa[ref]
    c.value = label; c.font = bold(9, WHITE); c.fill = hfill(GRAY_HDR)
    c.alignment = center(); c.border = border_thin()

# Add 400 empty rows with validation
dv_lid2  = DataValidation(type="list",
    formula1='"HAUSA-ONLY,ENGLISH-ONLY,CODE-SWITCHED"', allow_blank=True)
dv_sent2 = DataValidation(type="list",
    formula1='"POSITIVE,NEGATIVE,NEUTRAL,MIXED"', allow_blank=True)
ws_iaa.add_data_validation(dv_lid2)
ws_iaa.add_data_validation(dv_sent2)
dv_lid2.sqref  = "C15:D414"
dv_sent2.sqref = "E15:F414"

for r in range(15, 415):
    for col in [2, 3, 4, 5, 6]:
        c = ws_iaa.cell(r, col, "")
        c.border = border_thin()
        c.fill = hfill(WHITE if r % 2 == 0 else GRAY_LT)
        c.alignment = center()
    ws_iaa.cell(r, 2, r - 14)  # auto-fill row ID

# ── κ Summary block ───────────────────────────────────────────────────────────
krow = 418
ws_iaa.merge_cells(f"A{krow}:F{krow}")
c = ws_iaa.cell(krow, 1, "  COHEN'S κ SUMMARY  (auto-calculated from data above)")
c.font = bold(10, WHITE); c.fill = hfill(GREEN); c.alignment = left()
ws_iaa.row_dimensions[krow].height = 24

# For LID agreement (3 classes)
krow += 1
ws_iaa.cell(krow, 2, "Task").font = bold(10)
ws_iaa.cell(krow, 3, "Observed Agreement (Po)").font = bold(9)
ws_iaa.cell(krow, 4, "Expected Agreement (Pe)").font = bold(9)
ws_iaa.cell(krow, 5, "Cohen's κ").font = bold(10)
ws_iaa.cell(krow, 6, "Interpretation").font = bold(9)
for col in range(2, 7):
    ws_iaa.cell(krow, col).fill = hfill(BLUE_LITE)
    ws_iaa.cell(krow, col).border = border_thin()
    ws_iaa.cell(krow, col).alignment = center()

krow += 1
n_rows = 400

# Po LID = fraction of rows where C=D (among non-empty)
po_lid_formula  = (f'=SUMPRODUCT((C15:C414=D15:D414)*'
                   f'(C15:C414<>"")*(D15:D414<>""))'
                   f'/SUMPRODUCT((C15:C414<>"")*(D15:D414<>""))')

# Pe LID (simplified — marginal product sum for 3 classes)
pe_lid_formula = (
    '=LET(n,SUMPRODUCT((C15:C414<>"")*(D15:D414<>"")), '
    'p1A,COUNTIF(C15:C414,"HAUSA-ONLY")/n, '
    'p1B,COUNTIF(D15:D414,"HAUSA-ONLY")/n, '
    'p2A,COUNTIF(C15:C414,"ENGLISH-ONLY")/n, '
    'p2B,COUNTIF(D15:D414,"ENGLISH-ONLY")/n, '
    'p3A,COUNTIF(C15:C414,"CODE-SWITCHED")/n, '
    'p3B,COUNTIF(D15:D414,"CODE-SWITCHED")/n, '
    'p1A*p1B+p2A*p2B+p3A*p3B)'
)

kappa_lid = f'=IFERROR((C{krow}-D{krow})/(1-D{krow}),"N/A")'
interp_lid = (f'=IF(E{krow}="N/A","Enter data above",'
              f'IF(E{krow}>=0.8,"✅ Almost perfect",'
              f'IF(E{krow}>=0.75,"✅ Meets LID target",'
              f'IF(E{krow}>=0.61,"⚠️ Substantial (review)",'
              f'"❌ Below target — revise guidelines"))))')

for col, val, nf in [
    (2, "Language Identification (LID)", None),
    (3, po_lid_formula, "0.000"),
    (4, pe_lid_formula, "0.000"),
    (5, kappa_lid, "0.000"),
    (6, interp_lid, None),
]:
    c = ws_iaa.cell(krow, col, val)
    c.border = border_thin(); c.alignment = center()
    if nf: c.number_format = nf
    c.font = bold(10) if col == 5 else reg(10)

krow += 1
po_sent = (f'=SUMPRODUCT((E15:E414=F15:F414)*'
           f'(E15:E414<>"")*(F15:F414<>""))'
           f'/SUMPRODUCT((E15:E414<>"")*(F15:F414<>""))')
pe_sent = (
    '=LET(n,SUMPRODUCT((E15:E414<>"")*(F15:F414<>"")), '
    'p1A,COUNTIF(E15:E414,"POSITIVE")/n, '
    'p1B,COUNTIF(F15:F414,"POSITIVE")/n, '
    'p2A,COUNTIF(E15:E414,"NEGATIVE")/n, '
    'p2B,COUNTIF(F15:F414,"NEGATIVE")/n, '
    'p3A,COUNTIF(E15:E414,"NEUTRAL")/n, '
    'p3B,COUNTIF(F15:F414,"NEUTRAL")/n, '
    'p4A,COUNTIF(E15:E414,"MIXED")/n, '
    'p4B,COUNTIF(F15:F414,"MIXED")/n, '
    'p1A*p1B+p2A*p2B+p3A*p3B+p4A*p4B)'
)
kappa_sent = f'=IFERROR((C{krow}-D{krow})/(1-D{krow}),"N/A")'
interp_sent = (f'=IF(E{krow}="N/A","Enter data above",'
               f'IF(E{krow}>=0.8,"✅ Almost perfect",'
               f'IF(E{krow}>=0.65,"✅ Meets Sentiment target",'
               f'IF(E{krow}>=0.41,"⚠️ Moderate (review)",'
               f'"❌ Below target — revise guidelines"))))')

for col, val, nf in [
    (2, "Sentiment Classification", None),
    (3, po_sent, "0.000"),
    (4, pe_sent, "0.000"),
    (5, kappa_sent, "0.000"),
    (6, interp_sent, None),
]:
    c = ws_iaa.cell(krow, col, val)
    c.border = border_thin(); c.alignment = center()
    if nf: c.number_format = nf
    c.font = bold(10) if col == 5 else reg(10)
    c.fill = hfill(GRAY_LT)

# ── Kappa interpretation guide ────────────────────────────────────────────────
krow += 2
ws_iaa.merge_cells(f"B{krow}:F{krow}")
ws_iaa.cell(krow, 2, "Cohen's κ Interpretation Reference").font = bold(10)
ws_iaa.cell(krow, 2).fill = hfill(BLUE_LITE)
ws_iaa.cell(krow, 2).border = border_thin()
krow += 1
for k_range, label in [
    ("< 0.00", "No agreement"), ("0.01–0.20", "Slight"),
    ("0.21–0.40", "Fair"), ("0.41–0.60", "Moderate"),
    ("0.61–0.80", "Substantial ✅"), ("0.81–1.00", "Almost perfect ✅")
]:
    ws_iaa.cell(krow, 2, k_range).border = border_thin()
    ws_iaa.cell(krow, 2).alignment = center()
    ws_iaa.merge_cells(f"C{krow}:F{krow}")
    ws_iaa.cell(krow, 3, label).border = border_thin()
    ws_iaa.cell(krow, 3).alignment = left()
    krow += 1

# ══════════════════════════════════════════════════════════════════════════════
# SHEET 5 — HAUSA SEED VOCABULARY
# ══════════════════════════════════════════════════════════════════════════════
ws_vocab = wb.create_sheet("📚 Hausa Vocabulary")
ws_vocab.column_dimensions["A"].width = 4
ws_vocab.column_dimensions["B"].width = 22
ws_vocab.column_dimensions["C"].width = 30
ws_vocab.column_dimensions["D"].width = 22
ws_vocab.column_dimensions["E"].width = 10

ws_vocab.merge_cells("A1:E1")
c = ws_vocab.cell(1, 1, "Common Hausa Words — Seed Vocabulary for Data Collection & Annotation")
c.font = bold(12, WHITE); c.fill = hfill(NAVY); c.alignment = center()
ws_vocab.row_dimensions[1].height = 32

for col, label in [(2,"Hausa Word"), (3,"English Translation"), (4,"Category"), (5,"Notes")]:
    ws_vocab.cell(2, col, label).font = bold(9, WHITE)
    ws_vocab.cell(2, col).fill = hfill(BLUE_HDR)
    ws_vocab.cell(2, col).border = border_thin()
    ws_vocab.cell(2, col).alignment = center()

hausa_vocab = [
    # Greetings
    ("Sannu",       "Hello / Hi",                      "Greeting",      ""),
    ("Ina kwana",   "How did you sleep?",               "Greeting",      ""),
    ("Ina wuni",    "Good afternoon",                   "Greeting",      ""),
    ("Barka da",    "Congratulations / greetings on",   "Greeting",      ""),
    ("Sai anjima",  "Goodbye / until later",            "Greeting",      ""),
    # Pronouns & common words
    ("Ni",          "I / me",                           "Pronoun",       ""),
    ("Ka / Ke",     "You (m / f)",                      "Pronoun",       ""),
    ("Shi / Ita",   "He / She",                         "Pronoun",       ""),
    ("Mu",          "We",                               "Pronoun",       ""),
    ("Su",          "They / them",                      "Pronoun",       ""),
    ("Wannan",      "This",                             "Demonstrative", ""),
    ("Wancan",      "That",                             "Demonstrative", ""),
    # Verbs
    ("Ina son",     "I like / love",                    "Verb phrase",   ""),
    ("Na gode",     "Thank you",                        "Phrase",        "Very common in CS"),
    ("Tafi",        "Go",                               "Verb",          ""),
    ("Zo",          "Come",                             "Verb",          ""),
    ("Yi",          "Do / make",                        "Verb",          ""),
    ("Kalli",       "Look / watch",                     "Verb",          ""),
    # Adjectives / sentiment
    ("Kyakkyawa",   "Beautiful / good",                 "Adjective",     "POSITIVE cue"),
    ("Mummunar",    "Terrible / bad",                   "Adjective",     "NEGATIVE cue"),
    ("Mai kyau",    "Nice / good",                      "Adjective",     "POSITIVE cue"),
    ("Banza",       "Worthless / pointless",            "Adjective",     "NEGATIVE cue"),
    ("Wahala",      "Trouble / problem",                "Noun",          "NEGATIVE cue"),
    # Connectives
    ("Kuma",        "And / also",                       "Connective",    "Common CS boundary marker"),
    ("Amma",        "But",                              "Connective",    "Common in CS"),
    ("Saboda",      "Because",                          "Connective",    ""),
    ("Ko",          "Or / even",                        "Connective",    ""),
    ("Dan / Don",   "For / because / please",           "Preposition",   "'Dan Allah' = please"),
    # Discourse markers
    ("Kai",         "Wow / hey (exclamation)",          "Discourse",     "Very common at CS boundary"),
    ("Ai",          "Indeed / actually",                "Discourse",     ""),
    ("Wallahi",     "I swear by God",                   "Discourse",     "Common across registers"),
    ("Alhamdulillah","Praise be to God",                "Discourse",     "Arabic-origin, used in Hausa"),
    ("Insha Allah", "God willing",                      "Discourse",     "Arabic-origin"),
    ("Subhanallah", "Glory be to God",                  "Discourse",     "Arabic-origin"),
    # Hausa loan-words (count as Hausa)
    ("Fimu",        "Film / movie",                     "Loan-word",     "Count as HAUSA"),
    ("Mota",        "Car / motor",                      "Loan-word",     "Count as HAUSA"),
    ("Tebur",       "Table",                            "Loan-word",     "Count as HAUSA"),
    ("Kasuwa",      "Market",                           "Noun",          ""),
    ("Gida",        "Home / house",                     "Noun",          ""),
    ("Abinci",      "Food",                             "Noun",          ""),
    ("Ruwa",        "Water",                            "Noun",          ""),
    ("Makaranta",   "School",                           "Noun",          ""),
]

for i, (hausa, english, cat, notes) in enumerate(hausa_vocab):
    r = i + 3
    fill = WHITE if i % 2 == 0 else GRAY_LT
    for col, val in [(2, hausa), (3, english), (4, cat), (5, notes)]:
        c = ws_vocab.cell(r, col, val)
        c.border = border_thin(); c.fill = hfill(fill)
        c.font = bold(10) if col == 2 else reg(10)
        c.alignment = left()
    ws_vocab.row_dimensions[r].height = 20

# ══════════════════════════════════════════════════════════════════════════════
# SAVE
# ══════════════════════════════════════════════════════════════════════════════
out = "/sessions/clever-gallant-allen/HausaCS_annotation_template.xlsx"
wb.save(out)
print(f"Saved: {out}")
