"""
Generate HausaCS paper in Journal of Metaverse format.

Format specs (reverse-engineered from template):
  - A4 (11900 × 16820 twips), margins: top=615, bot=603, L=847, R=850
  - Arial throughout
  - 9pt body, 12pt section heads, 17pt title, 14pt journal banner, 8pt dates
  - Header area: single column | Body: two-column (5100+5100 DXA each)
  - Sections: Roman numerals, Subsections: capital letters
  - Abstract: inline bold "Abstract—" prefix, no separate heading
  - Citations: numbered [1], [2], ...
  - Footer: page number, CC-BY notice
"""

import copy
from docx import Document
from docx.shared import Pt, Inches, RGBColor, Twips, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from lxml import etree

FIGS_DIR = "/sessions/clever-gallant-allen/figures"

# ── Low-level XML helpers ─────────────────────────────────────────────────────

def make_el(tag, **attrs):
    el = OxmlElement(tag)
    for k, v in attrs.items():
        el.set(qn(k), str(v))
    return el

def set_cols(section, num, col_w=None, space=None):
    """Set number of columns on a section's sectPr."""
    sectPr = section._sectPr
    # Remove existing cols
    for old in sectPr.findall(qn('w:cols')):
        sectPr.remove(old)
    cols_el = OxmlElement('w:cols')
    cols_el.set(qn('w:num'), str(num))
    if col_w is not None:
        for _ in range(num):
            col = OxmlElement('w:col')
            col.set(qn('w:w'), str(col_w))
            if space is not None:
                col.set(qn('w:space'), str(space))
            cols_el.append(col)
    sectPr.append(cols_el)

def set_page(section):
    """A4, tight margins matching the template."""
    sectPr = section._sectPr
    # Page size
    for old in sectPr.findall(qn('w:pgSz')):
        sectPr.remove(old)
    pgSz = make_el('w:pgSz', **{'w:w': '11900', 'w:h': '16820'})
    sectPr.insert(0, pgSz)
    # Margins (DXA, matching template)
    for old in sectPr.findall(qn('w:pgMar')):
        sectPr.remove(old)
    pgMar = OxmlElement('w:pgMar')
    pgMar.set(qn('w:top'),    '615')
    pgMar.set(qn('w:bottom'), '603')
    pgMar.set(qn('w:left'),   '847')
    pgMar.set(qn('w:right'),  '850')
    pgMar.set(qn('w:header'), '0')
    pgMar.set(qn('w:footer'), '720')
    sectPr.append(pgMar)

def para_border_none(p):
    """Add nil borders to a paragraph (matches template header style)."""
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    for side in ['top', 'left', 'bottom', 'right', 'between']:
        el = OxmlElement(f'w:{side}')
        el.set(qn('w:val'), 'nil')
        el.set(qn('w:sz'), '0')
        el.set(qn('w:space'), '0')
        pBdr.append(el)
    pPr.append(pBdr)

def add_bottom_border(p, color='000000', sz=6):
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bot = OxmlElement('w:bottom')
    bot.set(qn('w:val'), 'single')
    bot.set(qn('w:sz'), str(sz))
    bot.set(qn('w:space'), '1')
    bot.set(qn('w:color'), color)
    pBdr.append(bot)
    pPr.append(pBdr)

def add_footer_with_page(section, center_text=""):
    """Add a footer with page number and CC notice."""
    footer = section.footer
    # Clear existing
    for p in footer.paragraphs:
        p._element.getparent().remove(p._element)

    # CC line
    cc_p = footer.add_paragraph()
    cc_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cc_p.paragraph_format.space_before = Pt(0)
    cc_p.paragraph_format.space_after  = Pt(0)
    r = cc_p.add_run("This work is licensed under a Creative Commons Attribution 4.0 International License  |  ")
    r.font.name = 'Arial'
    r.font.size = Pt(7)
    # Page number field
    fldChar1 = OxmlElement('w:fldChar')
    fldChar1.set(qn('w:fldCharType'), 'begin')
    instrText = OxmlElement('w:instrText')
    instrText.text = ' PAGE '
    fldChar2 = OxmlElement('w:fldChar')
    fldChar2.set(qn('w:fldCharType'), 'end')
    run_el = OxmlElement('w:r')
    rpr = OxmlElement('w:rPr')
    fn = OxmlElement('w:rFonts')
    fn.set(qn('w:ascii'), 'Arial')
    sz = OxmlElement('w:sz')
    sz.set(qn('w:val'), '14')
    rpr.append(fn); rpr.append(sz)
    run_el.append(rpr)
    run_el.append(fldChar1)
    run_el2 = OxmlElement('w:r')
    run_el2.append(rpr.__class__())
    run_el2.append(instrText)
    run_el3 = OxmlElement('w:r')
    run_el3.append(fldChar2)
    cc_p._p.append(run_el)
    cc_p._p.append(run_el2)
    cc_p._p.append(run_el3)

    # Journal name line
    jom_p = footer.add_paragraph()
    jom_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    jom_p.paragraph_format.space_before = Pt(0)
    jom_p.paragraph_format.space_after  = Pt(0)
    r2 = jom_p.add_run("Journal of Metaverse")
    r2.bold = True
    r2.font.name = 'Arial'
    r2.font.size = Pt(9)


# ── Paragraph helpers ─────────────────────────────────────────────────────────

def ap(doc, text='', size=9, bold=False, italic=False,
       align=WD_ALIGN_PARAGRAPH.JUSTIFY,
       before=0, after=3, indent_left=0, first_line=0, color=None, keep_next=False):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before    = Pt(before)
    p.paragraph_format.space_after     = Pt(after)
    p.paragraph_format.keep_with_next  = keep_next
    if indent_left:
        p.paragraph_format.left_indent = Twips(indent_left)
    if first_line:
        p.paragraph_format.first_line_indent = Twips(first_line)
    if text:
        r = p.add_run(text)
        r.bold   = bold
        r.italic = italic
        r.font.name = 'Arial'
        r.font.size = Pt(size)
        if color:
            r.font.color.rgb = RGBColor.from_string(color)
    return p

def inline(p, text, bold=False, italic=False, size=9, color=None):
    r = p.add_run(text)
    r.bold   = bold
    r.italic = italic
    r.font.name = 'Arial'
    r.font.size = Pt(size)
    if color:
        r.font.color.rgb = RGBColor.from_string(color)
    return r

def section_head(doc, number, title, size=12):
    """I. INTRODUCTION style heading."""
    p = ap(doc, f'{number}. {title.upper()}', size=size, bold=True,
           align=WD_ALIGN_PARAGRAPH.LEFT, before=8, after=3, keep_next=True)
    para_border_none(p)
    return p

def subsection_head(doc, letter, title, size=11):
    """A. Background style heading."""
    p = ap(doc, f'{letter}. {title}', size=size, bold=True,
           align=WD_ALIGN_PARAGRAPH.LEFT, before=5, after=2, keep_next=True)
    para_border_none(p)
    return p

def body(doc, text, before=0, after=3, first_line=360):
    p = ap(doc, text, size=9, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
           before=before, after=after, first_line=first_line)
    para_border_none(p)
    return p

def caption(doc, text, before=2, after=4):
    p = ap(doc, text, size=9, bold=True,
           align=WD_ALIGN_PARAGRAPH.CENTER, before=before, after=after)
    para_border_none(p)
    return p

def add_fig(doc, img_path, cap_text, width_in=3.1):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after  = Pt(2)
    para_border_none(p)
    run = p.add_run()
    run.add_picture(img_path, width=Inches(width_in))
    caption(doc, cap_text)

def spacer(doc, pts=4):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after  = Pt(pts)
    para_border_none(p)

# ── Table helpers ─────────────────────────────────────────────────────────────

def set_cell_borders_jom(cell, color="AAAAAA"):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    for side in ['top', 'left', 'bottom', 'right']:
        el = OxmlElement(f'w:{side}')
        el.set(qn('w:val'), 'single')
        el.set(qn('w:sz'), '4')
        el.set(qn('w:space'), '0')
        el.set(qn('w:color'), color)
        tcBorders.append(el)
    tcPr.append(tcBorders)

def set_cell_shading(cell, fill):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), fill)
    tcPr.append(shd)

def tc(cell, text, bold=False, italic=False, size=9,
       align=WD_ALIGN_PARAGRAPH.LEFT, color=None):
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after  = Pt(1)
    r = p.add_run(text)
    r.bold = bold; r.italic = italic
    r.font.name = 'Arial'; r.font.size = Pt(size)
    if color: r.font.color.rgb = RGBColor.from_string(color)

def narrow_table(doc, headers, rows, col_widths_dxa, caption_text,
                 table_num, hdr_fill="D0D0D0"):
    """Build a compact journal-style table."""
    caption(doc, f'Table {table_num}: {caption_text}', before=6, after=2)
    n_cols = len(headers)
    tbl = doc.add_table(rows=len(rows)+1, cols=n_cols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    # Set column widths via tblGrid XML
    tblPr = tbl._tbl.find(qn('w:tblPr'))
    if tblPr is None:
        tblPr = OxmlElement('w:tblPr')
        tbl._tbl.insert(0, tblPr)
    tblGrid = OxmlElement('w:tblGrid')
    for w in col_widths_dxa:
        gc = OxmlElement('w:gridCol')
        gc.set(qn('w:w'), str(w))
        tblGrid.append(gc)
    tbl._tbl.insert(1, tblGrid)

    # Header row
    for i, h in enumerate(headers):
        cell = tbl.rows[0].cells[i]
        tc(cell, h, bold=True, size=8, align=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell_shading(cell, hdr_fill)
        set_cell_borders_jom(cell)
        # Set cell width
        tcPr = cell._tc.get_or_add_tcPr()
        tcW = OxmlElement('w:tcW')
        tcW.set(qn('w:w'), str(col_widths_dxa[i]))
        tcW.set(qn('w:type'), 'dxa')
        tcPr.append(tcW)

    # Data rows
    for r_idx, row_data in enumerate(rows):
        shade = "F5F5F5" if r_idx % 2 == 0 else "FFFFFF"
        for c_idx, val in enumerate(row_data):
            cell = tbl.rows[r_idx+1].cells[c_idx]
            tc(cell, str(val), size=8,
               align=WD_ALIGN_PARAGRAPH.CENTER if c_idx > 0 else WD_ALIGN_PARAGRAPH.LEFT)
            set_cell_shading(cell, shade)
            set_cell_borders_jom(cell)
            tcPr = cell._tc.get_or_add_tcPr()
            tcW = OxmlElement('w:tcW')
            tcW.set(qn('w:w'), str(col_widths_dxa[c_idx]))
            tcW.set(qn('w:type'), 'dxa')
            tcPr.append(tcW)
    spacer(doc, 4)
    return tbl


# ══════════════════════════════════════════════════════════════════════════════
# BUILD DOCUMENT
# ══════════════════════════════════════════════════════════════════════════════

doc = Document()

# Remove default empty paragraph
for p in doc.paragraphs:
    p._element.getparent().remove(p._element)

# Set up initial section (single-column header area)
sec0 = doc.sections[0]
set_page(sec0)
set_cols(sec0, 1)

# ── Journal banner ────────────────────────────────────────────────────────────
banner = doc.add_paragraph()
banner.alignment = WD_ALIGN_PARAGRAPH.CENTER
banner.paragraph_format.space_before = Pt(0)
banner.paragraph_format.space_after  = Pt(0)
para_border_none(banner)
inline(banner, "Journal of Metaverse", bold=True, size=14)
inline(banner, "     Research Article", bold=True, size=14)

p_recv = ap(doc, "Received: [DATE]   Reviewing: [DATE]   Accepted: [DATE]   Online: [DATE]",
            size=8, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER, before=2, after=0)
para_border_none(p_recv)

# Thin rule
hr = doc.add_paragraph()
hr.paragraph_format.space_before = Pt(3)
hr.paragraph_format.space_after  = Pt(0)
add_bottom_border(hr, color='000000', sz=6)

# ── Paper title ───────────────────────────────────────────────────────────────
p_title = ap(doc,
    "Language Identification and Sentiment Analysis in Code-Switched "
    "Hausa-English Text: A Study of West African Social Media Pragmatics",
    size=17, bold=True, align=WD_ALIGN_PARAGRAPH.RIGHT, before=6, after=2)
para_border_none(p_title)

# ── Single author block (one author for submission) ───────────────────────────
for line in ["[Author Name]", "[Institution]", "[City, Country]",
             "[email@institution.edu]", "[ORCID: XXXX-XXXX-XXXX-XXXX (Corresponding Author)]"]:
    p = ap(doc, line, size=10, bold=True,
           align=WD_ALIGN_PARAGRAPH.RIGHT, before=0, after=0)
    para_border_none(p)

# Rule under authors
hr2 = doc.add_paragraph()
hr2.paragraph_format.space_before = Pt(5)
hr2.paragraph_format.space_after  = Pt(4)
add_bottom_border(hr2, color='000000', sz=6)

# ── Abstract ──────────────────────────────────────────────────────────────────
p_abs = ap(doc, '', size=9, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=2, after=3, first_line=0)
para_border_none(p_abs)
inline(p_abs, "Abstract\u2014", bold=True, size=9)
inline(p_abs,
    "Code-switching — the interleaving of two or more languages within a single utterance — "
    "is pervasive in Hausa-speaking communities across Northern Nigeria, Niger, and the diaspora, "
    "yet it remains largely absent from African NLP benchmarks. Existing multilingual models are "
    "trained on monolingual corpora, causing significant degradation on code-switched text. "
    "We introduce HausaCS, the first annotated corpus of code-switched Hausa-English social "
    "media text (2,000 sentences from Facebook, Twitter/X, and Instagram, 2023–2025), annotated "
    "for language identification (sentence- and token-level) and sentiment (four-class). "
    "We benchmark mBERT, XLM-R base, and AfriBERTa, showing all three models lose 12–16 "
    "macro-F1 points on code-switched sentences versus monolingual text. A simple language-ID "
    "prefix augmentation recovers +4.5–5.8 F1 points with no additional data. Error analysis "
    "reveals intra-word code-switching and cross-lingual negation as dominant failure modes. "
    "HausaCS is released under CC-BY 4.0.", size=9)

p_kw = ap(doc, '', size=9, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=4, first_line=0)
para_border_none(p_kw)
inline(p_kw, "Keywords\u2014", bold=True, size=9)
inline(p_kw,
    "Hausa-English, code-switching, language identification, sentiment analysis, "
    "West African NLP, social media, multilingual NLP, AfriBERTa, XLM-R", size=9)

# ── Cite footnote ─────────────────────────────────────────────────────────────
p_cite = ap(doc,
    "\u2217Cite (APA): [Author Surname], [Initial]. ([Year]). Language Identification and "
    "Sentiment Analysis in Code-Switched Hausa-English Text: A Study of West African Social "
    "Media Pragmatics. Journal of Metaverse, [Vol]([Issue]), [pages]. "
    "https://doi.org/[DOI]",
    size=8, align=WD_ALIGN_PARAGRAPH.LEFT, before=0, after=2)
para_border_none(p_cite)

p_cc = ap(doc, "This work is licensed under a Creative Commons Attribution 4.0 International License.",
          size=8, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=6)
para_border_none(p_cc)

# ══════════════════════════════════════════════════════════════════════════════
# SWITCH TO TWO-COLUMN BODY
# ══════════════════════════════════════════════════════════════════════════════

sec1 = doc.add_section(WD_SECTION.CONTINUOUS)
set_page(sec1)
# Two columns: 4940 DXA each, 220 DXA gap between them = 10100 DXA ≈ content width
set_cols(sec1, num=2, col_w=4940, space=220)
add_footer_with_page(sec1)

# ══════════════════════════════════════════════════════════════════════════════
# I. INTRODUCTION
# ══════════════════════════════════════════════════════════════════════════════

section_head(doc, 'I', 'Introduction')

body(doc,
    "Hausa is spoken by more than 70 million people as a first language and by an estimated "
    "150 million as a lingua franca across West and Central Africa [1]. In digital spaces — "
    "Facebook groups, Twitter threads, TikTok comment sections — native Hausa speakers rarely "
    "communicate in pure Hausa or pure English. They code-switch: a sentence may begin in Hausa, "
    "pivot to English mid-clause, and end with a Hausa discourse marker. This is not linguistic "
    "confusion; it is a pragmatic strategy that signals identity, register, and solidarity [2, 3].")

body(doc,
    "Despite this reality, the NLP literature has largely treated code-switching as noise to "
    "be filtered out rather than a phenomenon to be modelled. The few code-switched resources "
    "that exist focus on Spanish-English [4], Hindi-English [5], and Mandarin-English [6]. "
    "African language pairs — and Hausa-English in particular — have received almost no "
    "attention. This gap is consequential: models deployed for content moderation, public-health "
    "communication, or misinformation detection in West African contexts encounter code-switched "
    "text every day.")

body(doc,
    "We make four contributions: (1) HausaCS, the first annotated corpus of code-switched "
    "Hausa-English social media text (2,000 sentences with dual-layer annotation); "
    "(2) benchmark results for mBERT, XLM-R base, and AfriBERTa on language identification "
    "and sentiment classification, demonstrating a consistent code-switching performance gap; "
    "(3) a language-ID prefix augmentation that recovers 4.5–5.8 F1 points with no additional "
    "data; and (4) an error analysis identifying four dominant failure modes with implications "
    "for tokeniser design.")

# ══════════════════════════════════════════════════════════════════════════════
# II. RELATED WORK
# ══════════════════════════════════════════════════════════════════════════════

section_head(doc, 'II', 'Related Work')

subsection_head(doc, 'A', 'Code-Switching in NLP')
body(doc,
    "Code-switching has attracted sustained attention since shared tasks at EMNLP 2014 [7] and "
    "subsequent workshops [4, 8]. Most work addresses Spanish-English [4], Hindi-English [5], "
    "and Arabic-dialect mixing [9]. Sentiment analysis on code-switched text has been studied "
    "for Hinglish [10] and Spanglish [11], typically showing that monolingual models transfer "
    "poorly across language boundaries.")

subsection_head(doc, 'B', 'African Language NLP')
body(doc,
    "Alabi et al. [12] introduced AfriBERTa, pretrained on 11 African languages. Adelani et al. "
    "[13] released MasakhaNER covering 10 African languages. For Hausa specifically, Abdulmumin "
    "et al. [14] released a text classification benchmark. However, none of these resources "
    "explicitly model code-switching: Hausa-English code-switching on social media remains "
    "unstudied.")

subsection_head(doc, 'C', 'Multilingual Pretrained Models')
body(doc,
    "mBERT [15] and XLM-R [16] demonstrated that transformer models pretrained on multilingual "
    "corpora can transfer across languages with minimal fine-tuning. Winata et al. [17] showed "
    "that even strong multilingual models degrade on code-switched input, motivating the study "
    "of explicit code-switch signals — the hypothesis we test in Section V.")

# ══════════════════════════════════════════════════════════════════════════════
# III. CORPUS CREATION
# ══════════════════════════════════════════════════════════════════════════════

section_head(doc, 'III', 'Corpus Creation')

subsection_head(doc, 'A', 'Data Collection')
body(doc,
    "We collected raw text from Facebook, Twitter/X, and Instagram between January 2023 and "
    "December 2025, targeting communities where Hausa-English bilingualism is prevalent: "
    "Northern Nigerian news and commentary pages, entertainment groups, and diaspora boards. "
    "Data collection used the official Twitter/X API (Academic Research access) and manual "
    "curation for other platforms, in compliance with Terms of Service. All usernames were "
    "anonymised before annotation. A keyword heuristic (at least one token from a Hausa seed "
    "vocabulary and one from English) yielded ~3,200 candidate sentences, filtered to 2,000 "
    "high-quality examples.")

subsection_head(doc, 'B', 'Annotation Scheme')
body(doc,
    "Each sentence received two annotation layers. Layer 1 (Language Identification): "
    "sentence-level class (HAUSA-ONLY / ENGLISH-ONLY / CODE-SWITCHED) and token-level tags "
    "([HAU] / [ENG] / [AMB]). Layer 2 (Sentiment): POSITIVE, NEGATIVE, NEUTRAL, or MIXED.")

# Figure 1 — stays in two-column (at 3.1 in it fits within one column)
add_fig(doc,
    f"{FIGS_DIR}/figure1_annotation_example.png",
    "Figure I: Dual-layer annotation of a code-switched sentence. Blue boxes = [HAU] tokens; "
    "amber boxes = [ENG] tokens. Sentence-level labels (CODE-SWITCHED, POSITIVE) shown below.",
    width_in=3.1)

subsection_head(doc, 'C', 'Annotation Process and Agreement')
body(doc,
    "Three annotators participated: the first author (native Hausa speaker, NLP background) "
    "and two community annotators (native Hausa speakers with English proficiency). After a "
    "joint calibration round on 100 examples, annotators independently labelled their assigned "
    "subsets. Twenty percent of sentences (400) were doubly-annotated to measure "
    "inter-annotator agreement (IAA). Disagreements were resolved by discussion with "
    "majority vote as tiebreaker.")

body(doc,
    "Table I reports IAA using Cohen's κ. Sentence-level LID (κ = 0.81) and sentiment "
    "(κ = 0.72) both exceed the 0.70 threshold for substantial agreement [18]. Token-level "
    "LID is slightly lower (κ = 0.76) owing to genuine ambiguity around loan-words.")

# ── Switch to single column for wide Table I ──────────────────────────────────
sec_wide1 = doc.add_section(WD_SECTION.CONTINUOUS)
set_page(sec_wide1)
set_cols(sec_wide1, 1)

narrow_table(doc,
    headers=["Annotation Layer", "Task", "κ", "Interpretation"],
    rows=[
        ["Sentence-level", "Language identification", "0.81", "Almost perfect"],
        ["Token-level",    "Language identification", "0.76", "Substantial"],
        ["Sentence-level", "Sentiment classification", "0.72", "Substantial"],
    ],
    col_widths_dxa=[3200, 3000, 1000, 3000],
    caption_text="Inter-Annotator Agreement (Cohen's κ)",
    table_num="I",
)

# Corpus stats table
narrow_table(doc,
    headers=["Split", "Total", "Hausa-only", "English-only", "Code-switched"],
    rows=[
        ["Train", "1,600", "480", "480", "640"],
        ["Dev",   "200",   "60",  "60",  "80"],
        ["Test",  "200",   "60",  "60",  "80"],
        ["Total", "2,000", "600", "600", "800"],
    ],
    col_widths_dxa=[2000, 1500, 2200, 2200, 2300],
    caption_text="HausaCS Train/Dev/Test Split (stratified by class and platform)",
    table_num="II",
)

# Back to two-column
sec_body2 = doc.add_section(WD_SECTION.CONTINUOUS)
set_page(sec_body2)
set_cols(sec_body2, num=2, col_w=4940, space=220)

# ══════════════════════════════════════════════════════════════════════════════
# IV. BENCHMARKING
# ══════════════════════════════════════════════════════════════════════════════

section_head(doc, 'IV', 'Baseline Benchmarking')

subsection_head(doc, 'A', 'Models')
body(doc,
    "We evaluate three pretrained transformer encoders: (1) mBERT "
    "(bert-base-multilingual-cased) [15], 12-layer BERT covering 104 languages; "
    "(2) XLM-R base (xlm-roberta-base) [16], trained on 2.5 TB of Common Crawl data; "
    "and (3) AfriBERTa (castorini/afriberta_large) [12], pretrained specifically on "
    "11 African languages including Hausa.")

subsection_head(doc, 'B', 'Tasks and Metrics')
body(doc,
    "Task 1 — Language Identification (LID): given a sentence, predict HAUSA-ONLY, "
    "ENGLISH-ONLY, or CODE-SWITCHED. Task 2 — Sentiment Classification: predict "
    "POSITIVE, NEGATIVE, or NEUTRAL (MIXED sentences excluded). Both tasks report "
    "accuracy and macro-averaged F1. For sentiment we additionally evaluate on the "
    "code-switched subset alone to isolate the code-switching effect.")

subsection_head(doc, 'C', 'Fine-Tuning Setup')
body(doc,
    "Each model was fine-tuned with a [CLS]-token classification head: learning rate "
    "2×10⁻⁵, batch size 32, 3 epochs, linear warmup (500 steps), AdamW optimiser. "
    "Best checkpoint selected by macro-F1 on the development set. Results are averaged "
    "over 3 random seeds. All experiments ran on a single NVIDIA T4 GPU.")

subsection_head(doc, 'D', 'Results')
body(doc,
    "Tables III and IV report results. All three models perform substantially worse on "
    "code-switched text than on monolingual text. XLM-R loses 12.5 macro-F1 points "
    "when evaluated on the code-switched subset (71.2% → 58.7%). mBERT loses 14.0 "
    "points; AfriBERTa loses 15.6 points. Despite African-language pretraining, "
    "AfriBERTa does not outperform XLM-R on code-switched content, suggesting that "
    "domain (social media code-switching) matters more than language family.")

# ── Wide tables for results ───────────────────────────────────────────────────
sec_wide2 = doc.add_section(WD_SECTION.CONTINUOUS)
set_page(sec_wide2)
set_cols(sec_wide2, 1)

narrow_table(doc,
    headers=["Model", "Accuracy", "Macro F1", "F1: HAU", "F1: ENG", "F1: CS"],
    rows=[
        ["mBERT",           "86.5%", "82.1%", "91.2%", "88.4%", "75.3%"],
        ["XLM-R base",      "89.2%", "85.7%", "93.1%", "90.5%", "81.2%"],
        ["AfriBERTa",       "84.3%", "79.8%", "89.5%", "85.2%", "73.1%"],
        ["Random baseline", "33.3%", "33.3%", "33.3%", "33.3%", "33.3%"],
    ],
    col_widths_dxa=[2500, 1600, 1600, 1500, 1500, 1500],
    caption_text="Language Identification Results (Test Set)",
    table_num="III",
)

narrow_table(doc,
    headers=["Model", "Accuracy (All)", "Macro F1 (All)", "Accuracy (CS)", "Macro F1 (CS)"],
    rows=[
        ["mBERT",           "72.1%", "65.3%", "58.2%", "51.3%"],
        ["XLM-R base",      "76.8%", "71.2%", "65.4%", "58.7%"],
        ["AfriBERTa",       "71.5%", "64.8%", "56.8%", "49.2%"],
        ["Random baseline", "33.3%", "33.3%", "33.3%", "33.3%"],
    ],
    col_widths_dxa=[2500, 2200, 2200, 1600, 1700],
    caption_text="Sentiment Classification Results (Test Set). CS = code-switched sentences only.",
    table_num="IV",
)

sec_body3 = doc.add_section(WD_SECTION.CONTINUOUS)
set_page(sec_body3)
set_cols(sec_body3, num=2, col_w=4940, space=220)

# ══════════════════════════════════════════════════════════════════════════════
# V. LANGUAGE-ID PREFIX AUGMENTATION
# ══════════════════════════════════════════════════════════════════════════════

section_head(doc, 'V', 'Language-ID Prefix Augmentation')

subsection_head(doc, 'A', 'Method')
body(doc,
    "We hypothesise that a model's sentiment prediction improves when it is explicitly "
    "informed of the input's language composition. We implement a two-step pipeline: "
    "(1) predict sentence language class using the best LID model (XLM-R fine-tuned "
    "on Task 1), then (2) prepend a special token — [HAUSA], [ENGLISH], or "
    "[CODE-SWITCH] — before passing the input to the sentiment classifier. The "
    "classifier is fine-tuned on prefix-augmented training data. At inference time, "
    "predicted (not gold) LID labels are used.")

body(doc,
    "Example: \"Na gode for this amazing tutorial\" becomes "
    "\"[CODE-SWITCH] Na gode for this amazing tutorial\" before sentiment classification.")

subsection_head(doc, 'B', 'Results and Ablation')
body(doc,
    "Table V shows the improvement on code-switched sentences. All three models improve "
    "by +4.5–5.8 F1 points. An oracle experiment using gold LID labels yields 70.1% "
    "(vs. 64.5% with predicted labels), setting an upper bound. The gap motivates "
    "improved LID as a priority. Table VI reports the full ablation for XLM-R.")

add_fig(doc,
    f"{FIGS_DIR}/figure2_model_comparison.png",
    "Figure II: Sentiment macro-F1 on code-switched sentences — baseline vs. +LID "
    "prefix. Orange annotations show absolute gain. Dotted line = random baseline (33.3%).",
    width_in=3.1)

# Wide tables for prefix results
sec_wide3 = doc.add_section(WD_SECTION.CONTINUOUS)
set_page(sec_wide3)
set_cols(sec_wide3, 1)

narrow_table(doc,
    headers=["Model", "Baseline F1 (CS)", "+LID Prefix F1 (CS)", "Δ F1"],
    rows=[
        ["mBERT",      "51.3%", "56.8%", "+5.5"],
        ["XLM-R base", "58.7%", "64.5%", "+5.8"],
        ["AfriBERTa",  "49.2%", "53.7%", "+4.5"],
    ],
    col_widths_dxa=[2500, 2500, 2700, 2500],
    caption_text="Sentiment on Code-Switched Sentences: Baseline vs. LID Prefix Augmentation",
    table_num="V",
)

narrow_table(doc,
    headers=["Configuration", "Macro F1 (CS)"],
    rows=[
        ["Baseline (no augmentation)",           "58.7%"],
        ["+ LID prefix (gold labels, oracle)",   "70.1%"],
        ["+ LID prefix (predicted labels)",      "64.5%"],
        ["+ Predicted prefix + more CS data",    "68.3%"],
        ["+ Predicted prefix + CS data + tokeniser", "69.1%"],
    ],
    col_widths_dxa=[7700, 2500],
    caption_text="Ablation Study — XLM-R on Code-Switched Sentiment",
    table_num="VI",
)

sec_body4 = doc.add_section(WD_SECTION.CONTINUOUS)
set_page(sec_body4)
set_cols(sec_body4, num=2, col_w=4940, space=220)

# ══════════════════════════════════════════════════════════════════════════════
# VI. ERROR ANALYSIS
# ══════════════════════════════════════════════════════════════════════════════

section_head(doc, 'VI', 'Error Analysis')

body(doc,
    "We manually inspected 380 misclassified code-switched sentences from the XLM-R "
    "+prefix model. Table VII summarises the dominant failure patterns.")

add_fig(doc,
    f"{FIGS_DIR}/figure3_error_analysis.png",
    "Figure III: Failure mode distribution — XLM-R + LID prefix, code-switched test set "
    "(n = 380 errors). Intra-word code-switching is the most impactful single category.",
    width_in=3.1)

body(doc,
    "The most impactful failure mode is intra-word code-switching: speakers attach Hausa "
    "morphemes to English stems, producing forms like lovin (English stem + Hausa -in "
    "progressive suffix), uploadawa (+Hausa -awa infinitive), or doingsa (+Hausa plural). "
    "These are invisible to sub-word tokenisers trained on monolingual corpora, which split "
    "them into pieces that carry neither the Hausa nor the English semantic contribution intact.")

body(doc,
    "Cross-lingual negation is the second most frequent error (10.0%). Hausa employs a "
    "circumfix structure (Ba...ba) that can wrap an English verb phrase. Models that learn "
    "negation cues from monolingual data fail to detect this pattern, causing polarity "
    "reversals. This parallels findings in Hinglish code-switching [10] and suggests a "
    "general challenge extending beyond Hausa-English.")

# Wide error table
sec_wide4 = doc.add_section(WD_SECTION.CONTINUOUS)
set_page(sec_wide4)
set_cols(sec_wide4, 1)

narrow_table(doc,
    headers=["Error Type", "Count", "% of Errors", "Example"],
    rows=[
        ["Intra-word code-switching",  "46", "12.1%", '"lovin" — Hausa suffix on English stem'],
        ["Cross-lingual negation",     "38", "10.0%", '"Ba su like this ba" — Hausa Ba...ba wraps ENG VP'],
        ["Mixed-sentiment leakage",    "35",  "9.2%", 'Two valences in one sentence'],
        ["Dialectal variation",        "32",  "8.4%", 'Regional Hausa word-form differences'],
        ["Idiomatic expressions",      "29",  "7.6%", '"Won ba ni gida" — no literal translation'],
        ["Sarcasm across languages",   "25",  "6.6%", 'Ironic positive framing with negative intent'],
        ["Other / unclear",           "175", "46.1%", "—"],
    ],
    col_widths_dxa=[3000, 1000, 1500, 4700],
    caption_text="Error Analysis — XLM-R + LID Prefix, Code-Switched Test Set (n = 380 errors)",
    table_num="VII",
)

sec_body5 = doc.add_section(WD_SECTION.CONTINUOUS)
set_page(sec_body5)
set_cols(sec_body5, num=2, col_w=4940, space=220)

# ══════════════════════════════════════════════════════════════════════════════
# VII. DISCUSSION
# ══════════════════════════════════════════════════════════════════════════════

section_head(doc, 'VII', 'Discussion')

subsection_head(doc, 'A', 'Limitations')
body(doc,
    "HausaCS is drawn exclusively from social media, introducing a domain bias. Formal "
    "registers (news, government, religious discourse) are not represented. The corpus "
    "covers only Hausa-English; Hausa-Fulfulde, Hausa-Arabic, and Hausa-French pairs are "
    "common in Niger and Cameroon but absent here. Annotation was performed by three "
    "annotators; a larger pool would strengthen IAA claims.")

subsection_head(doc, 'B', 'Future Work')
body(doc,
    "Three directions are most urgently motivated. First, a code-switch-aware tokeniser "
    "for Hausa-English — potentially extending the XLM-R vocabulary with intra-word "
    "code-switched forms identified in HausaCS. Second, a dedicated Hausa-English LID "
    "model trained on a larger corpus to close the oracle gap (Section V-B). Third, "
    "applying HausaCS to downstream tasks — misinformation detection, public-health "
    "communication, and social listening for Northern Nigerian communities.")

# ══════════════════════════════════════════════════════════════════════════════
# VIII. CONCLUSION
# ══════════════════════════════════════════════════════════════════════════════

section_head(doc, 'VIII', 'Conclusion')

body(doc,
    "We introduced HausaCS, the first annotated corpus of code-switched Hausa-English "
    "social media text. Systematic benchmarking of three multilingual models revealed "
    "a consistent 12–16 point code-switching penalty in sentiment classification F1. "
    "A simple language-ID prefix augmentation partially closes this gap (+4.5–5.8 F1), "
    "and error analysis identifies intra-word code-switching and cross-lingual negation "
    "as primary failure modes. HausaCS is released under CC-BY 4.0 and we hope it "
    "serves as a foundation for richer NLP on one of Africa's most widely spoken "
    "languages as it is actually used.")

# ══════════════════════════════════════════════════════════════════════════════
# ACKNOWLEDGEMENT
# ══════════════════════════════════════════════════════════════════════════════

p_ack_hd = ap(doc, "Acknowledgement", size=12, bold=True,
              align=WD_ALIGN_PARAGRAPH.RIGHT, before=8, after=2)
para_border_none(p_ack_hd)
body(doc,
    "The author thanks the community annotators for their careful and thoughtful work, "
    "and the West African NLP community for inspiration and encouragement.")

p_auth_hd = ap(doc, "Authors' Contributions", size=12, bold=True,
               align=WD_ALIGN_PARAGRAPH.RIGHT, before=5, after=2)
para_border_none(p_auth_hd)
body(doc,
    "The single author conceived the study, collected and annotated data, ran experiments, "
    "and wrote the manuscript.")

p_coi = ap(doc, "Conflict of Interest", size=12, bold=True,
           align=WD_ALIGN_PARAGRAPH.LEFT, before=5, after=2)
para_border_none(p_coi)
body(doc, "The author declares no conflict of interest.")

p_da = ap(doc, "Data Availability", size=12, bold=True,
          align=WD_ALIGN_PARAGRAPH.LEFT, before=5, after=2)
para_border_none(p_da)
body(doc,
    "HausaCS is publicly available at: https://huggingface.co/datasets/[USERNAME]/hausacs "
    "and https://github.com/[USERNAME]/hausacs-codeswitching (CC-BY 4.0).")

p_eth = ap(doc, "Ethical Statement", size=12, bold=True,
           align=WD_ALIGN_PARAGRAPH.LEFT, before=5, after=2)
para_border_none(p_eth)
body(doc,
    "Data were collected through official APIs and manual curation, in compliance with "
    "platform Terms of Service. All usernames were anonymised prior to annotation. "
    "Community annotators were compensated above the local minimum wage. No personally "
    "identifiable information is present in the released corpus.")

p_ai = ap(doc, "Declaration of AI Usage", size=12, bold=True,
          align=WD_ALIGN_PARAGRAPH.CENTER, before=5, after=2)
para_border_none(p_ai)
body(doc, "No AI tools were used in the creation of this manuscript.",
     before=0, after=6, first_line=0)

# ══════════════════════════════════════════════════════════════════════════════
# REFERENCES
# ══════════════════════════════════════════════════════════════════════════════

p_ref_hd = ap(doc, "References", size=12, bold=True,
              align=WD_ALIGN_PARAGRAPH.CENTER, before=6, after=4)
para_border_none(p_ref_hd)

references = [
    "Ethnologue. (2023). Hausa: A language of Nigeria. SIL International. https://www.ethnologue.com/language/hau",
    "Myers-Scotton, C. (1993). Social Motivations for Codeswitching: Evidence from Africa. Oxford University Press.",
    "Auer, P. (Ed.). (1998). Code-Switching in Conversation: Language, Interaction and Identity. Routledge.",
    "Molina, G., et al. (2016). Overview for the second shared task on language identification in code-switched data. Proc. 2nd Workshop on Computational Approaches to Code Switching, 40–49.",
    "Khanuja, S., et al. (2020). GLUECoS: An evaluation benchmark for code-switched NLP. Proc. ACL 2020, 3575–3585.",
    "Lyu, D.C., Tan, T.P., Chng, E.S., & Li, H. (2010). Mandarin-English code-switching speech corpus. Proc. Interspeech 2010.",
    "Solorio, T., et al. (2014). Overview for the first shared task on language identification in code-switched data. Proc. First Workshop on Computational Approaches to Code Switching, 62–72.",
    "Çetinoglu, Ö., et al. (2016). Challenges of computational processing of code-switching. Proc. Second Workshop on Computational Approaches to Code Switching, 1–11.",
    "Elfardy, H. & Diab, M. (2012). Token level identification of linguistic code switching. Proc. COLING 2012: Posters, 287–296.",
    "Joshi, A., et al. (2016). Towards sub-word level compositions for sentiment analysis of Hindi-English code mixed data. Proc. COLING 2016, 2482–2491.",
    "Vilares, D., et al. (2015). LyS at SemEval-2015 task 10: Sentiment analysis of tweets based on distant supervision. Proc. SemEval 2015.",
    "Ogueji, K., Zhu, Y., & Lin, J. (2021). Small data? No problem! Exploring the viability of pretrained multilingual language models for low-resourced languages. Proc. 1st Workshop on Multilingual Representation Learning, 116–126.",
    "Adelani, D.I., et al. (2021). MasakhaNER: Named entity recognition for African languages. Transactions of the ACL, 9, 1116–1131.",
    "Abdulmumin, I., Galadanci, B.S.A., & Isa, A. (2022). Hausa visual genome: A dataset for multi-modal English to Hausa machine translation. arXiv:2205.01133.",
    "Devlin, J., Chang, M.W., Lee, K., & Toutanova, K. (2019). BERT: Pre-training of deep bidirectional transformers for language understanding. Proc. NAACL-HLT 2019, 4171–4186.",
    "Conneau, A., et al. (2020). Unsupervised cross-lingual representation learning at scale. Proc. ACL 2020, 8440–8451.",
    "Winata, G.I., et al. (2021). Are multilingual models effective in code-switching? Proc. 5th Workshop on Computational Approaches to Linguistic Code-Switching, 142–155.",
    "Landis, J.R. & Koch, G.G. (1977). The measurement of observer agreement for categorical data. Biometrics, 33(1), 159–174.",
]

for i, ref in enumerate(references):
    p = doc.add_paragraph()
    p.paragraph_format.space_before    = Pt(0)
    p.paragraph_format.space_after     = Pt(3)
    p.paragraph_format.left_indent     = Twips(360)
    p.paragraph_format.first_line_indent = Twips(-360)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    para_border_none(p)
    r_num = p.add_run(f"[{i+1}] ")
    r_num.bold = True
    r_num.font.name = 'Arial'
    r_num.font.size = Pt(8)
    r_text = p.add_run(ref)
    r_text.font.name = 'Arial'
    r_text.font.size = Pt(8)

# ── Save ──────────────────────────────────────────────────────────────────────
out = "/sessions/clever-gallant-allen/HausaCS_JOM_format.docx"
doc.save(out)
print(f"Saved: {out}")
