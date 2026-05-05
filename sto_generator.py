"""
STO PDF Generator — core logic.
Auto-detects column name variants across different Excel exports.
Returns PDF as bytes so it works in Streamlit, Flask, or any web framework.
"""

import io
import pandas as pd
from reportlab.lib.pagesizes import A4
from reportlab.platypus import (BaseDocTemplate, PageTemplate, Frame,
                                Table, TableStyle, Paragraph, PageBreak)
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib import colors
from reportlab.lib.units import mm
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.platypus import SimpleDocTemplate as SDT


# ── colour palette ────────────────────────────────────────────────────────────
DARK_BLUE  = colors.HexColor('#1F4E79')
MED_BLUE   = colors.HexColor('#2E75B6')
LIGHT_BLUE = colors.HexColor('#DEEAF1')
LABEL_BG   = colors.HexColor('#D6E4F0')
SUMROW_BG  = colors.HexColor('#BDD7EE')
WHITE      = colors.white
GRID_CLR   = colors.HexColor('#ADB9CA')

PAGE_W, PAGE_H = A4
MARGIN    = 10 * mm
USABLE_W  = PAGE_W - 2 * MARGIN


# ── column name aliases ───────────────────────────────────────────────────────
ALIASES = {
    "doc_col":      ['doc no by S4', 'Doc no by S4', 'doc num by s4',
                     'doc no. by s4', 'Doc no. by s4'],
    "manf":         ['manf', 'Manf', 'menuf', 'manuf'],
    "unit_case":    ['unit case', 'Unit case'],
    "box_qty":      ['Box qty', 'box qty', 'box req'],
    "alu":          ['ALU', 'upc'],          # optional
    "whoh":         ['wh onhand', 'whoh', 'mul wh onhand',
                     'Bantva wh onhand'],    # optional
}

def _find(df, key):
    """Return first matching column name or None."""
    for c in ALIASES[key]:
        if c in df.columns:
            return c
    return None


# ── style helpers ─────────────────────────────────────────────────────────────
def _ps(name, **kw):
    d = dict(fontName='Helvetica', fontSize=7, leading=9, textColor=colors.black)
    d.update(kw)
    return ParagraphStyle(name, **d)

_DOC_TITLE = _ps('T', fontName='Helvetica-Bold', fontSize=9, textColor=WHITE, leading=11)
_LABEL     = _ps('L', fontName='Helvetica-Bold', fontSize=7, textColor=DARK_BLUE)
_VALUE     = _ps('V', fontSize=7)

def _cell(text, center=False, bold=False, size=6.5, color=colors.black):
    return Paragraph(text,
        ParagraphStyle('c',
            fontName='Helvetica-Bold' if bold else 'Helvetica',
            fontSize=size, leading=size + 1.5,
            alignment=TA_CENTER if center else TA_LEFT,
            textColor=color, wordWrap=None))


# ── value formatters ──────────────────────────────────────────────────────────
def _safe(v):
    return str(v) if pd.notna(v) else ''

def _fnum(v):
    try:
        f = float(v)
        if f == 0:
            return '0'
        return f"{f:,.0f}" if f == int(f) else f"{f:,.2f}"
    except Exception:
        return _safe(v)

def _fcode(v):
    """Format barcode/ALU — blank if zero."""
    try:
        f = float(v)
        return '' if f == 0 else str(int(f))
    except Exception:
        return _safe(v)


# ── table builder ─────────────────────────────────────────────────────────────
def _make_table(doc_no, first, total_lines, u_qty, b_qty,
                page_label, doc_df, col_labels, data_cols,
                col_widths, center_cols, numeric_cols, code_cols):

    N = len(col_widths)

    def title_row():
        return ([Paragraph(
            f"STO Document No: {doc_no}    |    {page_label}", _DOC_TITLE)]
            + [''] * (N - 1))

    def detail_row(l1, v1, l2, v2):
        return [Paragraph(l1, _LABEL), '', '',
                Paragraph(v1, _VALUE), '', '',
                Paragraph(l2, _LABEL), '',
                Paragraph(v2, _VALUE)] + [''] * (N - 9)

    all_rows = [
        title_row(),
        detail_row('Header Remarks',   _safe(first['Header Remarks']),
                   'Supplying Plant',  f"{_safe(first['Supplying Plant'])} – "
                                       f"{_safe(first['Supplying Plant Description'])}"),
        detail_row('Receiving Plant',  f"{_safe(first['Receiving Plant'])} – "
                                       f"{_safe(first['Receiving Plant Description'])}",
                   'Storage Location', f"{_safe(first['Receiving Plant Storage Loc.'])} – "
                                       f"{_safe(first['Receiving Plant Storage Loc. Name'])}"),
        detail_row('Total Line Items', str(total_lines),
                   'Total Unit Qty / Box Qty', f"{_fnum(u_qty)}  /  {_fnum(b_qty)}"),
        [_cell(lbl, center=True, bold=True, color=WHITE) for lbl in col_labels],
    ]
    REPEAT = len(all_rows)   # = 5 — all repeat on page break

    for sr, (_, row) in enumerate(doc_df.iterrows(), 1):
        dr = []
        for ci, col in enumerate(data_cols):
            if col == '_sr':
                val = str(sr)
            elif col in code_cols:
                val = _fcode(row[col])
            elif col in numeric_cols:
                val = _fnum(row[col])
            else:
                val = _safe(row[col])
            dr.append(_cell(val, center=ci in center_cols))
        all_rows.append(dr)

    # spans for header rows
    spans = [('SPAN', (0, 0), (N - 1, 0))]
    for r in range(1, 4):
        spans += [
            ('SPAN', (0, r), (2, r)),
            ('SPAN', (3, r), (5, r)),
            ('SPAN', (6, r), (7, r)),
            ('SPAN', (8, r), (N - 1, r)),
        ]

    t = Table(all_rows, colWidths=col_widths, repeatRows=REPEAT)
    t.setStyle(TableStyle([
        *spans,
        # title
        ('BACKGROUND', (0, 0), (N-1, 0), DARK_BLUE),
        ('TEXTCOLOR',  (0, 0), (N-1, 0), WHITE),
        ('FONTNAME',   (0, 0), (N-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE',   (0, 0), (N-1, 0), 9),
        ('TOPPADDING', (0, 0), (N-1, 0), 4),
        ('BOTTOMPADDING', (0, 0), (N-1, 0), 4),
        ('LEFTPADDING',   (0, 0), (N-1, 0), 5),
        # detail label cols
        ('BACKGROUND', (0, 1), (0, 3), LABEL_BG),
        ('BACKGROUND', (6, 1), (6, 3), LABEL_BG),
        ('FONTNAME',   (0, 1), (0, 3), 'Helvetica-Bold'),
        ('FONTNAME',   (6, 1), (6, 3), 'Helvetica-Bold'),
        ('FONTSIZE',   (0, 1), (N-1, 3), 7),
        ('TOPPADDING', (0, 1), (N-1, 3), 3),
        ('BOTTOMPADDING', (0, 1), (N-1, 3), 3),
        ('LEFTPADDING',   (0, 1), (N-1, 3), 4),
        # totals highlight
        ('BACKGROUND', (3, 3), (5, 3), SUMROW_BG),
        ('BACKGROUND', (8, 3), (N-1, 3), SUMROW_BG),
        ('FONTNAME',   (3, 3), (5, 3), 'Helvetica-Bold'),
        ('FONTNAME',   (8, 3), (N-1, 3), 'Helvetica-Bold'),
        # col header
        ('BACKGROUND', (0, 4), (N-1, 4), MED_BLUE),
        ('FONTNAME',   (0, 4), (N-1, 4), 'Helvetica-Bold'),
        ('FONTSIZE',   (0, 4), (N-1, 4), 6.5),
        ('TOPPADDING', (0, 4), (N-1, 4), 3),
        ('BOTTOMPADDING', (0, 4), (N-1, 4), 3),
        # data rows
        ('FONTSIZE',   (0, REPEAT), (N-1, -1), 6.5),
        ('TOPPADDING', (0, REPEAT), (N-1, -1), 2),
        ('BOTTOMPADDING', (0, REPEAT), (N-1, -1), 2),
        ('LEFTPADDING',   (0, 0), (N-1, -1), 3),
        ('RIGHTPADDING',  (0, 0), (N-1, -1), 2),
        ('GRID',  (0, 0), (N-1, -1), 0.4, GRID_CLR),
        ('VALIGN', (0, 0), (N-1, -1), 'MIDDLE'),
        ('ROWBACKGROUNDS', (0, REPEAT), (N-1, -1), [WHITE, LIGHT_BLUE]),
    ]))
    return t


# ── public API ────────────────────────────────────────────────────────────────
def generate_pdf(df: pd.DataFrame) -> bytes:
    """
    Accept a DataFrame, return PDF bytes.
    Auto-detects column variants.
    """
    # resolve columns
    doc_col   = _find(df, 'doc_col')
    manf_col  = _find(df, 'manf')
    uc_col    = _find(df, 'unit_case')
    bq_col    = _find(df, 'box_qty')
    alu_col   = _find(df, 'alu')      # may be None
    wh_col    = _find(df, 'whoh')     # may be None

    if not doc_col:
        raise ValueError("Could not find STO document number column. "
                         "Expected one of: " + str(ALIASES['doc_col']))

    missing = [k for k, v in {'manf': manf_col, 'unit_case': uc_col,
                               'box_qty': bq_col}.items() if v is None]
    if missing:
        raise ValueError(f"Missing required columns: {missing}")

    # build column spec dynamically
    col_labels = ['Sr#', 'Material']
    data_cols  = ['_sr', 'Material']
    raw_w      = [7, 20]

    if alu_col:
        col_labels += ['ALU']
        data_cols  += [alu_col]
        raw_w      += [20]

    col_labels += ['Material Description', 'Receiving Plant',
                   'Unit Qty', 'Box Qty', 'UoM', 'Unit Case', 'Manf']
    data_cols  += ['Material Description', 'Receiving Plant',
                   'Quantity', bq_col, 'UoM', uc_col, manf_col]
    raw_w      += [52 if alu_col else 58, 22, 13, 13, 9, 14, 30]

    if wh_col:
        col_labels += ['WH OH']
        data_cols  += [wh_col]
        raw_w      += [13]

    scale      = USABLE_W / (sum(raw_w) * mm)
    col_widths = [w * mm * scale for w in raw_w]
    N          = len(col_widths)

    # columns whose values are numeric / barcode
    numeric_cols = {'Quantity', bq_col, uc_col}
    if wh_col:
        numeric_cols.add(wh_col)
    code_cols = {alu_col} if alu_col else set()

    # center alignment for numeric / code columns
    center_cols = set()
    for ci, col in enumerate(data_cols):
        if col == '_sr' or col in code_cols or col in numeric_cols or col == 'UoM':
            center_cols.add(ci)

    doc_nos = sorted(df[doc_col].unique())
    grouped = df.groupby(doc_col)

    def _build_story(page_counts=None):
        story = []
        for idx, doc_no in enumerate(doc_nos):
            doc_df = grouped.get_group(doc_no).reset_index(drop=True)
            first  = doc_df.iloc[0]
            u_qty  = doc_df['Quantity'].sum()
            b_qty  = doc_df[bq_col].sum()

            if page_counts:
                n   = page_counts[doc_no]
                lbl = f"Page 1 of {n}" if n == 1 else f"Pages 1 – {n}"
            else:
                lbl = "Page 1 of 1"

            if idx:
                story.append(PageBreak())
            story.append(_make_table(
                doc_no, first, len(doc_df), u_qty, b_qty, lbl,
                doc_df, col_labels, data_cols, col_widths,
                center_cols, numeric_cols, code_cols))
        return story

    # pass 1 — count pages per STO
    sto_page_counts = {}
    for doc_no in doc_nos:
        doc_df = grouped.get_group(doc_no).reset_index(drop=True)
        first  = doc_df.iloc[0]
        u_qty  = doc_df['Quantity'].sum()
        b_qty  = doc_df[bq_col].sum()
        tbl = _make_table(doc_no, first, len(doc_df), u_qty, b_qty,
                          "Page 1 of 1", doc_df, col_labels, data_cols,
                          col_widths, center_cols, numeric_cols, code_cols)
        buf = io.BytesIO()
        t2  = SDT(buf, pagesize=A4, leftMargin=MARGIN, rightMargin=MARGIN,
                  topMargin=10*mm, bottomMargin=12*mm)
        t2.build([tbl])
        sto_page_counts[doc_no] = t2.page

    # build page_map for footers
    page_map = {}
    gp = 1
    for doc_no in doc_nos:
        for lp in range(1, sto_page_counts[doc_no] + 1):
            page_map[gp] = (doc_no, lp, sto_page_counts[doc_no])
            gp += 1

    # pass 2 — final PDF
    class _Doc(BaseDocTemplate):
        def __init__(self, buf, page_map, **kw):
            super().__init__(buf, **kw)
            self._pm = page_map
            frame = Frame(self.leftMargin, self.bottomMargin + 8*mm,
                          self.width, self.height - 8*mm, id='main')
            self.addPageTemplates([
                PageTemplate(id='main', frames=[frame], onPage=self._footer)
            ])

        def _footer(self, canvas, doc):
            canvas.saveState()
            pg   = canvas.getPageNumber()
            info = self._pm.get(pg)
            txt  = (f"STO {info[0]}  –  Page {info[1]} of {info[2]}"
                    if info else f"Page {pg}")
            canvas.setFont('Helvetica', 7)
            canvas.setFillColor(colors.HexColor('#555555'))
            canvas.drawCentredString(PAGE_W / 2, 5*mm, txt)
            canvas.restoreState()

    out = io.BytesIO()
    doc = _Doc(out, page_map, pagesize=A4,
               leftMargin=MARGIN, rightMargin=MARGIN,
               topMargin=10*mm, bottomMargin=18*mm)
    doc.build(_build_story(sto_page_counts))
    return out.getvalue()
