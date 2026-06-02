from docx import Document
from docx.shared import Pt, Cm, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy

doc = Document()

# Page margins
section = doc.sections[0]
section.left_margin = Cm(2)
section.right_margin = Cm(2)
section.top_margin = Cm(2)
section.bottom_margin = Cm(2)

def set_cell_bg(cell, color_hex):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), color_hex)
    tcPr.append(shd)

def set_cell_borders(cell, top=True, bottom=True, left=True, right=True):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    for side, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        border = OxmlElement(f'w:{side}')
        if val:
            border.set(qn('w:val'), 'single')
            border.set(qn('w:sz'), '4')
            border.set(qn('w:space'), '0')
            border.set(qn('w:color'), '000000')
        else:
            border.set(qn('w:val'), 'none')
        tcBorders.append(border)
    tcPr.append(tcBorders)

def add_heading(doc, text, level=1, center=True, bold=True, underline=False, size=12):
    p = doc.add_paragraph()
    if center:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    run.bold = bold
    run.font.size = Pt(size)
    if underline:
        run.underline = True
    return p

def add_para(doc, text, bold=False, center=False, size=10, italic=False):
    p = doc.add_paragraph()
    if center:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    run.bold = bold
    run.font.size = Pt(size)
    run.italic = italic
    return p

def add_main_table(doc, section_rows):
    """
    section_rows: list of row data dicts with keys:
      year, shekel_linked, shekel_unlinked, euro_dollar, other, interest, total
    """
    # Column headers (9 columns):
    # Year | Shekel Linked | Shekel Unlinked | Euro/Dollar | Other | Interest (gross, no tax) | Total by Year
    # But the PDF shows: שקלי מדד | שקלי לא צמוד מדד | יורו/דולר | אחר | תשלומי ריבית ברוטו (ללא ניכוי מס) | סה"כ לפי שנים
    # Header row spans: "Principal Repayments" spans columns 2-5, then interest, then total

    headers_top = ['', 'Principal Repayments', '', '', '', 'Gross Interest\nPayments\n(no tax deduction)', 'Total\nby Year']
    headers_sub = ['Year', 'CPI-Linked\nNIS', 'Non-CPI-Linked\nNIS', 'Euro /\nDollar', 'Other', '', '']

    table = doc.add_table(rows=2 + len(section_rows), cols=7)
    table.style = 'Table Grid'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    # Set column widths
    widths = [Cm(2.5), Cm(2.5), Cm(2.5), Cm(2.0), Cm(1.5), Cm(3.5), Cm(2.5)]
    for i, row in enumerate(table.rows):
        for j, cell in enumerate(row.cells):
            cell.width = widths[j]

    # Header row 1
    row0 = table.rows[0]
    row0.cells[0].text = ''
    set_cell_bg(row0.cells[0], 'D9E1F2')

    # Merge cells 1-4 for "Principal Repayments"
    row0.cells[1].merge(row0.cells[4])
    row0.cells[1].text = 'Principal Repayments'
    row0.cells[1].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    row0.cells[1].paragraphs[0].runs[0].bold = True
    row0.cells[1].paragraphs[0].runs[0].font.size = Pt(9)
    set_cell_bg(row0.cells[1], 'D9E1F2')

    row0.cells[5].text = 'Gross Interest\nPayments\n(no tax deduction)'
    row0.cells[5].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    row0.cells[5].paragraphs[0].runs[0].bold = True
    row0.cells[5].paragraphs[0].runs[0].font.size = Pt(8)
    set_cell_bg(row0.cells[5], 'D9E1F2')

    row0.cells[6].text = 'Total\nby Year'
    row0.cells[6].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    row0.cells[6].paragraphs[0].runs[0].bold = True
    row0.cells[6].paragraphs[0].runs[0].font.size = Pt(9)
    set_cell_bg(row0.cells[6], 'D9E1F2')

    # Header row 2
    row1 = table.rows[1]
    sub_headers = ['Year', 'CPI-Linked\nNIS', 'Non-CPI-Linked\nNIS', 'Euro /\nDollar', 'Other', '', '']
    for j, hdr in enumerate(sub_headers):
        row1.cells[j].text = hdr
        row1.cells[j].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        if row1.cells[j].paragraphs[0].runs:
            row1.cells[j].paragraphs[0].runs[0].bold = True
            row1.cells[j].paragraphs[0].runs[0].font.size = Pt(8)
        set_cell_bg(row1.cells[j], 'D9E1F2')

    # Data rows
    for i, rdata in enumerate(section_rows):
        row = table.rows[2 + i]
        vals = [
            rdata.get('year', ''),
            rdata.get('shekel_linked', '0'),
            rdata.get('shekel_unlinked', '0'),
            rdata.get('euro_dollar', '0'),
            rdata.get('other', '0'),
            rdata.get('interest', '0'),
            rdata.get('total', '0'),
        ]
        for j, val in enumerate(vals):
            row.cells[j].text = str(val)
            row.cells[j].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            if row.cells[j].paragraphs[0].runs:
                row.cells[j].paragraphs[0].runs[0].font.size = Pt(9)
            # Last row (total) gets background
            if i == len(section_rows) - 1:
                set_cell_bg(row.cells[j], 'E2EFDA')

    return table

# ============================================================
# DOCUMENT HEADER
# ============================================================
add_heading(doc, 'ELECTRA LTD', level=1, center=True, bold=True, size=14)
add_heading(doc, 'Registration Number: 520028911', level=2, center=True, bold=False, size=10)

doc.add_paragraph()

# Info row
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.add_run('Sent: 25/05/2026    |    Document 126 (Form)    |    Tel Aviv Stock Exchange: www.tase.co.il    |    Israel Securities Authority: www.isa.gov.il').font.size = Pt(8)

p2 = doc.add_paragraph()
p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
p2.add_run('Reference: 2026-01-047794').font.size = Pt(8)

doc.add_paragraph()

# ============================================================
# MAIN TITLE
# ============================================================
add_heading(doc, 'Report on the Status of the Issuer\'s Liabilities by Due Date', level=1, center=True, bold=True, underline=True, size=13)
add_heading(doc, 'Regulations 9d and 38a for the Preparation of Securities Value Reports\n(Quarterly and Immediate Reports), 1970', center=True, bold=True, size=10)

doc.add_paragraph()
add_para(doc, 'Reporting Period: 31/03 for the Current Year 2026', bold=True, size=10)
doc.add_paragraph()

intro = (
    'Below is a breakdown of the issuer\'s liabilities by due date:\n\n'
    'A. The issuer has been informed by its controlling shareholder or its parent company, or by companies controlled by it, '
    'or by the controlling shareholder itself — that as of the date of this report, '
    'the companies under the controlling shareholder\'s control or the controlling shareholder itself '
    'provided loans to the issuer — based on the individual financial reports of the issuer '
    '(reports "Solo") (in NIS thousands):'
)
add_para(doc, intro, size=9)

# ============================================================
# SECTION A TABLE
# ============================================================
section_a_rows = [
    {'year': '1st Year',    'shekel_linked': '0', 'shekel_unlinked': '269,656', 'euro_dollar': '0', 'other': '0', 'interest': '42,608',  'total': '312,264'},
    {'year': '2nd Year',    'shekel_linked': '0', 'shekel_unlinked': '203,777', 'euro_dollar': '0', 'other': '0', 'interest': '35,204',  'total': '238,981'},
    {'year': '3rd Year',    'shekel_linked': '0', 'shekel_unlinked': '203,777', 'euro_dollar': '0', 'other': '0', 'interest': '29,118',  'total': '232,895'},
    {'year': '4th Year',    'shekel_linked': '0', 'shekel_unlinked': '203,777', 'euro_dollar': '0', 'other': '0', 'interest': '23,032',  'total': '226,809'},
    {'year': '5th Year\n& Beyond', 'shekel_linked': '0', 'shekel_unlinked': '728,400', 'euro_dollar': '0', 'other': '0', 'interest': '49,096',  'total': '777,496'},
    {'year': 'TOTAL',       'shekel_linked': '0', 'shekel_unlinked': '1,609,387', 'euro_dollar': '0', 'other': '0', 'interest': '179,058', 'total': '1,788,445'},
]
add_main_table(doc, section_a_rows)

doc.add_paragraph()

# ============================================================
# SECTION B
# ============================================================
b_text = (
    'B. External parties and/or other shareholders (by bank or otherwise) provided loans to the issuer, '
    'by parties under the control of the issuer, the controlling shareholder of the issuer, '
    'or companies under the control of the controlling shareholder — based on the individual financial reports '
    'of the issuer (reports "Solo") (in NIS thousands):'
)
add_para(doc, b_text, size=9)

section_b_rows = [
    {'year': '1st Year',    'shekel_linked': '0', 'shekel_unlinked': '200,000', 'euro_dollar': '0', 'other': '0', 'interest': '9,500', 'total': '209,500'},
    {'year': '2nd Year',    'shekel_linked': '0', 'shekel_unlinked': '0',       'euro_dollar': '0', 'other': '0', 'interest': '0',     'total': '0'},
    {'year': '3rd Year',    'shekel_linked': '0', 'shekel_unlinked': '0',       'euro_dollar': '0', 'other': '0', 'interest': '0',     'total': '0'},
    {'year': '4th Year',    'shekel_linked': '0', 'shekel_unlinked': '0',       'euro_dollar': '0', 'other': '0', 'interest': '0',     'total': '0'},
    {'year': '5th Year\n& Beyond', 'shekel_linked': '0', 'shekel_unlinked': '0', 'euro_dollar': '0', 'other': '0', 'interest': '0',   'total': '0'},
    {'year': 'TOTAL',       'shekel_linked': '0', 'shekel_unlinked': '200,000', 'euro_dollar': '0', 'other': '0', 'interest': '9,500', 'total': '209,500'},
]
add_main_table(doc, section_b_rows)

doc.add_paragraph()

# ============================================================
# SECTION C
# ============================================================
c_text = (
    'C. Israeli banks — based on individual financial reports of the issuer (reports "Solo") (in NIS thousands):'
)
add_para(doc, c_text, size=9)

section_c_rows = [
    {'year': '1st Year',    'shekel_linked': '0', 'shekel_unlinked': '85,000',  'euro_dollar': '0', 'other': '0', 'interest': '12,390', 'total': '97,390'},
    {'year': '2nd Year',    'shekel_linked': '0', 'shekel_unlinked': '112,500', 'euro_dollar': '0', 'other': '0', 'interest': '6,659',  'total': '119,159'},
    {'year': '3rd Year',    'shekel_linked': '0', 'shekel_unlinked': '37,500',  'euro_dollar': '0', 'other': '0', 'interest': '2,189',  'total': '39,689'},
    {'year': '4th Year',    'shekel_linked': '0', 'shekel_unlinked': '18,750',  'euro_dollar': '0', 'other': '0', 'interest': '279',    'total': '19,029'},
    {'year': '5th Year\n& Beyond', 'shekel_linked': '0', 'shekel_unlinked': '0', 'euro_dollar': '0', 'other': '0', 'interest': '0',    'total': '0'},
    {'year': 'TOTAL',       'shekel_linked': '0', 'shekel_unlinked': '253,750', 'euro_dollar': '0', 'other': '0', 'interest': '21,517', 'total': '275,267'},
]
add_main_table(doc, section_c_rows)

doc.add_paragraph()

# ============================================================
# SECTION D
# ============================================================
d_text = (
    'D. Israeli non-bank lenders — based on individual financial reports of the issuer (reports "Solo") (in NIS thousands):'
)
add_para(doc, d_text, size=9)

# All zeros
section_d_rows = [
    {'year': yr, 'shekel_linked': '0', 'shekel_unlinked': '0', 'euro_dollar': '0', 'other': '0', 'interest': '0', 'total': '0'}
    for yr in ['1st Year', '2nd Year', '3rd Year', '4th Year', '5th Year\n& Beyond', 'TOTAL']
]
add_main_table(doc, section_d_rows)

doc.add_paragraph()

# ============================================================
# SECTION E (Summary of A-D + external banks/non-banks)
# ============================================================
e_text = (
    'E. Sum of tables A–D, net of external banks and non-bank lenders — based on individual financial reports '
    'of the issuer (reports "Solo") (in NIS thousands):'
)
add_para(doc, e_text, size=9)

section_e_rows = [
    {'year': '1st Year',    'shekel_linked': '0', 'shekel_unlinked': '554,656', 'euro_dollar': '0', 'other': '0', 'interest': '64,498', 'total': '619,154'},
    {'year': '2nd Year',    'shekel_linked': '0', 'shekel_unlinked': '316,277', 'euro_dollar': '0', 'other': '0', 'interest': '41,863', 'total': '358,140'},
    {'year': '3rd Year',    'shekel_linked': '0', 'shekel_unlinked': '241,277', 'euro_dollar': '0', 'other': '0', 'interest': '31,307', 'total': '272,584'},
    {'year': '4th Year',    'shekel_linked': '0', 'shekel_unlinked': '222,527', 'euro_dollar': '0', 'other': '0', 'interest': '23,311', 'total': '245,838'},
    {'year': '5th Year\n& Beyond', 'shekel_linked': '0', 'shekel_unlinked': '728,400', 'euro_dollar': '0', 'other': '0', 'interest': '49,096', 'total': '777,496'},
    {'year': 'TOTAL',       'shekel_linked': '0', 'shekel_unlinked': '2,063,137', 'euro_dollar': '0', 'other': '0', 'interest': '210,075', 'total': '2,273,212'},
]
add_main_table(doc, section_e_rows)

doc.add_paragraph()

# ============================================================
# SECTION F
# ============================================================
f_text = (
    'F. Israeli external parties (including financial liabilities and commitments to a single counterparty) — '
    'based on individual financial reports of the issuer (reports "Solo") (in NIS thousands):'
)
add_para(doc, f_text, size=9)

section_f_rows = [
    {'year': '1st Year',    'shekel_linked': '0', 'shekel_unlinked': '344,388', 'euro_dollar': '6,305', 'other': '0', 'interest': '0', 'total': '350,693'},
    {'year': '2nd Year',    'shekel_linked': '0', 'shekel_unlinked': '0',       'euro_dollar': '0',     'other': '0', 'interest': '0', 'total': '0'},
    {'year': '3rd Year',    'shekel_linked': '0', 'shekel_unlinked': '0',       'euro_dollar': '0',     'other': '0', 'interest': '0', 'total': '0'},
    {'year': '4th Year',    'shekel_linked': '0', 'shekel_unlinked': '0',       'euro_dollar': '0',     'other': '0', 'interest': '0', 'total': '0'},
    {'year': '5th Year\n& Beyond', 'shekel_linked': '0', 'shekel_unlinked': '0', 'euro_dollar': '0',   'other': '0', 'interest': '0', 'total': '0'},
    {'year': 'One-time\nOccurrence', 'shekel_linked': '0', 'shekel_unlinked': '0', 'euro_dollar': '0', 'other': '0', 'interest': '0', 'total': '0'},
    {'year': 'TOTAL',       'shekel_linked': '0', 'shekel_unlinked': '344,388', 'euro_dollar': '6,305', 'other': '0', 'interest': '0', 'total': '350,693'},
]
add_main_table(doc, section_f_rows)

doc.add_paragraph()

# ============================================================
# SECTION Z
# ============================================================
z_text = (
    'Z. Israeli external parties (including financial liabilities and commitments to a single counterparty) '
    'of the entire consolidated group, for issuers whose consolidated financial statements are reported above '
    'in table F (in NIS thousands):'
)
add_para(doc, z_text, size=9)

section_z_rows = [
    {'year': '1st Year',    'shekel_linked': '1,485', 'shekel_unlinked': '2,097,845', 'euro_dollar': '26,351', 'other': '59,007', 'interest': '0', 'total': '2,184,688'},
    {'year': '2nd Year',    'shekel_linked': '0',     'shekel_unlinked': '0',         'euro_dollar': '0',      'other': '11,293', 'interest': '0', 'total': '11,293'},
    {'year': '3rd Year',    'shekel_linked': '0',     'shekel_unlinked': '0',         'euro_dollar': '0',      'other': '0',      'interest': '0', 'total': '0'},
    {'year': '4th Year',    'shekel_linked': '0',     'shekel_unlinked': '0',         'euro_dollar': '0',      'other': '0',      'interest': '0', 'total': '0'},
    {'year': '5th Year\n& Beyond', 'shekel_linked': '0', 'shekel_unlinked': '0',     'euro_dollar': '0',      'other': '0',      'interest': '0', 'total': '0'},
    {'year': 'One-time\nOccurrence', 'shekel_linked': '0', 'shekel_unlinked': '0',   'euro_dollar': '0',      'other': '0',      'interest': '0', 'total': '0'},
    {'year': 'TOTAL',       'shekel_linked': '1,485', 'shekel_unlinked': '2,097,845', 'euro_dollar': '26,351', 'other': '70,300', 'interest': '0', 'total': '2,195,981'},
]
add_main_table(doc, section_z_rows)

doc.add_paragraph()

# ============================================================
# SECTION H
# ============================================================
h_text = (
    'H. Total of Israeli external parties, external banks and non-bank lenders of the entire consolidated group, '
    'for issuers whose consolidated financial statements are reported above in tables A–D (in NIS thousands):'
)
add_para(doc, h_text, size=9)

section_h_rows = [
    {'year': '1st Year',    'shekel_linked': '2,797', 'shekel_unlinked': '2,271,592', 'euro_dollar': '162,450', 'other': '8,439',  'interest': '145,553', 'total': '2,590,831'},
    {'year': '2nd Year',    'shekel_linked': '3,026', 'shekel_unlinked': '226,892',   'euro_dollar': '1,630',   'other': '0',      'interest': '91,337',  'total': '322,885'},
    {'year': '3rd Year',    'shekel_linked': '3,098', 'shekel_unlinked': '162,091',   'euro_dollar': '560',     'other': '0',      'interest': '43,693',  'total': '209,442'},
    {'year': '4th Year',    'shekel_linked': '3,203', 'shekel_unlinked': '96,435',    'euro_dollar': '66',      'other': '0',      'interest': '26,429',  'total': '126,133'},
    {'year': '5th Year\n& Beyond', 'shekel_linked': '35,844', 'shekel_unlinked': '250,759', 'euro_dollar': '28', 'other': '0',    'interest': '47,804',  'total': '334,435'},
    {'year': 'TOTAL',       'shekel_linked': '47,968', 'shekel_unlinked': '3,007,769', 'euro_dollar': '164,734', 'other': '8,439', 'interest': '354,816', 'total': '3,583,726'},
]
add_main_table(doc, section_h_rows)

doc.add_paragraph()

# ============================================================
# SECTION T
# ============================================================
t_text = (
    'T. Revenues that will be provided to the issuer by a company that the issuer has control over '
    'or by the parent company that provides the issuer with the reported cash flow (in NIS thousands):'
)
add_para(doc, t_text, size=9)

section_t_rows = [
    {'year': yr, 'shekel_linked': '0', 'shekel_unlinked': '0', 'euro_dollar': '0', 'other': '0', 'interest': '0', 'total': '0'}
    for yr in ['1st Year', '2nd Year', '3rd Year', '4th Year', '5th Year\n& Beyond', 'TOTAL']
]
add_main_table(doc, section_t_rows)

doc.add_paragraph()

# ============================================================
# SECTION Y
# ============================================================
y_text = (
    'Y. Revenues that will be provided to the issuer by companies under its control, '
    'and the issuer does not provide the cash flow to the controlling shareholder, '
    'and the issuer does not report that the parent company provides the cash flow '
    'to the controlling shareholder (in NIS thousands):'
)
add_para(doc, y_text, size=9)

section_y_rows = [
    {'year': yr, 'shekel_linked': '0', 'shekel_unlinked': '0', 'euro_dollar': '0', 'other': '0', 'interest': '0', 'total': '0'}
    for yr in ['1st Year', '2nd Year', '3rd Year', '4th Year', '5th Year\n& Beyond', 'TOTAL']
]
add_main_table(doc, section_y_rows)

doc.add_paragraph()

# ============================================================
# SECTION "Aleph" (א)
# ============================================================
aleph_text = (
    '"A." Revenues that will be provided to the issuer by consolidated companies '
    'that the issuer does not provide the reported cash flow, for companies under its control '
    '(in NIS thousands):'
)
add_para(doc, aleph_text, size=9)

section_aleph_rows = [
    {'year': '1st Year',    'shekel_linked': '0', 'shekel_unlinked': '0',       'euro_dollar': '0', 'other': '0', 'interest': '7,162', 'total': '7,162'},
    {'year': '2nd Year',    'shekel_linked': '0', 'shekel_unlinked': '142,663', 'euro_dollar': '0', 'other': '0', 'interest': '3,581', 'total': '146,244'},
    {'year': '3rd Year',    'shekel_linked': '0', 'shekel_unlinked': '0',       'euro_dollar': '0', 'other': '0', 'interest': '0',     'total': '0'},
    {'year': '4th Year',    'shekel_linked': '0', 'shekel_unlinked': '0',       'euro_dollar': '0', 'other': '0', 'interest': '0',     'total': '0'},
    {'year': '5th Year\n& Beyond', 'shekel_linked': '0', 'shekel_unlinked': '0', 'euro_dollar': '0', 'other': '0', 'interest': '0',   'total': '0'},
    {'year': 'TOTAL',       'shekel_linked': '0', 'shekel_unlinked': '142,663', 'euro_dollar': '0', 'other': '0', 'interest': '10,743', 'total': '153,406'},
]
add_main_table(doc, section_aleph_rows)

doc.add_paragraph()

# ============================================================
# SIGNATORIES TABLE
# ============================================================
add_para(doc, 'Authorized Signatories on Behalf of the Issuer:', bold=True, size=10)

sig_table = doc.add_table(rows=3, cols=2)
sig_table.style = 'Table Grid'

headers_sig = ['Name of Signatory', 'Position']
for j, h in enumerate(headers_sig):
    sig_table.rows[0].cells[j].text = h
    sig_table.rows[0].cells[j].paragraphs[0].runs[0].bold = True
    sig_table.rows[0].cells[j].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_cell_bg(sig_table.rows[0].cells[j], 'D9E1F2')

sig_data = [
    ('1   Shai Amsellem', 'CFO'),
    ('2   Ronit Brazili', 'Other – Legal Counsel and Corporate Secretary'),
]
for i, (name, pos) in enumerate(sig_data):
    sig_table.rows[i+1].cells[0].text = name
    sig_table.rows[i+1].cells[1].text = pos

doc.add_paragraph()

# ============================================================
# FOOTNOTE / EXPLANATION
# ============================================================
note = (
    'Note: Pursuant to Regulation 5 of the Securities Value Preparation Regulations (Quarterly and Immediate Reports) '
    '(1970), this report was submitted by the authorized signatories on behalf of the issuer. '
    'The green background indicates where results were found.'
)
p_note = doc.add_paragraph()
run_note = p_note.add_run(note)
run_note.font.size = Pt(8)
run_note.font.color.rgb = RGBColor(0x70, 0x70, 0x70)

doc.add_paragraph()

# ============================================================
# COMPANY DETAILS (bottom)
# ============================================================
add_para(doc, 'Reference numbers of prior documents (no district in this field, the ruling applies):',
         bold=False, size=9)

doc.add_paragraph()

footer_tbl = doc.add_table(rows=1, cols=2)
footer_tbl.style = 'Table Grid'
footer_tbl.rows[0].cells[0].text = (
    'Issuer\'s securities registrar at the Tel Aviv Stock Exchange\n'
    'Issuer Name: Electra\n'
    'Address: Z\'vutinsky 2, Ramat Gan 5250501\n'
    'Tel: 03-7535676  |  Fax: 03-7535677\n'
    'Last update date: 04/02/2025'
)
footer_tbl.rows[0].cells[0].paragraphs[0].runs[0].font.size = Pt(8)
footer_tbl.rows[0].cells[1].text = ''

doc.add_paragraph()

# PAGE 4 content
doc.add_page_break()

add_para(doc, 'Electronic Mail: corpsecretary@electra.co.il    |    Company Website: www.electra.co.il', size=9, center=True)
doc.add_paragraph()
add_para(doc, 'Former names of Electra (Israel) Ltd.', bold=True, size=10, center=True)
doc.add_paragraph()
add_para(doc,
    'Electronic reporting name: Amsellem Shai  |  Position: CFO  |  Company name in the system:\n'
    'Address: Z\'vutinsky 2, Ramat Gan 5250501  |  Tel: 03-7535676  |  Fax: 03-7535677  |  '
    'Email: shaia@electra.co.il',
    size=9
)

# Save
output_path = '/home/user/BioGitApp/Electra_Liabilities_Q3_2026_EN.docx'
doc.save(output_path)
print(f'Saved to {output_path}')
