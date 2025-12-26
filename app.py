from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, ns

doc = Document()

section = doc.sections[0]
section.top_margin = Inches(1)
section.bottom_margin = Inches(1)
section.left_margin = Inches(1)
section.right_margin = Inches(1)

def add_centered(text, bold=False):
    p = doc.add_paragraph(text)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.runs[0].bold = bold
    p.paragraph_format.space_after = Pt(6)

add_centered("FORM ‘A’", True)
add_centered("MEDIATION APPLICATION FORM", True)
add_centered("[REFER RULE 3(1)]")
add_centered("Mumbai District Legal Services Authority\nCity Civil Court, Mumbai")

doc.add_paragraph("")

table = doc.add_table(rows=1, cols=3)
table.style = "Table Grid"

tbl = table._tbl
tblPr = tbl.tblPr
tblLayout = OxmlElement('w:tblLayout')
tblLayout.set(ns.qn('w:type'), 'fixed')
tblPr.append(tblLayout)

def format_cell(cell, bold=False):
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(6)
    if p.runs:
        p.runs[0].bold = bold

row = table.rows[0].cells
row[0].text = "DETAILS OF PARTIES:"
row[0].merge(row[2])
format_cell(row[0], True)

# Applicant
row = table.add_row().cells
row[0].text = "1"
row[1].text = "Name of Applicant"
row[2].text = "{{client_name}}"
format_cell(row[0])
format_cell(row[1])
format_cell(row[2])

row = table.add_row().cells
row[1].text = "Address and contact details of Applicant"
row[1].merge(row[2])
format_cell(row[1])

row = table.add_row().cells
row[1].text = "Address"
row[1].merge(row[2])
format_cell(row[1])

row = table.add_row().cells
row[1].text = "REGISTERED ADDRESS:"
row[2].text = "{{branch_address}}"
format_cell(row[1], True)
format_cell(row[2])

row = table.add_row().cells
row[1].text = "CORRESPONDENCE BRANCH ADDRESS:"
row[2].text = "{{branch_address}}"
format_cell(row[1], True)
format_cell(row[2])

row = table.add_row().cells
row[1].text = "Telephone No."
row[2].text = "{{mobile}}"
format_cell(row[1])
format_cell(row[2])

row = table.add_row().cells
row[1].text = "Mobile No."
row[2].text = ""
format_cell(row[1])
format_cell(row[2])

row = table.add_row().cells
row[1].text = "Email ID"
row[2].text = "info@kslegal.co.in"
format_cell(row[1])
format_cell(row[2])

row = table.add_row().cells
row[0].text = "2"
row[1].text = "Name, Address and Contact details of Opposite Party:"
row[1].merge(row[2])
format_cell(row[1], True)

row = table.add_row().cells
row[1].text = "Address and contact details of Defendant/s"
row[1].merge(row[2])
format_cell(row[1])

row = table.add_row().cells
row[1].text = "Name"
row[2].text = "{{customer_name}}"
format_cell(row[1])
format_cell(row[2])

row = table.add_row().cells
row[1].text = "Address"
row[1].merge(row[2])
format_cell(row[1])

row = table.add_row().cells
row[1].text = "REGISTERED ADDRESS:"
row[2].text = "__________________________"
format_cell(row[1], True)
format_cell(row[2])

row = table.add_row().cells
row[1].text = "CORRESPONDENCE ADDRESS:"
row[2].text = "__________________________"
format_cell(row[1], True)
format_cell(row[2])

row = table.add_row().cells
row[1].text = "Telephone No."
row[2].text = ""
format_cell(row[1])
format_cell(row[2])

row = table.add_row().cells
row[1].text = "Mobile No."
row[2].text = ""
format_cell(row[1])
format_cell(row[2])

row = table.add_row().cells
row[1].text = "Email ID"
row[2].text = ""
format_cell(row[1])
format_cell(row[2])

# ---------------- DETAILS OF DISPUTE ----------------
row = table.add_row().cells
row[0].text = "DETAILS OF DISPUTE:"
row[0].merge(row[2])
format_cell(row[0], True)

row = table.add_row().cells
row[0].merge(row[2])
row[0].text = (
    "THE COMM. COURTS (PRE-INSTITUTION SETTLEMENT) RULES, 2018\n"
    "Nature of disputes as per section 2(1)(c) of the Commercial Courts Act, 2015 (4 of 2016):"
)

p = row[0].paragraphs[0]
p.paragraph_format.line_spacing = 1.3
p.paragraph_format.space_after = Pt(8)

widths_cm = [0.6, 6.2, 9.6]
for i, w in enumerate(widths_cm):
    for r in table.rows:
        tc = r.cells[i]._tc
        tcPr = tc.get_or_add_tcPr()
        tcW = OxmlElement('w:tcW')
        tcW.set(ns.qn('w:w'), str(int(w * 567)))
        tcW.set(ns.qn('w:type'), 'dxa')
        tcPr.append(tcW)

# Save
doc.save("Form_A_Mediation_Application.docx")
