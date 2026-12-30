# Makes the workbooks and the Word file other tools write for ao's tests: openpyxl-*.xlsx by openpyxl 3.1.5 and
# python-docx-lists.docx by python-docx 1.1.2. libreoffice-filters.xlsx and libreoffice-criteria.xlsx are
# openpyxl-filters.xlsx and openpyxl-criteria.xlsx saved again by LibreOffice 26.8:
# soffice --headless --convert-to xlsx --outdir <dir> <file>. Run: python3 other-tools.py <out dir>
import sys

import docx
import openpyxl
import openpyxl.comments

OUT = sys.argv[1]


def rows(ws, n, ncols):
    ws.append([f"H{c}" for c in range(1, ncols + 1)])
    for r in range(2, n + 1):
        ws.append([f"Round {r}"] + [f"r{r}c{c}" for c in range(2, ncols)] + [r * 4])


# Three sheets with filter buttons: Alpha filtered (a criterion on A, rows 4 to 6 hidden), Beta sorted, Gamma hidden.
wb = openpyxl.Workbook()
a = wb.active
a.title = "Alpha"
rows(a, 6, 3)
a.auto_filter.ref = "A1:C6"
a.auto_filter.add_filter_column(0, ["Round 2", "Round 3"])
for r in (4, 5, 6):
    a.row_dimensions[r].hidden = True
b = wb.create_sheet("Beta")
rows(b, 5, 4)
b.auto_filter.ref = "A1:D5"
b.auto_filter.add_sort_condition("D2:D5", descending=True)
g = wb.create_sheet("Gamma")
rows(g, 4, 3)
g.auto_filter.ref = "A1:C4"
g.sheet_state = "hidden"
wb.save(f"{OUT}/openpyxl-filters.xlsx")

# A criterion on A shows Round 2 and Round 5: rows 3, 4 and 6 hidden.
wb = openpyxl.Workbook()
d = wb.active
d.title = "Data"
rows(d, 6, 3)
d.auto_filter.ref = "A1:C6"
d.auto_filter.add_filter_column(0, ["Round 2", "Round 5"])
for r in (3, 4, 6):
    d.row_dimensions[r].hidden = True
wb.save(f"{OUT}/openpyxl-criteria.xlsx")

# A note on A2 and none on B2: openpyxl's VML part declares its prefixes, ns0 to ns3, on each shape and none on its root.
wb = openpyxl.Workbook()
n = wb.active
n.title = "Crates"
for row in (["Shelf", "Crates"], ["Upper", 12], ["Lower", 7]):
    n.append(row)
n["A2"].comment = openpyxl.comments.Comment("Count again", "Store desk")
wb.save(f"{OUT}/openpyxl-note.xlsx")

# python-docx's own List Number items, then plain paragraphs.
doc = docx.Document()
doc.add_paragraph("Intro.")
for text in ("Number one.", "Number two.", "Number three."):
    doc.add_paragraph(text, style="List Number")
doc.add_paragraph("Reasons:")
doc.add_paragraph("The end.")
doc.save(f"{OUT}/python-docx-lists.docx")
