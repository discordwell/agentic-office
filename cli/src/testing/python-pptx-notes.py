# Makes python-pptx-notes.pptx, a deck as python-pptx 1.0.2 writes one from its own template: four slides, speaker
# notes on three. python-pptx relates the notes master to the presentation but lists it in no p:notesMasterIdLst, and
# each notes slide's slide number placeholder has no p:txBody. Run: python3 python-pptx-notes.py <out.pptx>
import sys

from pptx import Presentation
from pptx.util import Inches

prs = Presentation()
title, body, title_only = prs.slide_layouts[0], prs.slide_layouts[1], prs.slide_layouts[5]

s = prs.slides.add_slide(title)
s.shapes.title.text = "Checks on tablets"
s.placeholders[1].text = "Kitchen operations, March"
s.notes_slide.notes_text_frame.text = "Open with the one decision we need today."

s = prs.slides.add_slide(body)
s.shapes.title.text = "What changes"
frame = s.placeholders[1].text_frame
frame.text = "Temperature checks move from paper to tablets"
point = frame.add_paragraph()
point.text = "Each entry carries its time and its cook"
point.level = 1
s.notes_slide.notes_text_frame.text = "Two points only.\nKeep the second one short."

s = prs.slides.add_slide(title_only)
s.shapes.title.text = "Costs"
table = s.shapes.add_table(3, 2, Inches(1), Inches(2), Inches(6), Inches(1.5)).table
for r, (item, cost) in enumerate([("Item", "Cost"), ("Tablets", "£1,200"), ("Training", "£300")]):
    table.cell(r, 0).text = item
    table.cell(r, 1).text = cost

s = prs.slides.add_slide(body)
s.shapes.title.text = "Next steps"
s.placeholders[1].text = "Decide by 19 February"
s.notes_slide.notes_text_frame.text = "Ask for the decision, then stop."

prs.save(sys.argv[1])
