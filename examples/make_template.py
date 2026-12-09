#!/usr/bin/env python3
"""Generate the fictional example's editable master/layout template."""

import argparse
from copy import deepcopy
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt

parser = argparse.ArgumentParser(description=__doc__)
parser.add_argument("template", type=Path)
args = parser.parse_args()
prs = Presentation()
prs.slide_width = Inches(13.333333)
prs.slide_height = Inches(7.5)
master = prs.slide_masters[0]
master.background.fill.solid()
master.background.fill.fore_color.rgb = RGBColor.from_string("F3F7F8")
for name in ("Title and Content", "Title Only"):
    layout = next(layout for layout in master.slide_layouts if layout.name == name)
    header = next(s for s in layout.placeholders if s.placeholder_format.idx == 0)
    header.left, header.top, header.width, header.height = map(Inches, [0.72, 0.57, 11.9, 0.82])
    if name == "Title and Content":
        body = next(s for s in layout.placeholders if s.placeholder_format.idx == 1)
        body.left, body.top, body.width, body.height = map(Inches, [0.88, 1.95, 11.45, 4.3])
# Put the demo acknowledgement on the master, so every actual slide inherits it.
mock = prs.slides.add_slide(prs.slide_layouts[6])
foot = mock.shapes.add_textbox(Inches(0.72), Inches(7.03), Inches(6), Inches(0.27))
foot.text_frame.margin_left = 0
foot.text_frame.margin_top = 0
p = foot.text_frame.paragraphs[0]
p.text = "Fictional research demo"
p.font.size = Pt(11)
p.font.color.rgb = RGBColor.from_string("537084")
native = deepcopy(foot._element)
for element in native.iter():
    if element.tag.endswith("}cNvPr"):
        element.set("id", "900")
        element.set("name", "Demo acknowledgement from the master")
master.shapes._spTree.append(native)
sid = prs.slides._sldIdLst[0]
prs.part.drop_rel(sid.rId)
prs.slides._sldIdLst.remove(sid)
args.template.parent.mkdir(parents=True, exist_ok=True)
prs.save(args.template)
