"""Export a deck to PDF so the titles keep the Syz orange.

The master's title style uses an orange gradient text fill (accent4 -> FFA400).
PowerPoint shows it, but LibreOffice can't render gradient text and falls back to
black. This copies the deck, gives every title run that has no fill of its own
a solid orange (the gradient's start colour), converts the copy with LibreOffice,
and leaves the .pptx untouched.

usage: python3 export_pdf.py deck.pptx [-o out.pdf]
"""
import argparse, os, shutil, subprocess, tempfile
from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.oxml.ns import qn
from lxml import etree

ORANGE = "FF6C0E"
FILLS = {qn("a:solidFill"), qn("a:gradFill"), qn("a:noFill"), qn("a:pattFill")}

ap = argparse.ArgumentParser(); ap.add_argument("deck"); ap.add_argument("-o")
a = ap.parse_args()
out = a.o or os.path.splitext(a.deck)[0] + ".pdf"
prs = Presentation(a.deck)
for s in prs.slides:
    for sh in s.placeholders:
        if sh.placeholder_format.type not in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE):
            continue
        # a layout that sets its own title colour (e.g. white on the gradient
        # section/cover slides) already renders correctly
        lay = next((l for l in s.slide_layout.placeholders
                    if l.placeholder_format.type == sh.placeholder_format.type), None)
        if lay is not None and any(e.tag in FILLS for e in lay._element.iter()
                                   if e.getparent() is not None and e.getparent().tag in (qn("a:defRPr"), qn("a:rPr"))):
            continue
        for p in sh.text_frame.paragraphs:
            for r in p.runs:
                rPr = r._r.get_or_add_rPr()
                if any(c.tag in FILLS for c in rPr):
                    continue
                f = etree.SubElement(rPr, qn("a:solidFill"))
                etree.SubElement(f, qn("a:srgbClr")).set("val", ORANGE)
                # solidFill must precede latin/ea/cs etc. in the schema
                rPr.remove(f); rPr.insert(0, f)
with tempfile.TemporaryDirectory() as d:
    tmp = os.path.join(d, os.path.splitext(os.path.basename(out))[0] + ".pptx")
    prs.save(tmp)
    subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", d, tmp],
                   check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    shutil.move(tmp[:-5] + ".pdf", out)
print(out)
