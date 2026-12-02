#!/usr/bin/env python3
"""Translate a built review deck with an exact-match string map (layout, numbers and colours untouched).

Usage: translate_deck.py <deck.pptx> <map.json> -o <translated.pptx>
The map is {"English text": "translated text"} for text runs, table cells and chart category labels.
Unmapped strings that contain letters are printed (usually proper names, which stay as they are).
Build the map for a new deck by dumping its strings first: translate_deck.py <deck.pptx> --dump strings.json
Example map: references/translations/es_usd_client_dec2026.json (Spanish).
"""
import argparse, json
from pptx import Presentation
C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
ap = argparse.ArgumentParser(); ap.add_argument("deck"); ap.add_argument("map", nargs="?")
ap.add_argument("-o", "--output"); ap.add_argument("--dump")
a = ap.parse_args()
D = json.load(open(a.map, encoding="utf-8")) if a.map else {}
prs = Presentation(a.deck); seen, miss = [], set()

def run(r):
    t = r.text
    if t.strip() and t not in seen: seen.append(t)
    if t in D: r.text = D[t]
    elif any(c.isalpha() for c in t): miss.add(t)

def walk(shapes):
    for sh in shapes:
        if sh.shape_type == 6: walk(sh.shapes); continue
        if sh.has_text_frame:
            for p in sh.text_frame.paragraphs:
                for r in p.runs: run(r)
        if getattr(sh, "has_table", False) and sh.has_table:
            for row in sh.table.rows:
                for c in row.cells:
                    for p in c.text_frame.paragraphs:
                        for r in p.runs: run(r)
        if getattr(sh, "has_chart", False) and sh.has_chart:
            for cat in sh.chart._chartSpace.iter(C + "cat"):
                for v in cat.iter(C + "v"):
                    if v.text and v.text not in seen: seen.append(v.text)
                    if v.text in D: v.text = D[v.text]

for s in prs.slides: walk(s.shapes)
if a.dump:
    json.dump(seen, open(a.dump, "w", encoding="utf-8"), ensure_ascii=False, indent=0); print("dumped", len(seen))
if a.output:
    prs.save(a.output); print("saved", a.output)
    print("unmapped (kept as is):", sorted(miss))
