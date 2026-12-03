#!/usr/bin/env python3
"""Translate a built review deck with an exact-match string map (layout, numbers and colours untouched).

Usage: translate_deck.py <deck.pptx> <map.json> [<client map.json> ...] -o <translated.pptx>
The map is {"English text": "translated text"} for text runs, table cells and chart category labels.
Unmapped strings that contain letters are printed (usually proper names, which stay as they are).
Build the map for a new deck by dumping its strings first: translate_deck.py <deck.pptx> --dump strings.json
Example map: references/translations/es_usd_client_dec2026.json (Spanish).
"""
import argparse, json, re
from pptx import Presentation
C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
ap = argparse.ArgumentParser(); ap.add_argument("deck"); ap.add_argument("map", nargs="*", help="one or more maps; later ones win")
ap.add_argument("-o", "--output"); ap.add_argument("--dump")
a = ap.parse_args()
D = {}
for m_ in a.map:
    D.update(json.load(open(m_, encoding="utf-8")))
# Number-agnostic fallback: a map entry written for one statement also translates the same sentence with new
# figures (e.g. "Equities 44.3% ..." -> "Equities 44.2% ..."), provided the numbers appear in the same order in
# the English and the translated text. Labels that are only numbers are never touched.
NUM = re.compile(r"[+−-]?\d+(?:[.,]\d+)?")
TPL = []
for k, v in D.items():
    nk, nv = NUM.findall(k), NUM.findall(v)
    if nk and nk == nv and NUM.sub("", k).strip(" %().,/·–-"):
        parts = NUM.split(k)
        rx = re.compile("^" + "([+−-]?\\d+(?:[.,]\\d+)?)".join(re.escape(x) for x in parts) + "$")
        TPL.append((rx, NUM.split(v)))


SUFFIX = re.compile(r"^(.*?)(\s+\([^()]*\d[^()]*\))$")   # chart labels like "Name  (2.9%)"


def lookup(t):
    if t in D: return D[t]
    m = SUFFIX.match(t)
    if m and m.group(1) in D:
        return D[m.group(1)] + m.group(2)
    for rx, vparts in TPL:
        m = rx.match(t)
        if m:
            g = m.groups()
            return "".join(vp + (g[i] if i < len(g) else "") for i, vp in enumerate(vparts))
    return None
prs = Presentation(a.deck); seen, miss = [], set()

def run(r):
    t = r.text
    if t.strip() and t not in seen: seen.append(t)
    tt = lookup(t)
    if tt is not None: r.text = tt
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
                    tt = lookup(v.text or "")
                    if tt is not None: v.text = tt

for s in prs.slides: walk(s.shapes)
if a.dump:
    json.dump(seen, open(a.dump, "w", encoding="utf-8"), ensure_ascii=False, indent=0); print("dumped", len(seen))
if a.output:
    prs.save(a.output); print("saved", a.output)
    print("unmapped (kept as is):", sorted(miss))
