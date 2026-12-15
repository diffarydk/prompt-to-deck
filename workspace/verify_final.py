# -*- coding: utf-8 -*-
"""Verification of the final animated deck (python-pptx side + XML inspection)."""

import json
import os
import sys

from pptx import Presentation

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SPEC = os.path.join(ROOT, "workspace", "animation_spec.json")
FINAL = sys.argv[1] if len(sys.argv) > 1 else os.path.join(
    ROOT, "output", "telkom_university_computer_engineering.pptx")

spec = json.load(open(SPEC, encoding="utf-8"))
prs = Presentation(FINAL)
print("file:", FINAL, os.path.getsize(FINAL), "bytes")
print("slides:", len(prs.slides))
assert len(prs.slides) == 5

errors = []


def walk(shapes):
    for sh in shapes:
        yield sh
        if sh.shape_type == 6:
            yield from walk(sh.shapes)


for s in spec["slides"]:
    n = s["slide"]
    slide = prs.slides[n - 1]
    names = [sh.name for sh in walk(slide.shapes)]
    dup = {x for x in names if names.count(x) > 1}
    print("\n--- slide %d: %d shapes (incl. group children), duplicates: %s" % (
        n, len(names), sorted(dup) or "none"))
    for a in s["animations"]:
        t = a["target"]
        c = names.count(t)
        ok = c == 1
        if not ok:
            errors.append("slide %d target %s count=%d" % (n, t, c))
        print("   target %-14s count=%d  %s  %s" % (t, c, a["effect"], "OK" if ok else "FAIL"))
    morphs = sorted(x for x in names if x.startswith("!!MORPH_"))
    print("   morph objects:", morphs)

# morph pairing
for a, b, expected in ((1, 2, ["!!MORPH_EYEBROW", "!!MORPH_HERO"]),
                       (3, 4, ["!!MORPH_PRODI"])):
    na = [sh.name for sh in walk(prs.slides[a - 1].shapes)]
    nb = [sh.name for sh in walk(prs.slides[b - 1].shapes)]
    ma = sorted(x for x in na if x.startswith("!!MORPH_"))
    mb = sorted(x for x in nb if x.startswith("!!MORPH_"))
    types_a = {sh.name: sh.shape_type for sh in walk(prs.slides[a - 1].shapes)}
    types_b = {sh.name: sh.shape_type for sh in walk(prs.slides[b - 1].shapes)}
    ok = ma == mb == expected and all(types_a[m] == types_b[m] for m in expected)
    print("\nmorph pair %d->%d: %s == %s types=%s -> %s" % (
        a, b, ma, mb, [str(types_a[m]) for m in ma], "OK" if ok else "FAIL"))
    if not ok:
        errors.append("morph pair %d->%d" % (a, b))

# transitions / timing present in XML
for i, slide in enumerate(prs.slides, 1):
    xml = slide._element.xml
    tr = slide._element.find(
        "{http://schemas.openxmlformats.org/presentationml/2006/main}transition")
    info = "none"
    if tr is not None:
        info = tr.attrib
    print("slide %d xml transition: %s | timing=%s" % (
        i, info, "p:timing" in xml))

print("\nERRORS:", errors if errors else "none")
