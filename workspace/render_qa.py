# -*- coding: utf-8 -*-
"""Render every slide of a PPTX to PNG (1920x1080) through PowerPoint COM."""

import os
import sys

import win32com.client as win32

src = os.path.abspath(sys.argv[1])
outdir = os.path.abspath(sys.argv[2])
os.makedirs(outdir, exist_ok=True)

app = win32.DispatchEx("PowerPoint.Application")
app.Visible = True
pres = None
try:
    pres = app.Presentations.Open(src, False, False, True)
    for i in range(1, pres.Slides.Count + 1):
        slide = pres.Slides(i)
        path = os.path.join(outdir, "slide%d.png" % i)
        slide.Export(path, "PNG", 1920, 1080)
        print("exported", path, os.path.getsize(path))
finally:
    if pres is not None:
        pres.Close()
    app.Quit()
