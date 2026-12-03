#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Render every slide to PNG via PowerPoint COM for visual QA."""
import os
import sys
from win32com import client

for _s in (sys.stdout, sys.stderr):
    _enc = getattr(_s, "encoding", "") or ""
    if _enc.lower().replace("-", "") not in ("utf8", "utf"):
        try:
            _s.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError):
            pass

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PPTX = os.path.join(ROOT, "management_cockpit_training.pptx")
OUTDIR = os.path.join(ROOT, "evidence", "render")
os.makedirs(OUTDIR, exist_ok=True)
app = client.Dispatch("PowerPoint.Application")
app.Visible = True
pres = app.Presentations.Open(PPTX, WithWindow=False, ReadOnly=True)
try:
    for i, slide in enumerate(pres.Slides, 1):
        slide.Export(os.path.join(OUTDIR, f"page_{i:02d}.png"), "PNG", 1280, 720)
finally:
    pres.Close()
    app.Quit()
print("RENDER_OK", len(os.listdir(OUTDIR)), "pages ->", OUTDIR)
