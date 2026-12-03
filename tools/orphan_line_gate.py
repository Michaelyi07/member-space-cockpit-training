#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Chinese orphan-character / orphan-punctuation line gate.

Flags lines that are a single CJK char/alnum, or made only of punctuation.
Whitelist: flowchart branch labels such as 是/否 (intentionally standalone).
Usage: python tools/orphan_line_gate.py [deck.pptx]
       (default: management_cockpit_training.pptx at repo root)
"""
import os
import sys

from pptx import Presentation

for _s in (sys.stdout, sys.stderr):
    _enc = getattr(_s, "encoding", "") or ""
    if _enc.lower().replace("-", "") not in ("utf8", "utf"):
        try:
            _s.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError):
            pass

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PPTX = sys.argv[1] if len(sys.argv) > 1 else os.path.join(ROOT, "management_cockpit_training.pptx")
PUNCT = set("。，、；：？！）》」』】…·—-,.;:!?)]}\"'")
WHITELIST = {"是", "否"}

prs = Presentation(PPTX)
hits = []
for si, slide in enumerate(prs.slides, 1):
    for shp in slide.shapes:
        if not shp.has_text_frame:
            continue
        for para in shp.text_frame.paragraphs:
            for raw in para.text.split("\x0b"):
                ln = raw.strip()
                if not ln or ln in WHITELIST:
                    continue
                if len(ln) == 1 and ("\u4e00" <= ln <= "\u9fff" or ln.isalnum()):
                    hits.append((si, ln))
                elif all(ch in PUNCT for ch in ln):
                    hits.append((si, ln))

if hits:
    print("orphan-line gate FAIL:")
    for si, ln in hits:
        print(f"  slide {si}: {ln!r}")
    sys.exit(1)
print("orphan-line gate: 0 hit(s)")
