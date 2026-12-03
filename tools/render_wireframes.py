#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Render wireframes/*.svg to build/render/*.png via Microsoft Edge headless.

These PNGs are embedded into the deck by build_pptx.py. Run this before
build_pptx.py whenever a wireframe SVG changes:

    python tools/render_wireframes.py

Requires Microsoft Edge (msedge.exe) at the default install path; editable
sources stay under wireframes/ as plain SVG files.
"""
import os
import subprocess
import sys

for _s in (sys.stdout, sys.stderr):
    _enc = getattr(_s, "encoding", "") or ""
    if _enc.lower().replace("-", "") not in ("utf8", "utf"):
        try:
            _s.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError):
            pass

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
WF = os.path.join(ROOT, "wireframes")
OUT = os.path.join(ROOT, "build", "render")
EDGE_CANDIDATES = [
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
]
# svg name -> (width, height) matching each SVG's viewBox size
SIZES = {
    "cockpit_business.svg": (900, 560),
    "cockpit_funnel.svg": (900, 520),
    "cockpit_risk.svg": (900, 520),
    "cockpit_approval.svg": (900, 520),
    "agent_quality_report.svg": (900, 520),
}

edge = next((p for p in EDGE_CANDIDATES if os.path.exists(p)), None)
if not edge:
    raise SystemExit("msedge.exe not found at default install paths")

os.makedirs(OUT, exist_ok=True)
for name, (w, h) in SIZES.items():
    src = os.path.join(WF, name)
    dst = os.path.join(OUT, os.path.splitext(name)[0] + ".png")
    if not os.path.exists(src):
        raise SystemExit(f"missing wireframe source: {src}")
    subprocess.run(
        [edge, "--headless", "--disable-gpu",
         f"--screenshot={dst}", f"--window-size={w},{h}",
         "--default-background-color=FFFFFFFF", src.as_uri() if False else "file:///" + src.replace("\\", "/")],
        check=True, capture_output=True,
    )
    ok = os.path.exists(dst) and os.path.getsize(dst) > 1000
    print(f"{'OK' if ok else 'FAIL'} {name} -> {dst} ({os.path.getsize(dst) if os.path.exists(dst) else 0} bytes)")
    if not ok:
        sys.exit(1)
print(f"RENDER_OK {len(SIZES)} wireframes -> {OUT}")
