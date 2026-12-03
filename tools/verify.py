#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Acceptance verification for the management cockpit training deck.

Maps the order's acceptance criteria to real mechanical checks:
  C1: 18-22 pages, speaker notes on every page
  C2: all 7 core metrics give numerator, denominator, reporting period
  C3: AI-query chapter states read-only / cannot trigger writes / review before external citation
  C4: all example numbers marked fictional
Plus desensitization checks (no real phone numbers, no local machine paths).
Run:  python tools/verify.py    (real checks, raw output)
Deps: python-pptx
"""
import json
import os
import re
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
PPTX = os.path.join(ROOT, "management_cockpit_training.pptx")
NOTES = os.path.join(ROOT, "notes_per_page.json")
WF = os.path.join(ROOT, "wireframes")

results = []


def check(name, ok, detail=""):
    results.append((name, bool(ok), detail))
    print(f"[{'PASS' if ok else 'FAIL'}] {name}" + (f" — {detail}" if detail else ""))


# ---------- collect all slide text (shapes incl. tables) ----------
prs = Presentation(PPTX)
slide_texts = []  # list of str, one per slide
pic_count = 0
for sl in prs.slides:
    parts = []
    for shp in sl.shapes:
        if shp.shape_type == 13:  # PICTURE
            pic_count += 1
        if shp.has_text_frame:
            parts.append(shp.text_frame.text)
        if getattr(shp, "has_table", False) and shp.has_table:
            for row in shp.table.rows:
                for cell in row.cells:
                    parts.append(cell.text)
    slide_texts.append("\n".join(parts))
all_text = "\n".join(slide_texts)

# ---------- C1: pages + notes on every page ----------
n = len(prs.slides)
check("C1-pages 18-22", 18 <= n <= 22, f"slides={n}")
notes = json.load(open(NOTES, encoding="utf-8"))
check("C1-notes json 20 entries", len(notes) == n, f"count={len(notes)}")
embedded = 0
embedded_notes = []
for sl in prs.slides:
    t = ""
    if sl.has_notes_slide:
        t = sl.notes_slide.notes_text_frame.text.strip()
    if t:
        embedded += 1
    embedded_notes.append(t)
check("C1-notes embedded in pptx on every page", embedded == n, f"with_notes={embedded}/{n}")

four_tags = ("【讲解词】", "【提问引导】", "【常见误区应答】", "【时间分配】")
ok4 = all(all(tag in embedded_notes[i] for tag in four_tags) for i in range(n))
check("C1-notes carry talk track + question prompts + error responses + time allocation", ok4)

ids = sorted(notes.keys())
check("C1-page ids P01-P20 bound", ids == [f"P{i:02d}" for i in range(1, n + 1)], f"ids={ids[0]}..{ids[-1]}")
# notes order matches slide order one-to-one (embedded text == json value)
mismatch = [f"P{i:02d}" for i in range(1, n + 1) if embedded_notes[i - 1] != notes[f"P{i:02d}"].strip()]
check("C1-notes order matches slide order 1:1", not mismatch, f"mismatch={mismatch}")

# ---------- C2: 7 metrics with numerator / denominator / period ----------
metrics = [
    "在籍会员企业数", "出租率", "续约率", "活动场次与到场率",
    "新增商机数", "商机转化率", "新人独立上岗天数",
]
# metric names appear verbatim in the deck (P02 map, P05 table, deep-dive pages)
for m in metrics:
    check(f"C2-metric verbatim: {m}", m in all_text)

# P05 definition table: 8 rows x 4 cols, 7 metric rows each with non-empty
# numerator / denominator / period columns
tables = []
for sl in prs.slides:
    for shp in sl.shapes:
        if getattr(shp, "has_table", False) and shp.has_table:
            tables.append(shp.table)
check("C2-definition table present", len(tables) >= 1, f"tables={len(tables)}")
tbl = tables[0]
check("C2-table rows = 1 header + 7 metrics", len(tbl.rows) == 8, f"rows={len(tbl.rows)}")
ok_rows = True
detail_rows = []
for ri in range(1, len(tbl.rows)):
    name = tbl.cell(ri, 0).text.strip()
    num, den, per = (tbl.cell(ri, c).text.strip() for c in (1, 2, 3))
    if name not in metrics or not num or not den or not per:
        ok_rows = False
    detail_rows.append(f"{name}:分子[{num[:12]}]分母[{den[:12]}]周期[{per[:10]}]")
check("C2-each of 7 rows has metric name + numerator + denominator + period", ok_rows, "; ".join(detail_rows[:2]) + " …")

# renewal rate formula verbatim (order brief wording)
formula_ok = ("本期到期且已续约的会员企业数" in all_text
              and "本期到期的会员企业数" in all_text
              and re.search(r"续约率\s*[＝=]", all_text))
check("C2-renewal-rate formula verbatim (到期且已续约 ÷ 本期到期)", bool(formula_ok))

# zero-denominator rule: dash, not 0%
check("C2-zero-denominator rule (— not 0%)", ("不显示 0%" in all_text and "「—」" in all_text))

# ---------- C3: read-only query chapter ----------
c3_terms = {
    "只读": "只读" in all_text,
    "不能触发写入": "不能触发写入" in all_text,
    "回答附指标口径与数据时间": "附指标口径与数据时间" in all_text or "回答附指标口径与数据时间" in all_text,
    "AI 不计算金额": "AI 不计算金额" in all_text or ("不计算金额" in all_text),
    "引用前须复核（复核队列）": ("复核队列" in all_text and "引用到对外材料前" in all_text),
    "不得直接对外发送": "不得直接对外发送" in all_text or ("不得直接对外发送" in all_text),
}
for k, ok in c3_terms.items():
    check(f"C3-{k}", ok)
# chapter 6 slides are P15-P17
ch6 = "\n".join(slide_texts[14:17])
check("C3-chapter6 pages P15-P17 carry the boundary wording",
      all(t in ch6 for t in ("只读", "不计算金额", "复核队列")))

# ---------- C4: fictional marking ----------
fict_hits = len(re.findall("虚构", all_text))
check("C4-fictional tags throughout deck (>=20 hits)", fict_hits >= 20, f"hits={fict_hits}")
check("C4-cover carries fictional declaration", "示例数字均为虚构" in slide_texts[0])
wf_files = sorted(f for f in os.listdir(WF) if f.endswith(".svg"))
check("C4-wireframes 5 svg source files, each marked fictional",
      len(wf_files) == 5 and all("虚构" in open(os.path.join(WF, f), encoding="utf-8").read() for f in wf_files),
      f"files={wf_files}")
check("C4-wireframe PNGs embedded on tab-intro pages", pic_count >= 5, f"pictures={pic_count}")

# ---------- desensitization ----------
phone_hits = re.findall(r"(?<!\d)1[3-9]\d{9}(?!\d)", all_text)
check("C4-no real-looking mobile numbers", not phone_hits, f"hits={phone_hits}")
local_hits = [t for t in ("C:\\Users\\", "D:\\WorkBuddy", "localhost", "127.0.0.1") if t.lower() in all_text.lower()]
check("C6-no local machine paths/addresses in deck", not local_hits, f"hits={local_hits}")
# order-brief terms that legitimately end in 集团 (tab wording, must stay verbatim)
ORDER_TERMS = {"本会所与集团"}
client_hits = [t for t in re.findall(r"[\u4e00-\u9fa5]{2,8}(?:有限公司|集团|科技公司)", all_text)
               if t not in ORDER_TERMS]
check("C6-no real-looking company names (X有限公司/集团)", not client_hits, f"hits={client_hits}")

print()
passed = sum(1 for _, ok, _ in results if ok)
print(f"TOTAL: {passed}/{len(results)} checks green")
sys.exit(0 if passed == len(results) else 1)
