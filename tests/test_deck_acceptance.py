# -*- coding: utf-8 -*-
"""Pytest wrapper for the deck's acceptance checks (order AC → mechanical tests).

Real checks against management_cockpit_training.pptx; each test maps one
acceptance criterion or deliverable component.
Run:  python -m pytest tests/ -q
"""
import json
import os
import re
import sys

import pytest
from pptx import Presentation

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PPTX = os.path.join(ROOT, "management_cockpit_training.pptx")
NOTES = os.path.join(ROOT, "notes_per_page.json")

METRICS = [
    "在籍会员企业数", "出租率", "续约率", "活动场次与到场率",
    "新增商机数", "商机转化率", "新人独立上岗天数",
]
FOUR_TAGS = ("【讲解词】", "【提问引导】", "【常见误区应答】", "【时间分配】")


@pytest.fixture(scope="module")
def deck():
    prs = Presentation(PPTX)
    texts, notes_text = [], []
    for sl in prs.slides:
        parts = []
        for shp in sl.shapes:
            if shp.has_text_frame:
                parts.append(shp.text_frame.text)
            if getattr(shp, "has_table", False) and shp.has_table:
                for row in shp.table.rows:
                    for cell in row.cells:
                        parts.append(cell.text)
        texts.append("\n".join(parts))
        notes_text.append(
            sl.notes_slide.notes_text_frame.text.strip()
            if sl.has_notes_slide else ""
        )
    return prs, texts, notes_text


def test_ac1_page_count_in_18_22(deck):
    prs, _, _ = deck
    assert 18 <= len(prs.slides) <= 22


def test_ac1_note_on_every_page(deck):
    prs, _, notes_text = deck
    assert all(notes_text)
    assert len(notes_text) == len(prs.slides)


def test_ac1_notes_carry_four_elements(deck):
    _, _, notes_text = deck
    for note in notes_text:
        for tag in FOUR_TAGS:
            assert tag in note


def test_ac1_notes_json_matches_slide_order_1to1(deck):
    prs, _, notes_text = deck
    notes = json.load(open(NOTES, encoding="utf-8"))
    assert sorted(notes) == [f"P{i:02d}" for i in range(1, len(prs.slides) + 1)]
    for i in range(len(prs.slides)):
        assert notes_text[i] == notes[f"P{i + 1:02d}"].strip()


def test_ac2_seven_metrics_verbatim(deck):
    _, texts, _ = deck
    all_text = "\n".join(texts)
    for m in METRICS:
        assert m in all_text


def test_ac2_definition_table_7_rows_with_three_columns(deck):
    _, texts, _ = deck
    tbl = None
    for sl in Presentation(PPTX).slides:
        for shp in sl.shapes:
            if getattr(shp, "has_table", False) and shp.has_table:
                tbl = shp.table
    assert tbl is not None and len(tbl.rows) == 8
    for ri in range(1, 8):
        assert tbl.cell(ri, 0).text.strip() in METRICS
        assert all(tbl.cell(ri, c).text.strip() for c in (1, 2, 3))


def test_ac2_renewal_rate_formula_verbatim(deck):
    _, texts, _ = deck
    all_text = "\n".join(texts)
    assert "本期到期且已续约的会员企业数" in all_text
    assert "本期到期的会员企业数" in all_text
    assert re.search(r"续约率\s*[＝=]", all_text)


def test_ac3_readonly_boundaries_on_chapter6_pages(deck):
    _, texts, _ = deck
    ch6 = "\n".join(texts[14:17])  # P15-P17
    for term in ("只读", "不能触发写入", "不计算金额", "复核队列", "不得直接对外发送"):
        assert term in ch6


def test_ac3_answers_carry_definition_and_data_time(deck):
    _, texts, _ = deck
    all_text = "\n".join(texts)
    assert "附指标口径与数据时间" in all_text or "回答附指标口径与数据时间" in all_text


def test_ac4_all_example_numbers_marked_fictional(deck):
    _, texts, _ = deck
    all_text = "\n".join(texts)
    assert len(re.findall("虚构", all_text)) >= 20
    assert "示例数字均为虚构" in texts[0]  # cover declaration


def test_ac4_wireframes_five_svg_sources_marked_fictional():
    wf = os.path.join(ROOT, "wireframes")
    svgs = [f for f in os.listdir(wf) if f.endswith(".svg")]
    assert len(svgs) == 5
    for f in svgs:
        assert "虚构" in open(os.path.join(wf, f), encoding="utf-8").read()


def test_deliverable_pdf_exists():
    assert os.path.exists(os.path.join(ROOT, "management_cockpit_training.pdf"))
    assert os.path.getsize(os.path.join(ROOT, "management_cockpit_training.pdf")) > 100_000


def test_desensitize_no_real_phone_or_local_paths(deck):
    _, texts, _ = deck
    all_text = "\n".join(texts)
    assert not re.findall(r"(?<!\d)1[3-9]\d{9}(?!\d)", all_text)
    for bad in ("C:\\Users\\", "localhost", "127.0.0.1"):
        assert bad.lower() not in all_text.lower()
