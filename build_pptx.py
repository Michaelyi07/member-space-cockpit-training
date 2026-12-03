#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Build the 20-slide management cockpit training deck (16:9).

Speaker notes come from lesson_plan.md (single source of truth): each slide's
note = verbatim talk track + question prompts + common-error responses + time
allocation. Wireframe PNGs under build/render/ are embedded on the pages that
introduce each dashboard tab (rendered from wireframes/*.svg via Edge headless).

Run:  python build_pptx.py
Deps: python-pptx (1.0.2 verified), Pillow (PNG size read)
"""
import json
import os
import re
import sys

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Inches, Pt

for _s in (sys.stdout, sys.stderr):
    _enc = getattr(_s, "encoding", "") or ""
    if _enc.lower().replace("-", "") not in ("utf8", "utf"):
        try:
            _s.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError):
            pass

ROOT = os.path.dirname(os.path.abspath(__file__))
PLAN = os.path.join(ROOT, "lesson_plan.md")
RENDER = os.path.join(ROOT, "build", "render")
OUT = os.path.join(ROOT, "management_cockpit_training.pptx")

NAVY = RGBColor(0x1F, 0x3A, 0x5F)
SLATE = RGBColor(0x26, 0x34, 0x45)
GRAY = RGBColor(0x6B, 0x7A, 0x8C)
ORANGE = RGBColor(0xC8, 0x79, 0x1A)
LIGHT = RGBColor(0xEE, 0xF3, 0xFA)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
RED = RGBColor(0xB0, 0x4A, 0x3A)
GREEN = RGBColor(0x4A, 0x7A, 0x50)
FONT = "Microsoft YaHei"

EMU_W, EMU_H = Inches(13.333), Inches(7.5)


# ---------- lesson_plan.md parsing (notes single source) ----------
def parse_notes(path):
    text = open(path, encoding="utf-8").read()
    pages = {}
    blocks = re.split(r"\n### (P\d{2})\u3000", text)
    # re.split with capture yields: [pre, id, body, id, body, ...]
    for i in range(1, len(blocks) - 1, 2):
        pid, body = blocks[i], blocks[i + 1]
        fields = {}
        for tag in ("讲解词", "提问引导", "常见误区应答", "时间分配"):
            m = re.search(r"\*\*" + tag + r"：\*\*(.*?)(?=\n\*\*|\n---|\Z)", body, re.S)
            if m:
                fields[tag] = m.group(1).strip()
        missing = [t for t in ("讲解词", "提问引导", "常见误区应答", "时间分配") if t not in fields]
        if missing:
            raise SystemExit(f"lesson_plan.md page {pid} missing fields: {missing}")
        note = (
            "【讲解词】\n" + fields["讲解词"]
            + "\n\n【提问引导】" + fields["提问引导"]
            + "\n\n【常见误区应答】" + fields["常见误区应答"]
            + "\n\n【时间分配】" + fields["时间分配"]
        )
        pages[pid] = note
    return pages


# ---------- low-level helpers ----------
def set_text(tf, runs, align=PP_ALIGN.LEFT, space_after=6, line=1.0):
    """runs: list of (text, size, bold, color) tuples, one paragraph each."""
    tf.word_wrap = True
    first = True
    for text, size, bold, color in runs:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.alignment = align
        p.space_after = Pt(space_after)
        try:
            p.line_spacing = line
        except Exception:
            pass
        r = p.add_run()
        r.text = text
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.color.rgb = color
        r.font.name = FONT


def box(slide, x, y, w, h, fill=None, line=None):
    from pptx.enum.shapes import MSO_SHAPE

    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
    sh.adjustments[0] = 0.06
    if fill is None:
        sh.fill.background()
    else:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill
    if line is None:
        sh.line.fill.background()
    else:
        sh.line.color.rgb = line
        sh.line.width = Pt(1.2)
    sh.shadow.inherit = False
    return sh


def title_bar(slide, title, tag):
    bar = slide.shapes.add_shape(
        __import__("pptx").enum.shapes.MSO_SHAPE.RECTANGLE, 0, 0, EMU_W, Inches(0.9)
    )
    bar.fill.solid()
    bar.fill.fore_color.rgb = NAVY
    bar.line.fill.background()
    bar.shadow.inherit = False
    tf = bar.text_frame
    tf.margin_left = Inches(0.5)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    set_text(tf, [(title, 24, True, WHITE)])
    if tag:
        t = slide.shapes.add_textbox(EMU_W - Inches(5.9), Inches(0.22), Inches(5.6), Inches(0.45))
        t.text_frame.word_wrap = False
        set_text(t.text_frame, [(tag, 12, False, RGBColor(0xAF, 0xC2, 0xDA))], align=PP_ALIGN.RIGHT)


def bullets(slide, x, y, w, h, items, size=16, gap=8):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    runs = []
    for it in items:
        if isinstance(it, tuple):
            head, rest = it
            runs.append((head, size, True, NAVY))
            if rest:
                runs.append(("　" + rest, size - 2, False, SLATE))
        else:
            runs.append((it, size, False, SLATE))
    set_text(tf, runs, space_after=gap, line=1.05)
    return tb


def fict_note(slide, extra=""):
    tb = slide.shapes.add_textbox(Inches(0.5), Inches(7.05), Inches(12.3), Inches(0.35))
    set_text(tb.text_frame, [("示例数字均为虚构，仅用于教学演示" + (" · " + extra if extra else ""), 10, False, GRAY)])


def add_pic(slide, png, x, y, width):
    from PIL import Image

    im = Image.open(png)
    w, h = im.size
    return slide.shapes.add_picture(png, x, y, width=width, height=Emu(int(width * h / w)))


def new_slide(prs):
    return prs.slides.add_slide(prs.slide_layouts[6])


# ---------- deck ----------
def build():
    notes = parse_notes(PLAN)
    expected = [f"P{i:02d}" for i in range(1, 21)]
    missing = [p for p in expected if p not in notes]
    if missing:
        raise SystemExit(f"lesson_plan.md missing pages: {missing}")

    prs = Presentation()
    prs.slide_width, prs.slide_height = EMU_W, EMU_H
    IN = Inches

    # P01 cover
    s = new_slide(prs)
    bg = s.shapes.add_shape(__import__("pptx").enum.shapes.MSO_SHAPE.RECTANGLE, 0, 0, EMU_W, EMU_H)
    bg.fill.solid(); bg.fill.fore_color.rgb = NAVY; bg.line.fill.background(); bg.shadow.inherit = False
    tb = s.shapes.add_textbox(IN(1.0), IN(2.2), IN(11.3), IN(2.6))
    set_text(tb.text_frame, [
        ("管理驾驶舱指标口径与只读问数", 40, True, WHITE),
        ("管理层培训课件 · 授课约 60 分钟 · 20 页", 18, False, RGBColor(0xAF, 0xC2, 0xDA)),
        ("会员空间平台 · 分岗培训材料", 16, False, RGBColor(0xAF, 0xC2, 0xDA)),
    ], space_after=14)
    tb2 = s.shapes.add_textbox(IN(1.0), IN(6.3), IN(11.3), IN(0.8))
    set_text(tb2.text_frame, [
        ("本课件所有示例数字均为虚构，界面为线框示意图，不出现任何客户名称与真实数据", 13, False, RGBColor(0xE8, 0xB0, 0x4B)),
    ])

    # P02 goals & map
    s = new_slide(prs)
    title_bar(s, "课程目标与七章地图", "开场")
    bullets(s, IN(0.6), IN(1.2), IN(12.1), IN(2.6), [
        ("目标一 · 会读：", "经营看板、商机漏斗、风险、审批四个页签，每个页签都知道看什么"),
        ("目标二 · 会问：", "7 个核心指标都能说出分子、分母与统计周期"),
        ("目标三 · 会用 AI：", "知道员工 AI 助手能替你做什么、不能替你做什么"),
    ], size=17, gap=8)
    box(s, IN(0.6), IN(4.05), IN(12.1), IN(2.75), fill=LIGHT, line=RGBColor(0xD6, 0xDF, 0xEA))
    tb = s.shapes.add_textbox(IN(0.9), IN(4.25), IN(11.6), IN(2.45))
    set_text(tb.text_frame, [
        ("① 驾驶舱的数据来源与更新频率　　② 每个指标的口径（分子、分母、统计周期）", 15, False, SLATE),
        ("③ 商机漏斗读法与异常信号　　④ 风险页（本会所与集团两种范围）　　⑤ 审批", 15, False, SLATE),
        ("⑥ 用员工 AI 助手问数：只读、不能触发写入，回答附指标口径与数据时间，AI 不计算金额，问数结果引用到对外材料前须进复核队列，不得直接对外发送", 15, False, SLATE),
        ("⑦ Agent 质量月报读法（采纳率、复核退回率、转人工率、差错数）", 15, False, SLATE),
    ], space_after=12, line=1.15)
    fict_note(s)

    # P03 data sources
    s = new_slide(prs)
    title_bar(s, "驾驶舱的数据从哪里来", "第一章 · 驾驶舱的数据来源与更新频率")
    bullets(s, IN(0.6), IN(1.2), IN(12.1), IN(5.4), [
        ("驾驶舱不自产数据。", "它读后端业务库：会员数据中台与 CRM、商机流转、活动、审批流、风险规则"),
        ("源头是录入质量。", "一线业务员与运营同事录入，驾驶舱忠实反映业务库，源头录错它就错"),
        ("统一口径计算层。", "指标口径一旦定义，各页签取同一个数；对不上即异常，第三章讲怎么发现"),
        ("数据修正走流程。", "发现异常走数据修正流程（审批），驾驶舱下次刷新后恢复正常"),
    ], size=17, gap=14)
    fict_note(s)

    # P04 refresh & timestamp
    s = new_slide(prs)
    title_bar(s, "更新频率与数据时间：先看时间再看数", "第一章 · 驾驶舱的数据来源与更新频率")
    bullets(s, IN(0.6), IN(1.2), IN(12.1), IN(5.4), [
        ("核心指标 T+1。", "今天上午看到的，截至昨天营业结束"),
        ("审批待办准实时。", "审批要人处理，不能等隔天"),
        ("强制动作：看数先看时间戳。", "每个页签右上角有「数据截至」时间戳"),
        ("跨月对比等封账。", "月中做环比，数字随刷新变化，拿去汇报会被追问"),
    ], size=17, gap=14)
    fict_note(s, "「数据截至：2026-10-31 营业结束（T+1）」为虚构示例")

    # P05 metric definition table
    s = new_slide(prs)
    title_bar(s, "七个核心指标口径总表", "第二章 · 每个指标的口径（分子、分母、统计周期）")
    rows = [
        ("指标", "分子", "分母", "统计周期"),
        ("在籍会员企业数", "统计期末状态为「在籍」的会员企业数", "—（存量指标，无分母）", "期末快照（自然月）"),
        ("出租率", "期内处于出租状态的可出租空间单元数", "期内可供出租的空间单元总数", "自然月"),
        ("续约率", "本期到期且已续约的会员企业数", "本期到期的会员企业数", "自然月（可按季合并）"),
        ("活动场次与到场率", "活动场次（计数指标，无分母）：期内已完场活动数；到场率分子＝实际签到人次", "到场率分母＝报名成功人次（活动场次为计数指标，无分母）", "自然月"),
        ("新增商机数", "期内新录入并进入流转的商机数", "—（流量指标，无分母）", "自然月"),
        ("商机转化率", "本期签约成交的商机数", "本期进入流转的商机数", "自然月"),
        ("新人独立上岗天数", "新人入职到首次独立完成标准接待的天数", "—（单值指标）", "按入职批次逐月统计"),
    ]
    gt = s.shapes.add_table(len(rows), 4, IN(0.5), IN(1.15), IN(12.3), IN(5.3)).table
    gt.columns[0].width = IN(2.3); gt.columns[1].width = IN(4.4)
    gt.columns[2].width = IN(3.4); gt.columns[3].width = IN(2.2)
    for ri, row in enumerate(rows):
        for ci, val in enumerate(row):
            c = gt.cell(ri, ci)
            c.text = ""
            tf = c.text_frame
            tf.word_wrap = True
            set_text(tf, [(val, 12, ri == 0, NAVY if ri == 0 else SLATE)], space_after=0, line=1.0)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            c.margin_top = c.margin_bottom = Emu(18000)
            if ri == 0:
                c.fill.solid(); c.fill.fore_color.rgb = NAVY
                for p_ in tf.paragraphs:
                    for r_ in p_.runs:
                        r_.font.color.rgb = WHITE
            elif ri % 2 == 0:
                c.fill.solid(); c.fill.fore_color.rgb = LIGHT
    tb = s.shapes.add_textbox(IN(0.5), IN(6.6), IN(12.3), IN(0.5))
    set_text(tb.text_frame, [("零分母规则：分母为零时显示「—」，不显示 0%——「—」＝没有可计算的基数，不是零", 13, True, ORANGE)])
    fict_note(s)

    # P06 metrics deep 1
    s = new_slide(prs)
    title_bar(s, "口径深读①：在籍会员企业数、出租率", "第二章 · 每个指标的口径")
    box(s, IN(0.6), IN(1.2), IN(5.9), IN(4.6), fill=WHITE, line=RGBColor(0x4A, 0x6F, 0xA5))
    bullets(s, IN(0.9), IN(1.4), IN(5.4), IN(4.3), [
        ("在籍会员企业数", ""),
        ("分子：", "统计期末状态为「在籍」的会员企业数（期末快照，自然月）"),
        ("关键词：", "「期末」「在籍」——月中退出又恢复看期末时点"),
        ("净口径 vs 毛口径：", "本月末 108 家、上月末 105 家（均虚构）＝净增 3；新签 6、退出 3＝毛签 6"),
    ], size=14, gap=8)
    box(s, IN(6.8), IN(1.2), IN(5.9), IN(4.6), fill=WHITE, line=RGBColor(0x4A, 0x6F, 0xA5))
    bullets(s, IN(7.1), IN(1.4), IN(5.4), IN(4.3), [
        ("出租率", ""),
        ("分子：", "期内处于出租状态的可出租空间单元数"),
        ("分母：", "期内可供出租的空间单元总数（装修、征用不在分母）"),
        ("读数提醒：", "分母收缩也会推高出租率——上升不一定等于业务变好，看绝对数印证"),
    ], size=14, gap=8)
    fict_note(s)

    # P07 metrics deep 2
    s = new_slide(prs)
    title_bar(s, "口径深读②：续约率、活动场次与到场率", "第二章 · 每个指标的口径")
    box(s, IN(0.6), IN(1.2), IN(5.9), IN(4.6), fill=WHITE, line=RGBColor(0x4A, 0x6F, 0xA5))
    bullets(s, IN(0.9), IN(1.4), IN(5.4), IN(4.3), [
        ("续约率（驾驶舱原文公式）", ""),
        ("续约率 ＝ 本期到期且已续约的会员企业数 ÷ 本期到期的会员企业数", ""),
        ("分母只有「本期到期」这一批：", "到期 20 家、续 15 家＝75%（虚构），与总盘子无关"),
        ("两个规矩：", "小分母月份看滚动三个月；续约以审批通过为准，口头承诺不算"),
    ], size=14, gap=8)
    box(s, IN(6.8), IN(1.2), IN(5.9), IN(4.6), fill=WHITE, line=RGBColor(0x4A, 0x6F, 0xA5))
    bullets(s, IN(7.1), IN(1.4), IN(5.4), IN(4.3), [
        ("活动场次与到场率", ""),
        ("场次分子：", "期内已完场活动数（报名后取消的不算）"),
        ("到场率 ＝ 实际签到人次 ÷ 报名成功人次", ""),
        ("两个细节：", "取消报名的名额从分母剔除；多环节多次签到按人次计、不按人数去重"),
    ], size=14, gap=8)
    fict_note(s)

    # P08 metrics deep 3
    s = new_slide(prs)
    title_bar(s, "口径深读③：新增商机数、商机转化率、新人独立上岗天数", "第二章 · 每个指标的口径")
    bullets(s, IN(0.6), IN(1.2), IN(12.1), IN(5.4), [
        ("新增商机数：", "期内新录入并进入流转的商机数——随手记的意向线索未进入流转，不计入"),
        ("商机转化率 ＝ 本期签约成交的商机数 ÷ 本期进入流转的商机数。", "当期对当期；虚构示例：进入流转 47 条、签约 31 条＝66%"),
        ("盲区提示：", "该口径不反映商机在途时长——某月转化率高，可能是上月商机本月集中签约"),
        ("新人独立上岗天数：", "入职到首次独立完成标准接待的天数，按批次统计；下降＝流程与知识库更顺，上升先查个体还是批次"),
    ], size=17, gap=14)
    fict_note(s)

    # P09 funnel
    s = new_slide(prs)
    title_bar(s, "商机漏斗读法：一层一层看流失", "第三章 · 商机漏斗读法与异常信号")
    add_pic(s, os.path.join(RENDER, "cockpit_funnel.png"), IN(0.55), IN(1.25), IN(8.3))
    bullets(s, IN(9.1), IN(1.5), IN(3.7), IN(5.2), [
        ("先找最陡一层", "管理动作先投到那一层"),
        ("看层间节奏", "大量商机两周未推进＝跟进资源问题"),
        ("同源核对", "进入流转 47 条＝新增商机数；签约 31÷47＝转化率 66%（虚构）"),
    ], size=14, gap=10)
    fict_note(s, "线框示意图")

    # P10 funnel anomalies
    s = new_slide(prs)
    title_bar(s, "漏斗异常信号与提问清单", "第三章 · 商机漏斗读法与异常信号")
    bullets(s, IN(0.6), IN(1.2), IN(12.1), IN(5.0), [
        ("信号一 ·", "某层转化率单周跌幅超过 10 个百分点（对比前四周均值）——先核时间戳，再核大额单笔，最后才定流程"),
        ("信号二 ·", "进入流转层激增但方案洽谈层不动——警惕为冲新增商机数把低质线索推入流转（口径：进入流转即计数）"),
        ("信号三 ·", "签约数与经营看板商机转化率对不上——同源不一致＝系统级异常，反馈平台运营，不要手工圆数"),
        ("信号四 ·", "某层商机平均停留时间持续拉长——资源瓶颈，查该层负责人排期"),
        ("处置原则：", "异常先核时间戳与口径 → 再核单笔大额 → 最后才定流程问题（顺序反了会把数据问题当人的问题）"),
    ], size=16, gap=12)
    fict_note(s)

    # P11 risk scope
    s = new_slide(prs)
    title_bar(s, "风险页：本会所与集团两种范围", "第四章 · 风险页（本会所与集团两种范围）")
    add_pic(s, os.path.join(RENDER, "cockpit_risk.png"), IN(0.55), IN(1.25), IN(8.3))
    bullets(s, IN(9.1), IN(1.5), IN(3.7), IN(5.2), [
        ("三个固定动作", "① 确认当前范围（本会所/集团）② 红色逐条过、黄色看趋势 ③ 看处置状态"),
        ("集团视图按类别聚合", "本会所是逐条清单——两种视图粒度不同"),
        ("先核实再点名", "集团小计高≠某会所问题，切回本会所逐条核实"),
    ], size=14, gap=10)
    fict_note(s, "线框示意图")

    # P12 risk misread
    s = new_slide(prs)
    title_bar(s, "范围切换的三种误读场景", "第四章 · 风险页（本会所与集团两种范围）")
    bullets(s, IN(0.6), IN(1.2), IN(12.1), IN(5.0), [
        ("场景一 · 范围没切。", "在集团范围看出租率下滑就质问本会所团队——防范：会前主持人先报当前范围"),
        ("场景二 · 口径混读。", "本会所逐条清单 vs 集团类别小计，粒度不同——对不上不是系统出错"),
        ("场景三 · 时间窗错位。", "集团默认季度窗、本会所默认自然月——切范围时同步核对统计窗"),
        ("口诀：", "对数之前，先对「范围、粒度、时间窗」三件套"),
    ], size=16, gap=12)
    fict_note(s, "示例数字均为虚构")

    # P13 approval
    s = new_slide(prs)
    title_bar(s, "审批页读法：待我审、已审、超时", "第五章 · 审批")
    add_pic(s, os.path.join(RENDER, "cockpit_approval.png"), IN(0.55), IN(1.25), IN(8.3))
    bullets(s, IN(9.1), IN(1.5), IN(3.7), IN(5.2), [
        ("每天看两个数", "待我审数量、超时数量"),
        ("节奏建议", "每天上下午各清一次待审；超时率每周看趋势"),
        ("超时＝管理信号", "审批链路上有人在等我们"),
    ], size=14, gap=10)
    fict_note(s, "线框示意图")

    # P14 approval linkage
    s = new_slide(prs)
    title_bar(s, "审批与口径的联动：审批通过才算数", "第五章 · 审批")
    bullets(s, IN(0.6), IN(1.2), IN(12.1), IN(5.0), [
        ("续约：", "以续约审批通过为计数时点——口头承诺续约，不进续约率分子"),
        ("商机签约：", "以合同审批完成为准"),
        ("数据修正：", "修正审批通过后，下一次数据刷新才体现在驾驶舱"),
        ("反向联动：", "审批驳回的动作从头到尾不进任何指标；某类审批通过率异常低＝前置标准没对齐，修流程补培训，不让审批人放水"),
    ], size=17, gap=14)
    fict_note(s)

    # P15 AI read-only boundary
    s = new_slide(prs)
    title_bar(s, "用员工 AI 助手问数：只读边界", "第六章 · 用员工 AI 助手问数")
    add_pic(s, os.path.join(RENDER, "cockpit_business.png"), IN(0.55), IN(1.25), IN(8.3))
    bullets(s, IN(9.1), IN(1.3), IN(3.7), IN(5.5), [
        ("四条硬边界", ""),
        ("① 只读", "不能触发写入，不能代点审批"),
        ("② AI 不计算金额", "金额只从业务库原样引用"),
        ("③ 回答附口径与数据时间", "缺两样不采信"),
        ("④ 对外引用先进复核队列", "不得直接对外发送"),
    ], size=14, gap=9)
    fict_note(s, "线框示意图 · 助手位于驾驶舱右下角")

    # P16 answer anatomy
    s = new_slide(prs)
    title_bar(s, "回答长什么样：附口径与数据时间", "第六章 · 用员工 AI 助手问数")
    box(s, IN(0.6), IN(1.2), IN(12.1), IN(3.3), fill=LIGHT, line=RGBColor(0xD6, 0xDF, 0xEA))
    tb = s.shapes.add_textbox(IN(0.9), IN(1.4), IN(11.6), IN(3.0))
    set_text(tb.text_frame, [
        ("问：「10 月本会所续约率是多少？」", 15, True, NAVY),
        ("第一段 · 数字：「10 月本会所续约率为 76%（虚构示例）」", 14, False, SLATE),
        ("第二段 · 口径：「口径：本期到期且已续约的会员企业数 ÷ 本期到期的会员企业数；10 月本会所到期 25 家，续约 19 家」", 14, False, SLATE),
        ("第三段 · 数据时间：「数据截至 10 月 31 日营业结束」", 14, False, SLATE),
        ("三段不齐的回答不能采信。问数时把范围说全（本会所/集团、时间段），口径与预期不一致时以回答附口径为准。", 13, True, ORANGE),
    ], space_after=8, line=1.1)
    bullets(s, IN(0.6), IN(4.8), IN(12.1), IN(1.8), [
        ("现场演练：", "一位同事口述问数问题，全班检查能否让 AI 附出完整三段"),
    ], size=15, gap=6)
    fict_note(s)

    # P17 review queue
    s = new_slide(prs)
    title_bar(s, "复核队列：引用到对外材料前的一道闸", "第六章 · 用员工 AI 助手问数")
    bullets(s, IN(0.6), IN(1.2), IN(12.1), IN(4.6), [
        ("规矩原文：", "问数结果引用到对外材料前须进复核队列，不得直接对外发送"),
        ("流程：", "AI 回答点「提交复核」→ 连同口径与数据时间进复核队列 → 复核人核对三要素 → 通过后生成带复核记录的引用版本 → 才能进对外材料"),
        ("复核人核三件事：", "① 数字与驾驶舱同口径数据一致 ② 口径描述完整 ③ 数据时间未过期"),
        ("执行要求：", "团队对外材料凡引用 AI 问数数字，一律走复核队列；直接外发的按流程退回重走"),
        ("把快留给内部，把准留给外部。", "复核只针对对外引用，内部讨论不受限"),
    ], size=16, gap=12)
    fict_note(s)

    # P18 agent quality report
    s = new_slide(prs)
    title_bar(s, "Agent 质量月报：四个数怎么读", "第七章 · Agent 质量月报读法")
    add_pic(s, os.path.join(RENDER, "agent_quality_report.png"), IN(0.55), IN(1.25), IN(8.3))
    bullets(s, IN(9.1), IN(1.5), IN(3.7), IN(5.2), [
        ("四数联动读", "单看一个会误判"),
        ("采纳率高＋复核退回率高", "顺口但不严谨，修口径引用"),
        ("采纳率低＋转人工率不高", "用户在硬扛，培训或修能力"),
        ("差错数是底线指标", "任何一月上升，先看差错分类"),
    ], size=14, gap=10)
    fict_note(s, "线框示意图")

    # P19 report to action
    s = new_slide(prs)
    title_bar(s, "从月报到管理动作", "第七章 · Agent 质量月报读法")
    bullets(s, IN(0.6), IN(1.2), IN(12.1), IN(5.0), [
        ("采纳率连续两月下滑：", "先查是否新功能上线导致问题变难，安排使用培训，不直接降级 AI"),
        ("复核退回率偏高：", "抽查退回原因；多数是口径描述缺失 → 反馈平台把口径字段设为必答"),
        ("转人工率集中在某类问题：", "该类问题的数据或口径有缺口 → 推动补口径定义"),
        ("差错数非零：", "逐条看登记：数据源错误走数据修正流程，AI 引用错误反馈 AI 侧修复"),
        ("节奏：", "每月固定一天，十分钟过月报、落动作，下月核对改善"),
    ], size=16, gap=12)
    fict_note(s)

    # P20 summary
    s = new_slide(prs)
    title_bar(s, "总结与行动项", "总结")
    bullets(s, IN(0.6), IN(1.2), IN(12.1), IN(3.4), [
        ("第一句 · 看数先看时间戳：", "任何数字都要能说出分子、分母、统计周期（口径表见第五页）"),
        ("第二句 · 读盘纪律：", "漏斗找最陡的一层；风险页先切范围再看数；审批通过才算数"),
        ("第三句 · AI 四条边界：", "只读；AI 不计算金额；回答必附口径与数据时间；引用对外先过复核队列。月报每月一看、四数联动"),
    ], size=17, gap=12)
    box(s, IN(0.6), IN(4.7), IN(12.1), IN(2.15), fill=LIGHT, line=RGBColor(0xD6, 0xDF, 0xEA))
    bullets(s, IN(0.9), IN(4.9), IN(11.6), IN(1.7), [
        ("行动项 ①", "本周内把团队月度例会加上「驾驶舱十分钟」环节"),
        ("行动项 ②", "指定各团队对外引用复核人，报平台运营备案"),
        ("行动项 ③", "把口径表转发团队群，下月复盘抽查口径掌握情况"),
    ], size=14, gap=6)
    fict_note(s)

    # clean template metadata (python-pptx ships python-docx author defaults)
    cp = prs.core_properties
    cp.author = ""
    cp.last_modified_by = ""
    cp.title = "管理驾驶舱指标口径与只读问数 · 管理层培训课件"
    cp.subject = ""
    cp.comments = ""
    cp.revision = 1
    from datetime import datetime, timezone
    cp.created = datetime.now(timezone.utc).replace(microsecond=0)
    cp.modified = cp.created

    # embed notes (order = slide order P01..P20)
    for idx, slide in enumerate(prs.slides, start=1):
        pid = f"P{idx:02d}"
        slide.notes_slide.notes_text_frame.text = notes[pid]

    prs.save(OUT)
    # also dump notes json (page_id -> note) for verification
    json.dump(notes, open(os.path.join(ROOT, "notes_per_page.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print(f"OK: {OUT} slides={len(prs.slides.__iter__.__self__._sldIdLst)}")
    print(f"notes pages: {len(notes)} -> notes_per_page.json")


if __name__ == "__main__":
    build()
