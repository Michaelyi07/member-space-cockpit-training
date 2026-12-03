#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
geometry_gate.py — PPT(.pptx) 交付前「几何结构门禁」(v1, 2026-10-29)
=====================================================================
定位：本机 pptx 质量门禁第三件套。ai_flavor_gate.py 管硬符号（AI味），
quality_gate.py 管结构风格（装饰线/居中/同构），本脚本管「几何正确性」——
形状越界 / 文本溢出 / 占位符重叠 / 标题超长 / 字号未定义。
渲染目检前先跑本脚本，把「肉眼才看得见的溢出」提前到机检层拦下。

方法来源（思想借鉴，实现全部自写）：
- 检查项清单：claude-skill-pptx-cjk (MIT, commit ffb3f4a) docs/06-qa.md 结构 QA
  检查项与 docs/03 的 CJK 文本溢出估算公式（雅黑实测 ~90% 准度）。
- 「先静态后渲染、错误分档给修复建议」机制思想：
  guizang-ppt-skill (AGPL-3.0, commit c91369c) validate-swiss-deck.mjs——
  仅借鉴机制理念，未复制任何代码；本实现基于 OOXML 结构解析。

┌─ 机器判定项（PASS / WARN / FAIL）───────────────────────────────────┐
│ FAIL 形状越界      : 非「满版出血」形状超出页面边界（容差0.05in）     │
│ WARN  文本溢出     : CJK宽度公式估算文本高 > 文本框高130%            │
│ WARN  占位符重叠   : 有字的标题占位符与页脚/页码占位符矩形相交       │
│ WARN  标题超长     : 内容页标题 > 18 个 CJK 字                       │
│ INFO  字号未定义   : run 未显式设 sz（继承渲染不稳定，计数提示）      │
└────────────────────────────────────────────────────────────────────┘
占位符坐标继承：slide 无显式 xfrm 时按 (type, idx) 逐级匹配 slideLayout
→ slideMaster（实测 python-pptx 默认模板 layout 层无坐标，master 层才有，
故继承链必须走满 slide→layout→master 三跳，v1.1 2026-10-29）。
溢出估算适用范围：bodyPr wrap="none"（不折行横扩）或带 autofit 的框跳过
（换行高度公式不适用，实测已交付课件 165% 类告警全部来自 wrap="none"）。
退出码：0=通过(可含WARN/INFO)，1=存在FAIL(禁止交付)，2=用法错
用法：python geometry_gate.py <file.pptx> [...]
"""
import os
import sys
import re
import zipfile
import xml.etree.ElementTree as ET

NS_P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
NS_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
EMU_PER_IN = 914400
EDGE_TOL = 0.05          # 越界容差（英寸）
BLEED_COVER = 0.85       # 覆盖 ≥85% 页面积视为满版出血，豁免越界
TEXT_OVER_RATIO = 1.30   # 估算文本高 / 框高 超过 130% 报 WARN
TITLE_MAX_CJK = 18       # 内容页标题 CJK 字数上限
OVERLAP_TOL = 0.02       # 重叠判定容差（英寸）
DEFAULT_PT = 18.0        # run 未显式设字号时的估算字号
CJK_RE = re.compile(r"[\u4e00-\u9fff]")


def _in(emu):
    return emu / EMU_PER_IN


def _cjk_width_in(text, pt):
    """CJK 字符宽 pt/72 英寸，Latin 宽 0.55*pt/72（公式来源见文件头）。"""
    cjk = sum(1 for c in text if CJK_RE.match(c))
    latin = len(text) - cjk
    return cjk * (pt / 72.0) + latin * (pt * 0.55 / 72.0)


def _est_text_height_in(paras, box_w_in):
    """按段估算文本总高（行高 1.2）。paras: [(text, pt), ...]"""
    total = 0.0
    for text, pt in paras:
        w = _cjk_width_in(text, pt)
        lines = max(1, int(w / max(box_w_in, 0.1)) + (1 if w % max(box_w_in, 0.1) else 0))
        total += lines * (pt * 1.2 / 72.0)
    return total


def _rect_of(sp, W, H):
    """取 shape 的 (l, t, r, b) 英寸矩形；无 xfrm 返回 None。
    sp/pic 的 xfrm 在 p:spPr/a:xfrm；graphicFrame 的在 p:xfrm（p 命名空间）。"""
    xfrm = sp.find(f"{NS_P}spPr/{NS_A}xfrm")
    if xfrm is None:
        xfrm = sp.find(NS_P + "xfrm")
    if xfrm is None:
        return None
    off = xfrm.find(NS_A + "off")
    ext = xfrm.find(NS_A + "ext")
    if off is None or ext is None:
        return None
    l, t = _in(int(off.get("x"))), _in(int(off.get("y")))
    w, h = _in(int(ext.get("cx"))), _in(int(ext.get("cy")))
    return (l, t, l + w, t + h, w * h)


def _ph_key(sp):
    """占位符的 (type, idx) 标识，非占位符返回 None。"""
    ph = sp.find(f"{NS_P}nvSpPr/{NS_P}nvPr/{NS_P}ph")
    if ph is None:
        return None
    return (ph.get("type", "body"), ph.get("idx", ""))


def _layout_inherit_map(layout_root):
    """从 slideLayout XML 建 {(type, idx): (type, rect)} 映射，供 slide 占位符继承坐标。"""
    m = {}
    for sp in layout_root.iter(NS_P + "sp"):
        key = _ph_key(sp)
        rect = _rect_of(sp, 0, 0)
        if key and rect:
            m[key] = rect
    return m


def _effective_rect(sp, W, H, inherit):
    """有效矩形：显式 xfrm 优先；占位符无 xfrm 时按 (type, idx)→type 匹配 layout 继承。
    注：OOXML 继承链为 slide→layout→master，此处只落到 layout 层（master 层占位符极罕见）。"""
    rect = _rect_of(sp, W, H)
    if rect is not None:
        return rect, True
    key = _ph_key(sp)
    if key and inherit:
        for k in (key, (key[0], "")):
            if k in inherit:
                return inherit[k], False
        # type 兜底（idx 不匹配时取同 type 任一）
        for k, v in inherit.items():
            if k[0] == key[0]:
                return v, False
    return None, False


def _shape_text(sp):
    """返回 [(text, pt), ...]（段落级）与全文字符串。"""
    paras, full = [], ""
    tx = sp.find(f"{NS_P}txBody")
    if tx is None:
        return paras, full
    for p in tx.findall(NS_A + "p"):
        segs = []
        for r in p.findall(NS_A + "r"):
            t = r.find(NS_A + "t")
            if t is not None and t.text:
                segs.append(t.text)
                rpr = r.find(NS_A + "rPr")
                pt = int(rpr.get("sz")) / 100.0 if (rpr is not None and rpr.get("sz")) else None
                paras.append((t.text, pt))
        s = "".join(segs)
        full += s
    return paras, full


def _ph_type(sp):
    ph = sp.find(f"{NS_P}nvSpPr/{NS_P}nvPr/{NS_P}ph")
    return ph.get("type", "body") if ph is not None else None


def scan_slide(sname, xml_bytes, W, H, inherit=None):
    findings = []
    try:
        root = ET.fromstring(xml_bytes)
    except ET.ParseError as e:
        return [("FAIL", "XML解析失败", f"{sname}: {e}")]

    shapes, titles, footers = [], [], []
    page_area = W * H
    n_no_sz = 0

    for tag in ("sp", "pic", "graphicFrame"):
        for sp in root.iter(NS_P + tag):
            rect, _explicit = _effective_rect(sp, W, H, inherit)
            _, full = _shape_text(sp) if tag == "sp" else ([], "")
            ph = _ph_type(sp) if tag == "sp" else None
            if rect is not None:
                shapes.append((rect, full, ph, tag))
            if ph in ("title", "ctrTitle") and full.strip():
                titles.append((rect, full, ph))
            if ph in ("ftr", "sldNum", "dt") and full.strip():
                footers.append((rect, full, ph))

    for rect, full, ph, tag in shapes:
        if rect is None:
            continue
        l, t, r, b, area = rect
        bleed = area >= BLEED_COVER * page_area
        over_r = r - W - EDGE_TOL
        over_b = b - H - EDGE_TOL
        over_l = -l - EDGE_TOL
        over_t = -t - EDGE_TOL
        if max(over_r, over_b, over_l, over_t) > 0 and not bleed:
            sides = [s for s, v in (("右", over_r), ("下", over_b), ("左", over_l), ("上", over_t)) if v > 0]
            findings.append(("FAIL", "形状越界",
                f"{sname}: 形状「{full[:16] or tag}」{'/'.join(sides)}边界越出页面 "
                f"(max {max(over_r, over_b, over_l, over_t):.2f}in)；满版出血以外禁止越界"))

    # 文本溢出估算（仅 sp 文本框）
    for sp in root.iter(NS_P + "sp"):
        rect, _explicit = _effective_rect(sp, W, H, inherit)
        if rect is None:
            continue
        paras, full = _shape_text(sp)
        if not full.strip():
            continue
        # wrap="none"（不折行横扩）或带 autofit 的框，换行高度公式不适用，跳过
        body = sp.find(f"{NS_P}txBody/{NS_A}bodyPr")
        if body is not None and (body.get("wrap") == "none"
                                 or body.find(NS_A + "normAutofit") is not None
                                 or body.find(NS_A + "spAutoFit") is not None):
            continue
        box_w = rect[2] - rect[0]
        box_h = rect[3] - rect[1]
        pts = [pt if pt is not None else DEFAULT_PT for _, pt in paras]
        est_h = _est_text_height_in([(txt, pt) for (txt, _), pt in zip(paras, pts)], box_w)
        if est_h > box_h * TEXT_OVER_RATIO:
            findings.append(("WARN", "文本溢出",
                f"{sname}: 文本框「{full[:16]}」估算高 {est_h:.2f}in > 框高 {box_h:.2f}in "
                f"({est_h / box_h * 100:.0f}%)；缩字号/加高框/删行"))
        for _, pt in paras:
            if pt is None:
                n_no_sz += 1

    # 占位符重叠：有字的 title × 页脚/页码/日期
    for tr, ttext, _ in titles:
        for fr, ftext, _ in footers:
            if tr and fr:
                ox = max(0, min(tr[2], fr[2]) - max(tr[0], fr[0]))
                oy = max(0, min(tr[3], fr[3]) - max(tr[1], fr[1]))
                if ox > OVERLAP_TOL and oy > OVERLAP_TOL:
                    findings.append(("WARN", "占位符重叠",
                        f"{sname}: 标题与页脚/页码「{ftext[:12]}」矩形相交 "
                        f"(交集 {ox:.2f}x{oy:.2f}in)"))
        if ttext and len(CJK_RE.findall(ttext)) > TITLE_MAX_CJK:
            findings.append(("WARN", "标题超长",
                f"{sname}: 标题 {len(CJK_RE.findall(ttext))} 字 > {TITLE_MAX_CJK} 字上限「{ttext[:24]}」"))

    if n_no_sz:
        findings.append(("INFO", "字号未定义",
            f"{sname}: {n_no_sz} 个 run 未显式设字号（按 {DEFAULT_PT:.0f}pt 估算；继承渲染不稳定）"))
    return findings


def _layout_path_for(z, slide_name):
    """从 slide rels 解析其 slideLayout 的包内路径；找不到返回 None。"""
    rels_name = f"ppt/slides/_rels/{slide_name.split('/')[-1]}.rels"
    return _target_in_rels(z, rels_name, "/slideLayout")


def _master_path_for(z, layout_path):
    """从 slideLayout rels 解析其 slideMaster 的包内路径；找不到返回 None。"""
    rels_name = f"ppt/slideLayouts/_rels/{layout_path.split('/')[-1]}.rels"
    return _target_in_rels(z, rels_name, "/slideMaster")


def _target_in_rels(z, rels_name, type_suffix):
    if rels_name not in z.namelist():
        return None
    NS_R = "{http://schemas.openxmlformats.org/package/2006/relationships}"
    root = ET.fromstring(z.read(rels_name))
    for rel in root.iter(NS_R + "Relationship"):
        if rel.get("Type", "").endswith(type_suffix):
            target = rel.get("Target", "")
            # rels 位于 <dir>/_rels/<name>.rels，target 相对于 <dir>
            parent = rels_name.split("/_rels/")[0]
            norm = os.path.normpath(os.path.join(parent, target)).replace("\\", "/")
            return norm if norm in z.namelist() else None
    return None


def gate(path):
    findings = []
    with zipfile.ZipFile(path) as z:
        pres = ET.fromstring(z.read("ppt/presentation.xml"))
        sz = pres.find(f"{NS_P}sldSz")
        W, H = _in(int(sz.get("cx"))), _in(int(sz.get("cy")))
        slides = sorted((n for n in z.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)),
                        key=lambda n: int(re.search(r"\d+", n).group()))
        for sname in slides:
            inherit = {}
            lp = _layout_path_for(z, sname)
            if lp:
                try:
                    inherit = _layout_inherit_map(ET.fromstring(z.read(lp)))
                except ET.ParseError:
                    inherit = {}
            # layout 层缺坐标的占位符槽位由 master 层补（python-pptx 默认模板如此）
            mp = _master_path_for(z, lp) if lp else None
            if mp:
                try:
                    master_map = _layout_inherit_map(ET.fromstring(z.read(mp)))
                    for k, v in master_map.items():
                        inherit.setdefault(k, v)
                except ET.ParseError:
                    pass
            findings.extend(scan_slide(sname, z.read(sname), W, H, inherit))
    return findings


def main(argv):
    if not argv:
        print("用法: python geometry_gate.py <file.pptx> [...]")
        return 2
    exit_code = 0
    for path in argv:
        if not os.path.isfile(path):
            print(f"[FAIL] 文件不存在: {path}")
            exit_code = 1
            continue
        print(f"=== {os.path.basename(path)} ===")
        try:
            findings = gate(path)
        except Exception as e:
            print(f"  [FAIL] 解析失败: {e}")
            exit_code = 1
            continue
        for level, kind, msg in findings:
            print(f"  [{level}] {kind}: {msg}")
            if level == "FAIL":
                exit_code = 1
        if not findings:
            print("  几何门禁 PASS：无越界/溢出/重叠/超长。")
    print(f"\ngeometry_gate 退出码: {exit_code} (0=通过, 1=存在FAIL禁交付)")
    return exit_code


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
