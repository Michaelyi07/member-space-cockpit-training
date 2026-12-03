#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ai_flavor_gate.py — PPT(.pptx) 交付前 AI味机检硬门禁（v1，2026-10-19）
正源：《方法论-对外报告红线》+《方法论-任务类型与正源路由表_20261019》§二
E173(10/19) 修复物：左侧竖线此前仅靠 MEMORY 一行禁令+目视，无机器闸门。

检测项（XML 级，stdin/参数传 .pptx 路径）：
  FAIL 1 竖线嫌疑：纯色窄高竖条（宽<4%页宽、高>15%页高、宽高比<0.35）
  FAIL 2 emoji 入版式：文本 run 含 emoji 字符
  WARN 3 疑似底纹/蒙版：半透明(α<60%)形状面积>25%页面积 → 提示目检确认
  WARN 4 大面积不透明纯色块（面积>55%页面积、非全页背景）→ 提示目检

用法：
  python ai_flavor_gate.py <file.pptx> [more.pptx ...]
退出码：0=PASS（可含 WARN），1=FAIL（禁止交付），2=脚本自身异常（fail-open 语义见 SKILL.md）
局限：v1 只机检 .pptx XML；Ardot 画布/图片交付仍必须逐页目检对照路由表 §二
      （检测器报 0 ≠ 真没有，铁律 9）。
"""
import sys, os, re, zipfile, xml.etree.ElementTree as ET

NS_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
NS_P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
DEFAULT_SLIDE_W = 12192000  # EMU, 16:9 兜底（读不到 presentation.xml 时）
DEFAULT_SLIDE_H = 6858000

EMOJI_RE = re.compile(
    "[\U0001F300-\U0001FAFF\U00002700-\U000027BF\U0001F000-\U0001F02F"
    "\U00002600-\U000026FF\U0001F900-\U0001F9FF\U00002B00-\U00002BFF"
    "\U0001F1E6-\U0001F1FF\uFE0F\u2764\u2705\u274C\u2B50]"
)


def _get_alpha(solid_fill_el):
    """solidFill 内 srgbClr/schemeClr 的 alpha 百分比（0-100），无 alpha 视为 100。"""
    if solid_fill_el is None:
        return 100.0
    for clr in solid_fill_el.iter():
        if clr.tag in (NS_A + "srgbClr", NS_A + "schemeClr", NS_A + "sysClr"):
            for child in clr:
                if child.tag == NS_A + "alpha":
                    try:
                        return float(child.get("val", "100000")) / 1000.0
                    except ValueError:
                        return 100.0
    return 100.0


def _first_child(el, path):
    found = el.find(path)
    return found


def check_slide_xml(slide_name, xml_bytes, slide_w, slide_h):
    findings = []
    root = ET.fromstring(xml_bytes)
    for sp in root.iter(NS_P + "sp"):
        sp_pr = sp.find(NS_P + "spPr")
        if sp_pr is None:
            sp_pr = sp.find(NS_A + "spPr")
        if sp_pr is None:
            continue
        xfrm = sp_pr.find(NS_A + "xfrm")
        if xfrm is None:
            continue
        off = xfrm.find(NS_A + "off")
        ext = xfrm.find(NS_A + "ext")
        if ext is None:
            continue
        try:
            cx, cy = float(ext.get("cx", "0")), float(ext.get("cy", "0"))
            ox = float(off.get("x", "0")) if off is not None else 0.0
        except ValueError:
            continue
        if cx <= 0 or cy <= 0:
            continue
        fill = sp_pr.find(NS_A + "solidFill")
        alpha = _get_alpha(fill)
        area_ratio = (cx * cy) / float(slide_w * slide_h)

        # FAIL 1: 竖线嫌疑（有无填充都报形状，纯色最典型）
        if cx < slide_w * 0.04 and cy > slide_h * 0.15 and (cx / cy) < 0.35:
            findings.append(("FAIL", "竖线嫌疑",
                             f"{slide_name}: 窄高竖条 {int(cx)}x{int(cy)}EMU "
                             f"@x={int(ox)}, α={alpha:.0f}%"))
        # WARN 3: 半透明大面积覆盖
        if alpha < 60.0 and area_ratio > 0.25:
            findings.append(("WARN", "疑似底纹/蒙版",
                             f"{slide_name}: 半透明形状占页面积 {area_ratio*100:.0f}%, "
                             f"α={alpha:.0f}% → 目检确认是否正中文字底纹"))
        # WARN 4: 大面积不透明纯色块（非全页背景）
        if fill is not None and alpha >= 95.0 and 0.55 < area_ratio < 0.97:
            findings.append(("WARN", "大面积色块",
                             f"{slide_name}: 不透明色块占 {area_ratio*100:.0f}% → "
                             f"目检确认是否块状衬底"))

    # FAIL 2: emoji
    for t in root.iter(NS_A + "t"):
        if t.text and EMOJI_RE.search(t.text):
            hit = EMOJI_RE.search(t.text).group(0)
            findings.append(("FAIL", "emoji 入版式",
                             f"{slide_name}: 文本含 emoji「{hit!r}」于片段「{t.text[:30]}」"))
    return findings


def check_pptx(path):
    findings = []
    with zipfile.ZipFile(path) as z:
        # 页面尺寸
        sw, sh = DEFAULT_SLIDE_W, DEFAULT_SLIDE_H
        try:
            proot = ET.fromstring(z.read("ppt/presentation.xml"))
            sz = proot.find(NS_P + "sldSz")
            if sz is not None:
                sw, sh = float(sz.get("cx", DEFAULT_SLIDE_W)), float(sz.get("cy", DEFAULT_SLIDE_H))
        except (KeyError, ET.ParseError):
            pass
        slides = sorted(n for n in z.namelist()
                        if re.fullmatch(r"ppt/slides/slide\d+\.xml", n))
        if not slides:
            return [("FAIL", "结构异常", f"{path}: 未找到 slide XML（可能不是有效 pptx）")]
        for sname in slides:
            try:
                findings += check_slide_xml(sname, z.read(sname), sw, sh)
            except ET.ParseError as e:
                findings.append(("FAIL", "XML 解析失败", f"{sname}: {e}"))
    return findings


def main(argv):
    if len(argv) < 2:
        print("usage: ai_flavor_gate.py <file.pptx> [...]")
        return 2
    all_findings = []
    for p in argv[1:]:
        if not os.path.isfile(p):
            all_findings.append(("FAIL", "文件不存在", p))
            continue
        try:
            all_findings += check_pptx(p)
        except zipfile.BadZipFile:
            all_findings.append(("FAIL", "非有效 pptx", p))
        except Exception as e:  # fail-open 语义：脚本异常=放行+报错，不阻塞交付
            all_findings.append(("WARN", "脚本异常(放行)", f"{p}: {e!r}"))
    fails = [f for f in all_findings if f[0] == "FAIL"]
    warns = [f for f in all_findings if f[0] == "WARN"]
    print(f"== ai_flavor_gate == FAIL={len(fails)} WARN={len(warns)}")
    for lvl, tag, msg in all_findings:
        print(f"[{lvl}] {tag}: {msg}")
    print("RESULT:", "FAIL-禁止交付" if fails else "PASS（WARN 项须目检确认）")
    return 1 if fails else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
