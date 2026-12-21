"""OOXML builder for S2-BRAND-014:
- Configures 16:9 slide size (13.333" x 7.5")
- Injects 12 Theme Color Slots & Chinese/English Theme Fonts into ppt/theme/theme1.xml
- Builds exactly 16 named SlideLayouts with true <p:ph> placeholders and schemeClr decorations
- Converts .pptx into standard .potx template package
"""

from __future__ import annotations

import copy
import io
import json
import uuid
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from lxml import etree
from pptx import Presentation
from pptx.util import Inches

ROOT = Path(__file__).resolve().parent.parent

NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"

NSMAP = {"a": NS_A, "r": NS_R, "p": NS_P}

SLIDE_W_EMU = int(Inches(13.333))  # 12192000
SLIDE_H_EMU = int(Inches(7.5))     # 6858000

REL_TYPE_SLIDE_LAYOUT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
REL_TYPE_SLIDE_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"
CT_SLIDE_LAYOUT = "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"
CT_PPTX_MAIN = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
CT_POTX_MAIN = "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"


def _in(val: float) -> int:
    return int(Inches(val))


def _q(ns: str, tag: str) -> str:
    return f"{{{ns}}}{tag}"


@dataclass(frozen=True)
class PhSpec:
    idx: int
    ph_type: str  # ctrTitle | title | subTitle | body | obj | pic | chart | tbl | ftr | sldNum
    name: str
    x: float
    y: float
    w: float
    h: float
    prompt: str
    font_pt: int = 16
    bold: bool = False
    color_scheme: str = "dk1"
    align: str = "l"  # l | ctr | r
    anchor: str = "t"  # t | ctr | b
    major_font: bool = False
    show_bullets: bool = False


@dataclass(frozen=True)
class DecoSpec:
    x: float
    y: float
    w: float
    h: float
    fill_scheme: str | None = None
    fill_alpha: int | None = None  # 0..100000
    line_scheme: str | None = None
    line_pt: float = 1.0
    shape_type: str = "rect"  # rect | roundRect | ellipse | rightArrow
    text: str = ""
    font_pt: int = 12
    bold: bool = False
    text_scheme: str = "lt1"


def _make_theme_xml(palette: dict[str, Any]) -> bytes:
    colors = palette["theme_colors_12"]
    fonts = palette["fonts"]
    slot_order = [
        "dk1", "lt1", "dk2", "lt2",
        "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
        "hlink", "folHlink",
    ]
    theme = etree.Element(_q(NS_A, "theme"), nsmap={"a": NS_A}, name=palette["theme_name"])
    te = etree.SubElement(theme, _q(NS_A, "themeElements"))

    clr = etree.SubElement(te, _q(NS_A, "clrScheme"), name=palette["theme_name"])
    for slot in slot_order:
        el = etree.SubElement(clr, _q(NS_A, slot))
        etree.SubElement(el, _q(NS_A, "srgbClr"), val=colors[slot]["hex"].upper())

    fnt = etree.SubElement(te, _q(NS_A, "fontScheme"), name="会员空间平台字体规范")
    for role, lat, ea in (
        ("majorFont", fonts["major_latin"], fonts["major_ea"]),
        ("minorFont", fonts["minor_latin"], fonts["minor_ea"]),
    ):
        node = etree.SubElement(fnt, _q(NS_A, role))
        etree.SubElement(node, _q(NS_A, "latin"), typeface=lat)
        etree.SubElement(node, _q(NS_A, "ea"), typeface=ea)
        etree.SubElement(node, _q(NS_A, "cs"), typeface=lat)
        etree.SubElement(node, _q(NS_A, "font"), script="Hans", typeface=ea)

    fmt = etree.SubElement(te, _q(NS_A, "fmtScheme"), name="Office")
    fill_lst = etree.SubElement(fmt, _q(NS_A, "fillStyleLst"))
    for idx in range(3):
        sf = etree.SubElement(fill_lst, _q(NS_A, "solidFill"))
        sc = etree.SubElement(sf, _q(NS_A, "schemeClr"), val="phClr")
        if idx == 1:
            etree.SubElement(sc, _q(NS_A, "tint"), val="95000")
        elif idx == 2:
            etree.SubElement(sc, _q(NS_A, "shade"), val="90000")

    ln_lst = etree.SubElement(fmt, _q(NS_A, "lnStyleLst"))
    for w_emu in (6350, 12700, 19050):
        ln = etree.SubElement(ln_lst, _q(NS_A, "ln"), w=str(w_emu), cap="flat", cmpd="sng", algn="ctr")
        sf = etree.SubElement(ln, _q(NS_A, "solidFill"))
        etree.SubElement(sf, _q(NS_A, "schemeClr"), val="phClr")
        etree.SubElement(ln, _q(NS_A, "prstDash"), val="solid")

    eff_lst = etree.SubElement(fmt, _q(NS_A, "effectStyleLst"))
    for _ in range(3):
        es = etree.SubElement(eff_lst, _q(NS_A, "effectStyle"))
        etree.SubElement(es, _q(NS_A, "effectLst"))

    bg_lst = etree.SubElement(fmt, _q(NS_A, "bgFillStyleLst"))
    for val in ("100000", "95000", "90000"):
        sf = etree.SubElement(bg_lst, _q(NS_A, "solidFill"))
        sc = etree.SubElement(sf, _q(NS_A, "schemeClr"), val="phClr")
        if val != "100000":
            etree.SubElement(sc, _q(NS_A, "tint"), val=val)

    etree.SubElement(theme, _q(NS_A, "objectDefaults"))
    etree.SubElement(theme, _q(NS_A, "extraClrSchemeLst"))
    return etree.tostring(theme, xml_declaration=True, encoding="UTF-8", standalone=True)


def _add_rpr(
    parent: etree._Element,
    spec: PhSpec | DecoSpec,
    *,
    is_placeholder: bool,
    tag_name: str = "rPr",
) -> etree._Element:
    font_ref = "+mj-lt" if (isinstance(spec, PhSpec) and spec.major_font) else "+mn-lt"
    ea_ref = "+mj-ea" if (isinstance(spec, PhSpec) and spec.major_font) else "+mn-ea"
    attrs = {"lang": "zh-CN", "altLang": "en-US", "sz": str(spec.font_pt * 100), "dirty": "0"}
    if spec.bold:
        attrs["b"] = "1"
    rpr = etree.SubElement(parent, _q(NS_A, tag_name), **attrs)
    sf = etree.SubElement(rpr, _q(NS_A, "solidFill"))
    scheme = spec.color_scheme if isinstance(spec, PhSpec) else spec.text_scheme
    etree.SubElement(sf, _q(NS_A, "schemeClr"), val=scheme)
    if is_placeholder:
        etree.SubElement(rpr, _q(NS_A, "latin"), typeface=font_ref)
        etree.SubElement(rpr, _q(NS_A, "ea"), typeface=ea_ref)
    else:
        etree.SubElement(rpr, _q(NS_A, "latin"), typeface="Inter")
        etree.SubElement(rpr, _q(NS_A, "ea"), typeface="PingFang SC")
    return rpr


def _build_deco_sp(shape_id: int, spec: DecoSpec) -> etree._Element:
    sp = etree.Element(_q(NS_P, "sp"))
    nv = etree.SubElement(sp, _q(NS_P, "nvSpPr"))
    etree.SubElement(nv, _q(NS_P, "cNvPr"), id=str(shape_id), name=f"Deco_{shape_id}")
    etree.SubElement(nv, _q(NS_P, "cNvSpPr"))
    etree.SubElement(nv, _q(NS_P, "nvPr"))

    sppr = etree.SubElement(sp, _q(NS_P, "spPr"))
    xfrm = etree.SubElement(sppr, _q(NS_A, "xfrm"))
    etree.SubElement(xfrm, _q(NS_A, "off"), x=str(_in(spec.x)), y=str(_in(spec.y)))
    etree.SubElement(xfrm, _q(NS_A, "ext"), cx=str(_in(spec.w)), cy=str(_in(spec.h)))
    prst = etree.SubElement(sppr, _q(NS_A, "prstGeom"), prst=spec.shape_type)
    av = etree.SubElement(prst, _q(NS_A, "avLst"))
    if spec.shape_type == "roundRect":
        etree.SubElement(av, _q(NS_A, "gd"), name="adj", fmla="val 6000")

    if spec.fill_scheme:
        sf = etree.SubElement(sppr, _q(NS_A, "solidFill"))
        sc = etree.SubElement(sf, _q(NS_A, "schemeClr"), val=spec.fill_scheme)
        if spec.fill_alpha is not None:
            etree.SubElement(sc, _q(NS_A, "alpha"), val=str(spec.fill_alpha))
    else:
        etree.SubElement(sppr, _q(NS_A, "noFill"))

    if spec.line_scheme:
        ln = etree.SubElement(sppr, _q(NS_A, "ln"), w=str(int(spec.line_pt * 12700)))
        sf = etree.SubElement(ln, _q(NS_A, "solidFill"))
        etree.SubElement(sf, _q(NS_A, "schemeClr"), val=spec.line_scheme)
    else:
        ln = etree.SubElement(sppr, _q(NS_A, "ln"))
        etree.SubElement(ln, _q(NS_A, "noFill"))

    if spec.text:
        tx = etree.SubElement(sp, _q(NS_P, "txBody"))
        etree.SubElement(
            tx,
            _q(NS_A, "bodyPr"),
            wrap="none",
            lIns="0",
            tIns="0",
            rIns="0",
            bIns="0",
            anchor="ctr",
        )
        etree.SubElement(tx, _q(NS_A, "lstStyle"))
        p = etree.SubElement(tx, _q(NS_A, "p"))
        ppr = etree.SubElement(p, _q(NS_A, "pPr"), algn="ctr")
        etree.SubElement(ppr, _q(NS_A, "buNone"))
        r = etree.SubElement(p, _q(NS_A, "r"))
        _add_rpr(r, spec, is_placeholder=False)
        t = etree.SubElement(r, _q(NS_A, "t"))
        t.text = spec.text
    return sp


def _build_ph_sp(shape_id: int, spec: PhSpec) -> etree._Element:
    sp = etree.Element(_q(NS_P, "sp"))
    nv = etree.SubElement(sp, _q(NS_P, "nvSpPr"))
    etree.SubElement(nv, _q(NS_P, "cNvPr"), id=str(shape_id), name=spec.name)
    c_sppr = etree.SubElement(nv, _q(NS_P, "cNvSpPr"))
    etree.SubElement(c_sppr, _q(NS_A, "spLocks"), noGrp="1")
    nvpr = etree.SubElement(nv, _q(NS_P, "nvPr"))

    ph_attrs: dict[str, str] = {"type": spec.ph_type}
    if spec.idx != 0 or spec.ph_type not in ("title", "ctrTitle"):
        ph_attrs["idx"] = str(spec.idx)
    if spec.ph_type in ("ftr", "sldNum"):
        ph_attrs["sz"] = "quarter"
    etree.SubElement(nvpr, _q(NS_P, "ph"), **ph_attrs)

    sppr = etree.SubElement(sp, _q(NS_P, "spPr"))
    xfrm = etree.SubElement(sppr, _q(NS_A, "xfrm"))
    etree.SubElement(xfrm, _q(NS_A, "off"), x=str(_in(spec.x)), y=str(_in(spec.y)))
    etree.SubElement(xfrm, _q(NS_A, "ext"), cx=str(_in(spec.w)), cy=str(_in(spec.h)))
    prst = etree.SubElement(sppr, _q(NS_A, "prstGeom"), prst="rect")
    etree.SubElement(prst, _q(NS_A, "avLst"))

    tx = etree.SubElement(sp, _q(NS_P, "txBody"))
    etree.SubElement(tx, _q(NS_A, "bodyPr"), wrap="square", lIns="45720", tIns="22860", rIns="45720", bIns="22860", anchor=spec.anchor)
    lst = etree.SubElement(tx, _q(NS_A, "lstStyle"))
    lvl1 = etree.SubElement(lst, _q(NS_A, "lvl1pPr"), algn=spec.align)
    if not spec.show_bullets:
        etree.SubElement(lvl1, _q(NS_A, "buNone"))
    _add_rpr(lvl1, spec, is_placeholder=True, tag_name="defRPr")

    p = etree.SubElement(tx, _q(NS_A, "p"))
    ppr = etree.SubElement(p, _q(NS_A, "pPr"), algn=spec.align)
    if not spec.show_bullets:
        etree.SubElement(ppr, _q(NS_A, "buNone"))

    if spec.ph_type == "sldNum":
        fld = etree.SubElement(p, _q(NS_A, "fld"), id=f"{{{str(uuid.uuid4()).upper()}}}", type="slidenum")
        _add_rpr(fld, spec, is_placeholder=True)
        t = etree.SubElement(fld, _q(NS_A, "t"))
        t.text = "‹#›"
    else:
        r = etree.SubElement(p, _q(NS_A, "r"))
        _add_rpr(r, spec, is_placeholder=True)
        t = etree.SubElement(r, _q(NS_A, "t"))
        t.text = spec.prompt
    return sp


def _footer_placeholders(dark: bool = False) -> list[PhSpec]:
    col = "lt2" if dark else "dk1"
    return [
        PhSpec(11, "ftr", "页脚占位符", 0.65, 7.04, 5.5, 0.32, "会员空间平台", font_pt=10, color_scheme=col, align="l", anchor="ctr"),
        PhSpec(12, "sldNum", "页码占位符", 11.4, 7.04, 1.28, 0.32, "‹#›", font_pt=10, color_scheme=col, align="r", anchor="ctr"),
    ]


def _header_bar_decos() -> list[DecoSpec]:
    return [
        DecoSpec(0.0, 0.0, 13.333, 0.08, fill_scheme="accent1"),
        DecoSpec(0.65, 1.12, 12.03, 0.02, fill_scheme="lt2"),
        DecoSpec(0.65, 6.96, 12.03, 0.015, fill_scheme="lt2"),
    ]


def get_16_layout_definitions() -> list[dict[str, Any]]:
    """Return exact definitions for all 16 named layouts."""
    layouts: list[dict[str, Any]] = [
        {
            "name": "封面",
            "type": "title",
            "bg_scheme": "dk2",
            "decos": [
                DecoSpec(0.0, 0.0, 0.28, 7.5, fill_scheme="accent1"),
                DecoSpec(0.28, 0.0, 0.09, 7.5, fill_scheme="accent2"),
                DecoSpec(9.4, -0.8, 5.0, 5.0, fill_scheme="accent1", fill_alpha=18000, shape_type="ellipse"),
                DecoSpec(10.4, 3.8, 3.6, 3.6, fill_scheme="accent2", fill_alpha=18000, shape_type="ellipse"),
                DecoSpec(1.0, 1.55, 1.4, 0.07, fill_scheme="accent3"),
            ],
            "phs": [
                PhSpec(0, "ctrTitle", "封面主标题", 1.0, 1.85, 10.6, 1.65, "点击编辑主标题", font_pt=38, bold=True, color_scheme="lt1", major_font=True),
                PhSpec(1, "subTitle", "封面副标题", 1.0, 3.65, 9.8, 1.1, "点击编辑副标题与汇报主题", font_pt=20, color_scheme="lt2"),
                PhSpec(2, "body", "封面元信息", 1.0, 5.55, 8.8, 0.8, "汇报团队 · 日期 · 版本号", font_pt=13, color_scheme="lt2"),
                *_footer_placeholders(dark=True),
            ],
        },
        {
            "name": "目录",
            "type": "obj",
            "bg_scheme": "lt1",
            "decos": [
                *_header_bar_decos(),
                # 6 numbered cards (2 columns x 3 rows)
                *[
                    d
                    for i in range(6)
                    for col, row in [(i // 3, i % 3)]
                    for x, y in [(0.75 + col * 6.05, 1.55 + row * 1.65)]
                    for d in [
                        DecoSpec(x, y, 5.75, 1.38, fill_scheme="lt2", line_scheme="lt2", shape_type="roundRect"),
                        DecoSpec(x + 0.22, y + 0.34, 0.72, 0.70, fill_scheme="accent1" if i % 2 == 0 else "accent2", shape_type="roundRect", text=f"0{i+1}", font_pt=18, bold=True, text_scheme="lt1"),
                    ]
                ],
            ],
            "phs": [
                PhSpec(0, "title", "页面标题", 0.65, 0.34, 10.5, 0.68, "目录 / Agenda", font_pt=26, bold=True, color_scheme="dk2", major_font=True),
                *[
                    PhSpec(
                        i + 1,
                        "body",
                        f"目录项 {i+1}",
                        (0.75 + (i // 3) * 6.05) + 1.12,
                        (1.55 + (i % 3) * 1.65) + 0.16,
                        4.45,
                        1.06,
                        f"第 {i+1} 章节名称及核心议题",
                        font_pt=15,
                        color_scheme="dk1",
                        anchor="ctr",
                    )
                    for i in range(6)
                ],
                *_footer_placeholders(),
            ],
        },
        {
            "name": "章节页",
            "type": "secHdr",
            "bg_scheme": "dk2",
            "decos": [
                DecoSpec(0.0, 0.0, 13.333, 0.12, fill_scheme="accent1"),
                DecoSpec(1.0, 2.35, 1.2, 0.08, fill_scheme="accent3"),
                DecoSpec(10.6, 1.2, 3.8, 3.8, fill_scheme="accent1", fill_alpha=20000, shape_type="ellipse"),
            ],
            "phs": [
                PhSpec(0, "title", "章节标题", 1.0, 2.65, 10.2, 1.35, "01 · 章节标题", font_pt=36, bold=True, color_scheme="lt1", major_font=True),
                PhSpec(1, "subTitle", "章节导语", 1.0, 4.15, 9.6, 1.2, "章节核心目标与关键议题概览", font_pt=18, color_scheme="lt2"),
                *_footer_placeholders(dark=True),
            ],
        },
        {
            "name": "标题加正文",
            "type": "obj",
            "bg_scheme": "lt1",
            "decos": [
                *_header_bar_decos(),
                DecoSpec(0.65, 1.95, 12.03, 4.75, fill_scheme="lt2", shape_type="roundRect"),
                DecoSpec(0.65, 1.95, 0.09, 4.75, fill_scheme="accent1"),
            ],
            "phs": [
                PhSpec(0, "title", "页面标题", 0.65, 0.34, 11.5, 0.68, "点击编辑页面标题", font_pt=26, bold=True, color_scheme="dk2", major_font=True),
                PhSpec(1, "subTitle", "结论导语", 0.65, 1.25, 12.03, 0.52, "点击编辑本页核心结论句（建议 ≤35 字）", font_pt=15, bold=True, color_scheme="accent1"),
                PhSpec(2, "body", "正文区", 0.95, 2.15, 11.45, 4.35, "点击编辑正文要点（建议每点不超过 2 行）", font_pt=16, color_scheme="dk1", show_bullets=True),
                *_footer_placeholders(),
            ],
        },
        {
            "name": "两栏",
            "type": "twoObj",
            "bg_scheme": "lt1",
            "decos": [
                *_header_bar_decos(),
                DecoSpec(0.65, 1.38, 5.82, 5.32, fill_scheme="lt2", shape_type="roundRect"),
                DecoSpec(0.65, 1.38, 5.82, 0.10, fill_scheme="accent1"),
                DecoSpec(6.86, 1.38, 5.82, 5.32, fill_scheme="lt2", shape_type="roundRect"),
                DecoSpec(6.86, 1.38, 5.82, 0.10, fill_scheme="accent2"),
            ],
            "phs": [
                PhSpec(0, "title", "页面标题", 0.65, 0.34, 11.5, 0.68, "点击编辑两栏对比标题", font_pt=26, bold=True, color_scheme="dk2", major_font=True),
                PhSpec(1, "body", "左栏内容", 0.90, 1.65, 5.32, 4.85, "左栏标题与要点内容", font_pt=15, color_scheme="dk1", show_bullets=True),
                PhSpec(2, "body", "右栏内容", 7.11, 1.65, 5.32, 4.85, "右栏标题与要点内容", font_pt=15, color_scheme="dk1", show_bullets=True),
                *_footer_placeholders(),
            ],
        },
        {
            "name": "三栏卡片",
            "type": "cust",
            "bg_scheme": "lt1",
            "decos": [
                *_header_bar_decos(),
                *[
                    d
                    for i, acc in enumerate(("accent1", "accent2", "accent3"))
                    for x in [0.65 + i * 4.10]
                    for d in [
                        DecoSpec(x, 1.92, 3.82, 4.78, fill_scheme="lt2", shape_type="roundRect"),
                        DecoSpec(x, 1.92, 3.82, 0.12, fill_scheme=acc),
                    ]
                ],
            ],
            "phs": [
                PhSpec(0, "title", "页面标题", 0.65, 0.34, 11.5, 0.68, "点击编辑三栏卡片标题", font_pt=26, bold=True, color_scheme="dk2", major_font=True),
                PhSpec(1, "subTitle", "导语摘要", 0.65, 1.25, 12.03, 0.50, "点击编辑导语（概括三项并列能力或要点）", font_pt=15, color_scheme="accent1"),
                *[
                    PhSpec(i + 2, "body", f"卡片 {i+1}", 0.85 + i * 4.10, 2.20, 3.42, 4.30, f"卡片 {i+1} 标题与说明", font_pt=14, color_scheme="dk1", show_bullets=True)
                    for i in range(3)
                ],
                *_footer_placeholders(),
            ],
        },
        {
            "name": "左图右文",
            "type": "picTx",
            "bg_scheme": "lt1",
            "decos": [
                *_header_bar_decos(),
                DecoSpec(7.05, 1.40, 5.63, 5.28, fill_scheme="lt2", shape_type="roundRect"),
                DecoSpec(7.05, 1.40, 0.08, 5.28, fill_scheme="accent2"),
            ],
            "phs": [
                PhSpec(0, "title", "页面标题", 0.65, 0.34, 11.5, 0.68, "点击编辑左图右文标题", font_pt=26, bold=True, color_scheme="dk2", major_font=True),
                PhSpec(1, "pic", "左侧图片占位符", 0.65, 1.40, 6.10, 5.28, "点击插入 4:3 或 16:10 场景配图", font_pt=14, color_scheme="dk2", align="ctr", anchor="ctr"),
                PhSpec(2, "body", "右侧文字占位符", 7.35, 1.65, 5.10, 4.80, "右侧核心解读与业务要点", font_pt=15, color_scheme="dk1", show_bullets=True),
                *_footer_placeholders(),
            ],
        },
        {
            "name": "全幅图片",
            "type": "cust",
            "bg_scheme": "dk2",
            "decos": [
                DecoSpec(0.0, 4.75, 13.333, 2.75, fill_scheme="dk2", fill_alpha=84000),
                DecoSpec(0.75, 5.02, 1.1, 0.07, fill_scheme="accent3"),
            ],
            "phs": [
                PhSpec(1, "pic", "全幅背景图片占位符", 0.0, 0.0, 13.333, 7.5, "点击插入全幅 16:9 高清图片", font_pt=18, color_scheme="lt2", align="ctr", anchor="ctr"),
                PhSpec(0, "title", "全幅图片主标题", 0.75, 5.18, 11.6, 0.80, "点击编辑全幅画面主标题", font_pt=28, bold=True, color_scheme="lt1", major_font=True),
                PhSpec(2, "body", "全幅图片说明", 0.75, 6.02, 11.2, 0.82, "点击编辑一句话场景阐释或数据背书", font_pt=15, color_scheme="lt2"),
                *_footer_placeholders(dark=True),
            ],
        },
        {
            "name": "关键数字大字报",
            "type": "cust",
            "bg_scheme": "lt1",
            "decos": [
                *_header_bar_decos(),
                *[
                    d
                    for i, acc in enumerate(("accent1", "accent2", "accent3"))
                    for x in [0.65 + i * 4.10]
                    for d in [
                        DecoSpec(x, 1.45, 3.82, 3.45, fill_scheme="lt2", shape_type="roundRect"),
                        DecoSpec(x, 1.45, 3.82, 0.12, fill_scheme=acc),
                    ]
                ],
                DecoSpec(0.65, 5.18, 12.03, 1.50, fill_scheme="dk2", shape_type="roundRect"),
            ],
            "phs": [
                PhSpec(0, "title", "页面标题", 0.65, 0.34, 11.5, 0.68, "点击编辑关键指标大字报标题", font_pt=26, bold=True, color_scheme="dk2", major_font=True),
                PhSpec(1, "body", "指标数字 1", 0.85, 1.85, 3.42, 1.20, "100+", font_pt=44, bold=True, color_scheme="accent1", align="ctr", anchor="ctr", major_font=True),
                PhSpec(2, "body", "指标说明 1", 0.85, 3.15, 3.42, 1.50, "指标名称与一句话口径", font_pt=14, color_scheme="dk1", align="ctr"),
                PhSpec(3, "body", "指标数字 2", 4.95, 1.85, 3.42, 1.20, "85%", font_pt=44, bold=True, color_scheme="accent2", align="ctr", anchor="ctr", major_font=True),
                PhSpec(4, "body", "指标说明 2", 4.95, 3.15, 3.42, 1.50, "指标名称与一句话口径", font_pt=14, color_scheme="dk1", align="ctr"),
                PhSpec(5, "body", "指标数字 3", 9.05, 1.85, 3.42, 1.20, "3.2x", font_pt=44, bold=True, color_scheme="accent3", align="ctr", anchor="ctr", major_font=True),
                PhSpec(6, "body", "指标说明 3", 9.05, 3.15, 3.42, 1.50, "指标名称与一句话口径", font_pt=14, color_scheme="dk1", align="ctr"),
                PhSpec(7, "body", "底部核心洞察", 0.95, 5.38, 11.4, 1.12, "核心经营洞察与下一步重点动作", font_pt=15, color_scheme="lt1", anchor="ctr"),
                *_footer_placeholders(),
            ],
        },
        {
            "name": "柱状图",
            "type": "chart",
            "bg_scheme": "lt1",
            "decos": [
                *_header_bar_decos(),
                DecoSpec(8.65, 1.40, 4.03, 5.28, fill_scheme="lt2", shape_type="roundRect"),
                DecoSpec(8.65, 1.40, 4.03, 0.10, fill_scheme="accent1"),
            ],
            "phs": [
                PhSpec(0, "title", "页面标题", 0.65, 0.34, 11.5, 0.68, "点击编辑柱状图分析标题", font_pt=26, bold=True, color_scheme="dk2", major_font=True),
                PhSpec(1, "chart", "柱状图占位符", 0.65, 1.40, 7.75, 5.28, "原生可编辑柱状图区域", font_pt=14, color_scheme="dk2", align="ctr", anchor="ctr"),
                PhSpec(2, "body", "数据洞察说明", 8.90, 1.68, 3.55, 4.80, "核心数据对比与业务结论", font_pt=14, color_scheme="dk1", show_bullets=True),
                *_footer_placeholders(),
            ],
        },
        {
            "name": "折线图",
            "type": "chart",
            "bg_scheme": "lt1",
            "decos": [
                *_header_bar_decos(),
                DecoSpec(8.65, 1.40, 4.03, 5.28, fill_scheme="lt2", shape_type="roundRect"),
                DecoSpec(8.65, 1.40, 4.03, 0.10, fill_scheme="accent2"),
            ],
            "phs": [
                PhSpec(0, "title", "页面标题", 0.65, 0.34, 11.5, 0.68, "点击编辑折线图趋势标题", font_pt=26, bold=True, color_scheme="dk2", major_font=True),
                PhSpec(1, "chart", "折线图占位符", 0.65, 1.40, 7.75, 5.28, "原生可编辑折线图区域", font_pt=14, color_scheme="dk2", align="ctr", anchor="ctr"),
                PhSpec(2, "body", "趋势解读说明", 8.90, 1.68, 3.55, 4.80, "走势变化驱动因素与预测", font_pt=14, color_scheme="dk1", show_bullets=True),
                *_footer_placeholders(),
            ],
        },
        {
            "name": "环形图",
            "type": "chart",
            "bg_scheme": "lt1",
            "decos": [
                *_header_bar_decos(),
                DecoSpec(8.65, 1.40, 4.03, 5.28, fill_scheme="lt2", shape_type="roundRect"),
                DecoSpec(8.65, 1.40, 4.03, 0.10, fill_scheme="accent3"),
            ],
            "phs": [
                PhSpec(0, "title", "页面标题", 0.65, 0.34, 11.5, 0.68, "点击编辑环形图结构标题", font_pt=26, bold=True, color_scheme="dk2", major_font=True),
                PhSpec(1, "chart", "环形图占位符", 0.65, 1.40, 7.75, 5.28, "原生可编辑环形图区域", font_pt=14, color_scheme="dk2", align="ctr", anchor="ctr"),
                PhSpec(2, "body", "结构占比说明", 8.90, 1.68, 3.55, 4.80, "核心占比构成与优化方向", font_pt=14, color_scheme="dk1", show_bullets=True),
                *_footer_placeholders(),
            ],
        },
        {
            "name": "表格",
            "type": "tbl",
            "bg_scheme": "lt1",
            "decos": [
                *_header_bar_decos(),
                DecoSpec(0.65, 6.18, 12.03, 0.56, fill_scheme="lt2", shape_type="roundRect"),
            ],
            "phs": [
                PhSpec(0, "title", "页面标题", 0.65, 0.34, 11.5, 0.68, "点击编辑表格标题", font_pt=26, bold=True, color_scheme="dk2", major_font=True),
                PhSpec(1, "tbl", "表格占位符", 0.65, 1.38, 12.03, 4.62, "原生可编辑数据表格区域", font_pt=13, color_scheme="dk1", align="ctr", anchor="ctr"),
                PhSpec(2, "body", "表格口径备注", 0.85, 6.24, 11.6, 0.44, "数据口径与备注说明", font_pt=12, color_scheme="dk2", anchor="ctr", show_bullets=False),
                *_footer_placeholders(),
            ],
        },
        {
            "name": "时间线",
            "type": "cust",
            "bg_scheme": "lt1",
            "decos": [
                *_header_bar_decos(),
                DecoSpec(1.4, 2.52, 10.5, 0.06, fill_scheme="accent1"),
                *[
                    d
                    for i, acc in enumerate(("accent1", "accent2", "accent3", "accent4"))
                    for x in [0.65 + i * 3.08]
                    for d in [
                        DecoSpec(x + 1.13, 2.27, 0.56, 0.56, fill_scheme=acc, shape_type="ellipse", text=f"Q{i+1}", font_pt=12, bold=True, text_scheme="lt1"),
                        DecoSpec(x, 3.00, 2.82, 3.65, fill_scheme="lt2", shape_type="roundRect"),
                        DecoSpec(x, 3.00, 2.82, 0.10, fill_scheme=acc),
                    ]
                ],
            ],
            "phs": [
                PhSpec(0, "title", "页面标题", 0.65, 0.34, 11.5, 0.68, "点击编辑时间线标题", font_pt=26, bold=True, color_scheme="dk2", major_font=True),
                PhSpec(1, "subTitle", "阶段节奏总览", 0.65, 1.25, 12.03, 0.50, "点击编辑总体演进路线一句话概述", font_pt=15, color_scheme="accent1"),
                *[
                    PhSpec(i + 2, "body", f"阶段节点 {i+1}", 0.80 + i * 3.08, 3.22, 2.52, 3.25, f"阶段 {i+1} 时间与里程碑交付", font_pt=13, color_scheme="dk1", show_bullets=True)
                    for i in range(4)
                ],
                *_footer_placeholders(),
            ],
        },
        {
            "name": "流程图",
            "type": "cust",
            "bg_scheme": "lt1",
            "decos": [
                *_header_bar_decos(),
                *[
                    d
                    for i, acc in enumerate(("accent1", "accent2", "accent3", "accent4", "accent5"))
                    for x in [0.65 + i * 2.48]
                    for d in ([
                        DecoSpec(x, 2.15, 2.12, 4.35, fill_scheme="lt2", shape_type="roundRect"),
                        DecoSpec(x, 2.15, 2.12, 0.52, fill_scheme=acc, text=f"STEP 0{i+1}", font_pt=13, bold=True, text_scheme="lt1"),
                    ] + ([DecoSpec(x + 2.17, 4.10, 0.26, 0.28, fill_scheme="accent1", shape_type="rightArrow")] if i < 4 else []))
                ],
            ],
            "phs": [
                PhSpec(0, "title", "页面标题", 0.65, 0.34, 11.5, 0.68, "点击编辑流程图标题", font_pt=26, bold=True, color_scheme="dk2", major_font=True),
                PhSpec(1, "subTitle", "流程核心原则", 0.65, 1.25, 12.03, 0.50, "点击编辑端到端流程说明", font_pt=15, color_scheme="accent1"),
                *[
                    PhSpec(i + 2, "body", f"流程步骤 {i+1}", 0.77 + i * 2.48, 2.82, 1.88, 3.50, f"步骤 {i+1} 动作与输出", font_pt=13, color_scheme="dk1", show_bullets=True)
                    for i in range(5)
                ],
                *_footer_placeholders(),
            ],
        },
        {
            "name": "结束页",
            "type": "title",
            "bg_scheme": "dk2",
            "decos": [
                DecoSpec(0.0, 7.36, 13.333, 0.14, fill_scheme="accent1"),
                DecoSpec(5.96, 2.15, 1.4, 0.08, fill_scheme="accent3"),
                DecoSpec(-1.2, -1.2, 4.2, 4.2, fill_scheme="accent1", fill_alpha=18000, shape_type="ellipse"),
                DecoSpec(10.5, 4.5, 4.2, 4.2, fill_scheme="accent2", fill_alpha=18000, shape_type="ellipse"),
            ],
            "phs": [
                PhSpec(0, "ctrTitle", "结束页主标题", 1.2, 2.55, 10.93, 1.35, "感谢聆听", font_pt=40, bold=True, color_scheme="lt1", align="ctr", anchor="ctr", major_font=True),
                PhSpec(1, "subTitle", "结束页副标题", 1.5, 4.05, 10.33, 1.15, "会员空间平台 · 产业资源连接平台（内部工作台协作对接）", font_pt=17, color_scheme="lt2", align="ctr"),
                *_footer_placeholders(dark=True),
            ],
        },
    ]
    assert len(layouts) == 16
    return layouts


def _build_layout_xml(defn: dict[str, Any]) -> bytes:
    sld_layout = etree.Element(
        _q(NS_P, "sldLayout"),
        nsmap={"a": NS_A, "r": NS_R, "p": NS_P},
        type=defn["type"],
        preserve="1",
    )
    csld = etree.SubElement(sld_layout, _q(NS_P, "cSld"), name=defn["name"])

    bg = etree.SubElement(csld, _q(NS_P, "bg"))
    bg_pr = etree.SubElement(bg, _q(NS_P, "bgPr"))
    sf = etree.SubElement(bg_pr, _q(NS_A, "solidFill"))
    etree.SubElement(sf, _q(NS_A, "schemeClr"), val=defn["bg_scheme"])
    etree.SubElement(bg_pr, _q(NS_A, "effectLst"))

    sp_tree = etree.SubElement(csld, _q(NS_P, "spTree"))
    nv_grp = etree.SubElement(sp_tree, _q(NS_P, "nvGrpSpPr"))
    etree.SubElement(nv_grp, _q(NS_P, "cNvPr"), id="1", name="")
    etree.SubElement(nv_grp, _q(NS_P, "cNvGrpSpPr"))
    etree.SubElement(nv_grp, _q(NS_P, "nvPr"))
    grp_sppr = etree.SubElement(sp_tree, _q(NS_P, "grpSpPr"))
    xfrm = etree.SubElement(grp_sppr, _q(NS_A, "xfrm"))
    etree.SubElement(xfrm, _q(NS_A, "off"), x="0", y="0")
    etree.SubElement(xfrm, _q(NS_A, "ext"), cx="0", cy="0")
    etree.SubElement(xfrm, _q(NS_A, "chOff"), x="0", y="0")
    etree.SubElement(xfrm, _q(NS_A, "chExt"), cx="0", cy="0")

    shape_id = 2
    for deco in defn["decos"]:
        sp_tree.append(_build_deco_sp(shape_id, deco))
        shape_id += 1
    for ph in defn["phs"]:
        sp_tree.append(_build_ph_sp(shape_id, ph))
        shape_id += 1

    clr_ovr = etree.SubElement(sld_layout, _q(NS_P, "clrMapOvr"))
    etree.SubElement(clr_ovr, _q(NS_A, "masterClrMapping"))
    return etree.tostring(sld_layout, xml_declaration=True, encoding="UTF-8", standalone=True)


def _layout_rels_xml() -> bytes:
    rels = etree.Element(_q(NS_REL, "Relationships"), xmlns=NS_REL)
    etree.SubElement(
        rels,
        _q(NS_REL, "Relationship"),
        Id="rId1",
        Type=REL_TYPE_SLIDE_MASTER,
        Target="../slideMasters/slideMaster1.xml",
    )
    return etree.tostring(rels, xml_declaration=True, encoding="UTF-8", standalone=True)


def create_base_template_pptx(out_path: Path, palette: dict[str, Any]) -> Path:
    """Create base 16:9 .pptx containing the brand theme and all 16 named SlideLayouts."""
    prs = Presentation()
    prs.slide_width = SLIDE_W_EMU
    prs.slide_height = SLIDE_H_EMU
    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)

    layouts = get_16_layout_definitions()
    theme_bytes = _make_theme_xml(palette)
    layout_rels_bytes = _layout_rels_xml()

    with zipfile.ZipFile(buf, "r") as zin:
        entries = {name: zin.read(name) for name in zin.namelist()}

    # Replace theme1.xml
    entries["ppt/theme/theme1.xml"] = theme_bytes

    # Update [Content_Types].xml to ensure slideLayout1..16 overrides exist
    ct_root = etree.fromstring(entries["[Content_Types].xml"])
    existing_parts = {el.get("PartName") for el in ct_root.findall(_q(NS_CT, "Override"))}
    for idx in range(1, 17):
        part_name = f"/ppt/slideLayouts/slideLayout{idx}.xml"
        if part_name not in existing_parts:
            etree.SubElement(ct_root, _q(NS_CT, "Override"), PartName=part_name, ContentType=CT_SLIDE_LAYOUT)
    entries["[Content_Types].xml"] = etree.tostring(ct_root, xml_declaration=True, encoding="UTF-8", standalone=True)

    # Update slideMaster1.xml.rels cleanly preserving theme1 relationship
    master_rels_root = etree.fromstring(entries["ppt/slideMasters/_rels/slideMaster1.xml.rels"])
    non_layout_rels = []
    for rel in list(master_rels_root):
        if rel.get("Type") != REL_TYPE_SLIDE_LAYOUT:
            non_layout_rels.append(copy.deepcopy(rel))
        master_rels_root.remove(rel)
    for rel in non_layout_rels:
        master_rels_root.append(rel)

    layout_rids: list[str] = []
    for idx in range(1, 17):
        rid = f"rIdLayout{idx}"
        layout_rids.append(rid)
        etree.SubElement(
            master_rels_root,
            _q(NS_REL, "Relationship"),
            Id=rid,
            Type=REL_TYPE_SLIDE_LAYOUT,
            Target=f"../slideLayouts/slideLayout{idx}.xml",
        )
    entries["ppt/slideMasters/_rels/slideMaster1.xml.rels"] = etree.tostring(
        master_rels_root, xml_declaration=True, encoding="UTF-8", standalone=True
    )

    # Update slideMaster1.xml <p:sldLayoutIdLst> with 16 unique IDs
    master_root = etree.fromstring(entries["ppt/slideMasters/slideMaster1.xml"])
    id_lst = master_root.find(_q(NS_P, "sldLayoutIdLst"))
    assert id_lst is not None
    for child in list(id_lst):
        id_lst.remove(child)
    for idx, rid in enumerate(layout_rids, start=1):
        etree.SubElement(
            id_lst,
            _q(NS_P, "sldLayoutId"),
            id=str(2147483648 + idx),
            **{_q(NS_R, "id"): rid},
        )
    entries["ppt/slideMasters/slideMaster1.xml"] = etree.tostring(
        master_root, xml_declaration=True, encoding="UTF-8", standalone=True
    )

    # Write all 16 slideLayout XML + _rels files
    for idx, defn in enumerate(layouts, start=1):
        entries[f"ppt/slideLayouts/slideLayout{idx}.xml"] = _build_layout_xml(defn)
        entries[f"ppt/slideLayouts/_rels/slideLayout{idx}.xml.rels"] = layout_rels_bytes

    out_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries.items():
            zout.writestr(name, data)

    return out_path


def convert_pptx_to_potx(pptx_path: Path, potx_path: Path) -> Path:
    """Convert a .pptx archive to a valid OOXML .potx PowerPoint Template package."""
    with zipfile.ZipFile(pptx_path, "r") as zin:
        entries = {name: zin.read(name) for name in zin.namelist()}
    ct_xml = entries["[Content_Types].xml"].decode("utf-8")
    if CT_PPTX_MAIN not in ct_xml:
        raise ValueError("Expected presentation main content type in [Content_Types].xml")
    entries["[Content_Types].xml"] = ct_xml.replace(CT_PPTX_MAIN, CT_POTX_MAIN).encode("utf-8")
    potx_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(potx_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries.items():
            zout.writestr(name, data)
    return potx_path


def load_palette() -> dict[str, Any]:
    return json.loads((ROOT / "config" / "brand_palette.json").read_text(encoding="utf-8"))
