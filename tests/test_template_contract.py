from __future__ import annotations

import json
import re
from pathlib import Path

from lxml import etree
from pptx import Presentation

from scripts.build_template import build_all
from scripts.verify_ooxml import verify_package

ROOT = Path(__file__).resolve().parent.parent


def test_build_and_verify_all_deliverables() -> None:
    """AC1–AC5: End-to-end verification of .pptx, .potx, 5-page guide, 16 layouts, 12 theme colors, 3 charts, placeholders, <=20MB."""
    outputs = build_all()
    palette = json.loads((ROOT / "config" / "brand_palette.json").read_text(encoding="utf-8"))

    res_main = verify_package(
        outputs["main_pptx"],
        palette,
        expect_potx=False,
        expected_slide_count=21,
        require_charts=True,
    )
    res_potx = verify_package(
        outputs["main_potx"],
        palette,
        expect_potx=True,
        expected_slide_count=1,
        require_charts=False,
    )
    res_guide = verify_package(
        outputs["guide_pptx"],
        palette,
        expect_potx=False,
        expected_slide_count=5,
        require_charts=False,
    )

    assert res_main["named_layouts_count"] == 16
    assert res_main["theme_12_slots_verified"] == 12
    assert res_main["non_placeholder_text_shapes"] == 0
    assert res_potx["named_layouts_count"] == 16
    assert res_guide["slides"] == 5


def test_all_16_layouts_editable_texts_are_placeholders_only() -> None:
    """AC4 (strengthened): Check ALL 16 layouts (not just 5 random samples) have only placeholder editable text."""
    prs = Presentation(str(ROOT / "output" / "会员空间平台-16x9模板与使用指南.pptx"))
    expected_names = [
        "封面", "目录", "章节页", "标题加正文", "两栏", "三栏卡片",
        "左图右文", "全幅图片", "关键数字大字报", "柱状图", "折线图", "环形图",
        "表格", "时间线", "流程图", "结束页",
    ]
    assert [lay.name for lay in prs.slide_layouts] == expected_names

    # Verify slides 1..16 map 1-to-1 to each of the 16 named layouts
    first_16 = list(prs.slides)[:16]
    assert [s.slide_layout.name for s in first_16] == expected_names
    for idx, slide in enumerate(first_16, start=1):
        ph_count = sum(1 for sh in slide.shapes if sh.is_placeholder)
        assert ph_count >= 3, f"Slide {idx} ({slide.slide_layout.name}) has too few placeholders: {ph_count}"
        for sh in slide.shapes:
            if sh.has_text_frame:
                assert sh.is_placeholder, f"Slide {idx} has non-placeholder text shape: {sh.name}"


def test_brand_svg_icons_conform_to_24px_current_color() -> None:
    svg_dir = ROOT / "assets" / "icons" / "svg"
    svgs = sorted(svg_dir.glob("*.svg"))
    assert len(svgs) == 6
    for svg_path in svgs:
        txt = svg_path.read_text(encoding="utf-8")
        root = etree.fromstring(txt.encode("utf-8"))
        assert root.get("viewBox") == "0 0 24 24"
        assert "currentColor" in txt
        assert not re.search(r"#[0-9A-Fa-f]{3,6}", txt), f"Hardcoded color in {svg_path.name}"


def test_rendered_layout_guide_and_potx_screenshots_exist() -> None:
    ss_root = ROOT / "docs" / "screenshots"
    layout_pngs = sorted((ss_root / "layouts").glob("*.png"))
    guide_pngs = sorted((ss_root / "guide").glob("*.png"))
    assert len(layout_pngs) == 16
    assert len(guide_pngs) == 5
    assert (ss_root / "potx" / "01_封面_potx.png").exists()
