#!/usr/bin/env python3
"""Independent OOXML validator for S2-BRAND-014 (.pptx & .potx).
Inspects raw ZIP + XML parts directly (without trusting builder assumptions).
"""

from __future__ import annotations

import argparse
import csv
import json
import re
import sys
import zipfile
from pathlib import Path
from typing import Any

from lxml import etree
from pptx import Presentation

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

MAX_FILE_BYTES = 20 * 1024 * 1024
PHONE_RE = re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)")
EMAIL_RE = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")


def verify_package(
    pkg_path: Path,
    palette: dict[str, Any],
    *,
    expect_potx: bool = False,
    expected_slide_count: int | None = None,
    require_charts: bool = True,
) -> dict[str, Any]:
    assert pkg_path.exists(), f"Missing output file: {pkg_path}"
    size_bytes = pkg_path.stat().st_size
    assert 0 < size_bytes <= MAX_FILE_BYTES, f"File size {size_bytes} exceeds 20 MB limit"

    with zipfile.ZipFile(pkg_path, "r") as zf:
        names = set(zf.namelist())
        ct_xml = zf.read("[Content_Types].xml").decode("utf-8")
        if expect_potx:
            assert "presentationml.template.main+xml" in ct_xml, "POTX missing template main content type"
        else:
            assert "presentationml.presentation.main+xml" in ct_xml, "PPTX missing presentation main content type"

        # 1. Verify 12 Theme Color Slots & Fonts directly in ppt/theme/theme1.xml
        assert "ppt/theme/theme1.xml" in names
        theme_root = etree.fromstring(zf.read("ppt/theme/theme1.xml"))
        clr_scheme = theme_root.find(f".//{{{NS_A}}}clrScheme")
        assert clr_scheme is not None, "Missing <a:clrScheme> in theme1.xml"

        expected_12 = palette["theme_colors_12"]
        actual_12: dict[str, str] = {}
        for slot, meta in expected_12.items():
            node = clr_scheme.find(f"./{{{NS_A}}}{slot}")
            assert node is not None, f"Missing theme color slot: {slot}"
            srgb = node.find(f"./{{{NS_A}}}srgbClr")
            assert srgb is not None, f"Theme slot {slot} missing <a:srgbClr>"
            val = (srgb.get("val") or "").upper()
            assert val == meta["hex"].upper(), f"Theme slot {slot}: {val} != {meta['hex']}"
            actual_12[slot] = val

        font_scheme = theme_root.find(f".//{{{NS_A}}}fontScheme")
        assert font_scheme is not None
        for role in ("majorFont", "minorFont"):
            fnode = font_scheme.find(f"./{{{NS_A}}}{role}")
            assert fnode is not None
            latin = fnode.find(f"./{{{NS_A}}}latin")
            ea = fnode.find(f"./{{{NS_A}}}ea")
            assert latin is not None and latin.get("typeface") == palette["fonts"]["major_latin" if role == "majorFont" else "minor_latin"]
            assert ea is not None and ea.get("typeface") == palette["fonts"]["major_ea" if role == "majorFont" else "minor_ea"]

        # 2. Verify all 16 named slide layouts in slideLayout1..16.xml
        layout_files = sorted(
            [n for n in names if re.fullmatch(r"ppt/slideLayouts/slideLayout\d+\.xml", n)],
            key=lambda s: int(re.search(r"(\d+)", s).group(1)),  # type: ignore[union-attr]
        )
        assert len(layout_files) == 16, f"Expected 16 slideLayout parts, found {len(layout_files)}"

        # 3. Scan every slide XML for zero real PII
        slide_files = sorted(
            [n for n in names if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)],
            key=lambda s: int(re.search(r"(\d+)", s).group(1)),  # type: ignore[union-attr]
        )
        for sf in slide_files:
            raw_txt = " ".join(etree.fromstring(zf.read(sf)).itertext())
            assert not PHONE_RE.search(raw_txt), f"Real-looking phone number found in {sf}"
            assert not EMAIL_RE.search(raw_txt), f"Email found in {sf}"

    # 4. Open via python-pptx (for .potx, open from temp stream/copy or inspect presentation XML)
    if expect_potx:
        # Convert main content type in memory to verify python-pptx also parses every layout & slide cleanly
        import io

        buf = io.BytesIO()
        with zipfile.ZipFile(pkg_path, "r") as zin, zipfile.ZipFile(buf, "w") as zout:
            for item in zin.namelist():
                data = zin.read(item)
                if item == "[Content_Types].xml":
                    data = data.replace(
                        b"presentationml.template.main+xml",
                        b"presentationml.presentation.main+xml",
                    )
                zout.writestr(item, data)
        buf.seek(0)
        prs = Presentation(buf)
    else:
        prs = Presentation(str(pkg_path))

    # 16:9 ratio check
    ratio = prs.slide_width / prs.slide_height
    assert abs(ratio - (16.0 / 9.0)) < 0.002, f"Expected 16:9 aspect ratio, got {ratio:.4f}"

    actual_layout_names = [lay.name for lay in prs.slide_layouts]
    assert actual_layout_names == palette["layout_names_16"], (
        f"Layout names mismatch:\n  actual={actual_layout_names}\n  expected={palette['layout_names_16']}"
    )

    if expected_slide_count is not None:
        assert len(prs.slides) == expected_slide_count, f"Expected {expected_slide_count} slides, got {len(prs.slides)}"

    # Check every slide: 100% of editable text shapes must be placeholders, and footer must contain '会员空间平台'
    non_placeholder_text_shapes: list[str] = []
    charts_found: dict[str, list[str]] = {}
    tables_found = 0

    for s_idx, slide in enumerate(prs.slides, start=1):
        footer_texts = []
        has_sld_num = False
        for sh in slide.shapes:
            if sh.has_text_frame and not sh.is_placeholder:
                txt = sh.text_frame.text.strip()
                if txt:
                    non_placeholder_text_shapes.append(f"slide {s_idx}: {sh.name} ({txt[:30]})")
            if sh.is_placeholder:
                pidx = sh.placeholder_format.idx
                if pidx == 11 and sh.has_text_frame:
                    footer_texts.append(sh.text_frame.text.strip())
                if pidx == 12:
                    has_sld_num = True
            if sh.has_chart:
                ch = sh.chart
                ctype = str(ch.chart_type)
                series_colors: list[str] = []
                if "DOUGHNUT" in ctype:
                    for pt in ch.series[0].points:
                        series_colors.append(str(pt.format.fill.fore_color.rgb))
                elif "LINE" in ctype:
                    for ser in ch.series:
                        series_colors.append(str(ser.format.line.color.rgb))
                else:
                    for ser in ch.series:
                        series_colors.append(str(ser.format.fill.fore_color.rgb))
                charts_found[ctype] = series_colors
                assert len(list(ch.plots[0].categories)) >= 4
            if sh.has_table:
                tables_found += 1

        assert any("会员空间平台" in t for t in footer_texts), f"Slide {s_idx} missing footer '会员空间平台'"
        assert has_sld_num, f"Slide {s_idx} missing slide number placeholder"

    assert not non_placeholder_text_shapes, f"Found non-placeholder text shapes: {non_placeholder_text_shapes}"

    if require_charts:
        dv_hexes = [item["hex"].upper() for item in palette["dataviz_categorical_palette"]]
        chart_keys = " | ".join(charts_found.keys())
        assert "COLUMN_CLUSTERED" in chart_keys, f"Missing column chart: {charts_found}"
        assert "LINE_MARKERS" in chart_keys, f"Missing line chart: {charts_found}"
        assert "DOUGHNUT" in chart_keys, f"Missing doughnut chart: {charts_found}"
        for ctype, cols in charts_found.items():
            assert cols == dv_hexes[: len(cols)], f"Chart {ctype} colors {cols} != dataviz palette {dv_hexes[:len(cols)]}"
        assert tables_found >= 1

    # Verify docs/color_system.csv matches the 12 theme slots in theme1.xml
    csv_path = ROOT / "docs" / "color_system.csv"
    if csv_path.exists():
        with csv_path.open("r", encoding="utf-8-sig") as f:
            csv_12 = {
                row["slot_or_index"]: row["hex"].lstrip("#").upper()
                for row in csv.DictReader(f)
                if row["category"] == "theme_12_slot"
            }
        assert csv_12 == actual_12, f"color_system.csv mismatch vs theme1.xml: {csv_12} vs {actual_12}"

    return {
        "file": str(pkg_path),
        "size_kb": round(size_bytes / 1024, 1),
        "aspect_ratio": round(ratio, 4),
        "slides": len(prs.slides),
        "named_layouts_count": len(actual_layout_names),
        "theme_12_slots_verified": len(actual_12),
        "charts_verified": charts_found,
        "non_placeholder_text_shapes": 0,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Verify S2-BRAND-014 PPTX & POTX OOXML compliance.")
    parser.add_argument("--pptx", type=Path, default=ROOT / "output" / "会员空间平台-16x9模板与使用指南.pptx")
    parser.add_argument("--potx", type=Path, default=ROOT / "output" / "会员空间平台-16x9模板.potx")
    parser.add_argument("--guide", type=Path, default=ROOT / "output" / "会员空间平台-5页使用指南.pptx")
    args = parser.parse_args()

    palette = json.loads((ROOT / "config" / "brand_palette.json").read_text(encoding="utf-8"))
    results = {
        "main_pptx": verify_package(args.pptx, palette, expect_potx=False, expected_slide_count=21, require_charts=True),
        "main_potx": verify_package(args.potx, palette, expect_potx=True, expected_slide_count=1, require_charts=False),
        "guide_pptx": verify_package(args.guide, palette, expect_potx=False, expected_slide_count=5, require_charts=False),
    }
    print(json.dumps({"status": "OOXML_ALL_VERIFIED", "results": results}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
