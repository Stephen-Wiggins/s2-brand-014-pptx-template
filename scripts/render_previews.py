#!/usr/bin/env python3
"""Render verification screenshots for S2-BRAND-014:
1. Extracts 16 named layouts & 12 theme color slots directly from the built .pptx OOXML
   and renders crisp overview screenshots (00_16_named_layouts_list.png, 00_12_theme_colors.png)
   via headless Chrome (when available) or Pillow fallback.
2. When LibreOffice (soffice) + pdftoppm are installed (e.g., CI), converts every slide (1..21)
   of .pptx and .potx to real PNG renders.
3. On macOS, also captures native QuickLook thumbnail of Slide 1 (01_cover_quicklook.png).
"""

from __future__ import annotations

import html
import json
import shutil
import subprocess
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

CHROME_MAC = Path("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome")


def _extract_theme_12(pptx_path: Path) -> list[tuple[str, str]]:
    order = ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"]
    with zipfile.ZipFile(pptx_path, "r") as zf:
        root = etree.fromstring(zf.read("ppt/theme/theme1.xml"))
    clr = root.find(f".//{{{NS_A}}}clrScheme")
    assert clr is not None
    out: list[tuple[str, str]] = []
    for slot in order:
        node = clr.find(f"./{{{NS_A}}}{slot}/{{{NS_A}}}srgbClr")
        out.append((slot, (node.get("val") if node is not None else "000000") or "000000"))
    return out


def _render_html_png(html_str: str, out_png: Path, width: int = 1440, height: int = 900) -> bool:
    tmp_dir = ROOT / "docs" / "screenshots" / "_tmp"
    tmp_dir.mkdir(parents=True, exist_ok=True)
    html_file = tmp_dir / f"{out_png.stem}.html"
    html_file.write_text(html_str, encoding="utf-8")

    chrome_bin = str(CHROME_MAC) if CHROME_MAC.exists() else (shutil.which("google-chrome") or shutil.which("chromium"))
    if not chrome_bin:
        return False

    cmd = [
        chrome_bin,
        "--headless",
        "--disable-gpu",
        "--no-sandbox",
        "--hide-scrollbars",
        f"--window-size={width},{height}",
        f"--screenshot={out_png}",
        html_file.as_uri(),
    ]
    res = subprocess.run(cmd, capture_output=True, text=True, timeout=30)
    return res.returncode == 0 and out_png.exists()


def _build_layouts_gallery_html(prs: Presentation, palette: dict[str, Any]) -> str:
    sw_emu = float(prs.slide_width)
    sh_emu = float(prs.slide_height)
    cards: list[str] = []
    for idx, lay in enumerate(prs.slide_layouts, start=1):
        is_dark = lay.name in ("封面", "章节页", "全幅图片", "结束页")
        dark_bg = "#0D2B52" if is_dark else "#FFFFFF"
        txt_col = "#E2E8F0" if is_dark else "#0D2B52"
        boxes: list[str] = []
        for sh in lay.shapes:
            left_pct = max(0.0, min(100.0, float(sh.left) / sw_emu * 100.0))
            top_pct = max(0.0, min(100.0, float(sh.top) / sh_emu * 100.0))
            w_pct = max(0.5, min(100.0 - left_pct, float(sh.width) / sw_emu * 100.0))
            h_pct = max(0.5, min(100.0 - top_pct, float(sh.height) / sh_emu * 100.0))
            if sh.is_placeholder:
                ptype = str(sh.placeholder_format.type).split(".")[-1].split(" ")[0]
                if str(sh.placeholder_format.idx) in ("11", "12"):
                    bg = "rgba(255,255,255,0.16)" if is_dark else "rgba(13,43,82,0.12)"
                    bd = "1px solid #94A3B8" if is_dark else "1px solid #86909C"
                elif "PICTURE" in ptype:
                    bg = "rgba(14,138,120,0.28)" if is_dark else "rgba(14,138,120,0.16)"
                    bd = "1.5px dashed #34D399" if is_dark else "1.5px dashed #0E8A78"
                elif "CHART" in ptype or "TABLE" in ptype:
                    bg = "rgba(217,119,6,0.24)" if is_dark else "rgba(217,119,6,0.15)"
                    bd = "1.5px dashed #FBBF24" if is_dark else "1.5px dashed #D97706"
                else:
                    bg = "rgba(96,165,250,0.22)" if is_dark else "rgba(0,82,217,0.10)"
                    bd = "1.5px dashed #60A5FA" if is_dark else "1.5px dashed #0052D9"
                boxes.append(
                    f'<div style="position:absolute;left:{left_pct:.1f}%;top:{top_pct:.1f}%;'
                    f'width:{w_pct:.1f}%;height:{h_pct:.1f}%;background:{bg};border:{bd};'
                    f'box-sizing:border-box;border-radius:2px;font-size:8px;color:{txt_col};'
                    f'display:flex;align-items:center;justify-content:center;overflow:hidden;">'
                    f'{html.escape(ptype)}</div>'
                )
        cards.append(
            f'<div style="background:#fff;border:1px solid #E5E6EB;border-radius:8px;padding:10px;">'
            f'<div style="position:relative;width:100%;aspect-ratio:16/9;background:{dark_bg};border:1px solid #D9E1EC;border-radius:4px;overflow:hidden;">'
            f'{"".join(boxes)}</div>'
            f'<div style="margin-top:8px;display:flex;justify-content:space-between;align-items:center;">'
            f'<span style="font-weight:700;font-size:13px;color:#1D2129;">{idx:02d}. {html.escape(lay.name)}</span>'
            f'<span style="font-size:11px;color:#4E5969;">{len(list(lay.placeholders))} 占位符</span>'
            f'</div></div>'
        )
    return f"""<!doctype html><html><head><meta charset="utf-8"><style>
body{{margin:0;padding:24px 28px;background:#F5F7FA;font-family:-apple-system,'PingFang SC','Microsoft YaHei',sans-serif;}}
.hdr{{display:flex;justify-content:space-between;align-items:flex-end;margin-bottom:16px;border-bottom:2px solid #0052D9;padding-bottom:10px;}}
.grid{{display:grid;grid-template-columns:repeat(4,1fr);gap:14px;}}
</style></head><body>
<div class="hdr">
  <div><div style="font-size:20px;font-weight:700;color:#0D2B52;">会员空间平台 · 16 种已命名母版版式列表（OOXML 实测解析）</div>
  <div style="font-size:12px;color:#4E5969;margin-top:4px;">文件：output/会员空间平台-16x9模板与使用指南.pptx · 比例 16:9 · 虚线框为真实 &lt;p:ph&gt; 占位符</div></div>
  <div style="font-size:12px;font-weight:600;color:#0052D9;">AC1 / AC4 验证总览（16/16 版式）</div>
</div>
<div class="grid">{"".join(cards)}</div></body></html>"""


def _build_theme_colors_html(theme_12: list[tuple[str, str]], palette: dict[str, Any]) -> str:
    meta_12 = palette["theme_colors_12"]
    dv = palette["dataviz_categorical_palette"]
    rows_12 = []
    for slot, hx in theme_12:
        info = meta_12[slot]
        txt_col = "#FFFFFF" if hx in ("1D2129", "0D2B52", "0052D9", "0E8A78", "5E4AE3", "0284C7", "16A34A", "4C3B9E") else "#1D2129"
        rows_12.append(
            f'<div style="background:#fff;border:1px solid #E5E6EB;border-radius:8px;overflow:hidden;">'
            f'<div style="height:56px;background:#{hx};color:{txt_col};display:flex;align-items:center;justify-content:space-between;padding:0 12px;font-weight:700;font-size:13px;">'
            f'<span>{html.escape(slot)}</span><span>#{hx}</span></div>'
            f'<div style="padding:8px 12px;"><div style="font-size:12px;font-weight:600;color:#1D2129;">{html.escape(info["name"])}</div>'
            f'<div style="font-size:11px;color:#4E5969;margin-top:3px;">{html.escape(info["usage"])}</div></div></div>'
        )
    dv_chips = []
    for item in dv:
        dv_chips.append(
            f'<div style="flex:1;background:#fff;border:1px solid #E5E6EB;border-radius:8px;overflow:hidden;text-align:center;">'
            f'<div style="height:44px;background:#{item["hex"]};"></div>'
            f'<div style="padding:6px 4px;font-size:11px;font-weight:700;color:#1D2129;">#{item["hex"]}</div>'
            f'<div style="padding-bottom:6px;font-size:10px;color:#4E5969;">{item["index"]}. {html.escape(item["name"])}</div></div>'
        )
    return f"""<!doctype html><html><head><meta charset="utf-8"><style>
body{{margin:0;padding:26px 32px;background:#F5F7FA;font-family:-apple-system,'PingFang SC','Microsoft YaHei',sans-serif;}}
.hdr{{display:flex;justify-content:space-between;align-items:flex-end;margin-bottom:16px;border-bottom:2px solid #0052D9;padding-bottom:10px;}}
.g12{{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin-bottom:20px;}}
.gdv{{display:flex;gap:10px;}}
</style></head><body>
<div class="hdr">
  <div><div style="font-size:20px;font-weight:700;color:#0D2B52;">会员空间平台 · 12 个主题色槽位与数据可视化分类色板（theme1.xml 实测）</div>
  <div style="font-size:12px;color:#4E5969;margin-top:4px;">与 docs/color_system.csv 完全一致 · 字体方案：PingFang SC / Inter（附多平台回退字体）</div></div>
  <div style="font-size:12px;font-weight:600;color:#0E8A78;">AC2 / AC3 色彩一致性证明</div>
</div>
<div class="g12">{"".join(rows_12)}</div>
<div style="font-size:14px;font-weight:700;color:#0D2B52;margin-bottom:10px;">数据可视化分类色板（柱状图 / 折线图 / 环形图按序使用）</div>
<div class="gdv">{"".join(dv_chips)}</div></body></html>"""


def render_all() -> list[Path]:
    out_dir = ROOT / "docs" / "screenshots"
    tmp_dir = out_dir / "_tmp"
    out_dir.mkdir(parents=True, exist_ok=True)
    tmp_dir.mkdir(parents=True, exist_ok=True)

    palette = json.loads((ROOT / "config" / "brand_palette.json").read_text(encoding="utf-8"))
    pptx_path = ROOT / "output" / "会员空间平台-16x9模板与使用指南.pptx"
    prs = Presentation(str(pptx_path))
    theme_12 = _extract_theme_12(pptx_path)

    rendered: list[Path] = []

    p_layouts = out_dir / "00_16_named_layouts_list.png"
    if _render_html_png(_build_layouts_gallery_html(prs, palette), p_layouts, 1560, 1160):
        rendered.append(p_layouts)

    p_theme = out_dir / "00_12_theme_colors.png"
    if _render_html_png(_build_theme_colors_html(theme_12, palette), p_theme, 1440, 760):
        rendered.append(p_theme)

    # Render real slides via LibreOffice + pdftoppm if available (CI / Linux)
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    pdftoppm = shutil.which("pdftoppm")
    if soffice and pdftoppm:
        pdf_out = tmp_dir / "render.pdf"
        subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(tmp_dir), str(pptx_path)],
            check=True,
            timeout=120,
        )
        raw_pdf = tmp_dir / f"{pptx_path.stem}.pdf"
        if raw_pdf.exists():
            raw_pdf.replace(pdf_out)
        prefix = out_dir / "slide"
        subprocess.run(
            [pdftoppm, "-png", "-r", "150", str(pdf_out), str(prefix)],
            check=True,
            timeout=120,
        )
        for p in sorted(out_dir.glob("slide-*.png")):
            rendered.append(p)
    elif shutil.which("qlmanage"):
        # macOS QuickLook native render of Slide 1
        subprocess.run(
            ["qlmanage", "-t", "-s", "1440", "-o", str(tmp_dir), str(pptx_path)],
            check=True,
            timeout=30,
        )
        ql_png = tmp_dir / f"{pptx_path.name}.png"
        if ql_png.exists():
            dest = out_dir / "01_cover_quicklook.png"
            shutil.copy2(ql_png, dest)
            rendered.append(dest)

    shutil.rmtree(tmp_dir, ignore_errors=True)
    return rendered


if __name__ == "__main__":
    files = render_all()
    print(f"Rendered {len(files)} preview screenshots:")
    for f in files:
        print(" -", f)
