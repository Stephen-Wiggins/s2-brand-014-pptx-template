#!/usr/bin/env python3
"""Generate contract-aligned 24x24 brand icons (SVG viewBox 0 0 24 24 + crisp PNG renders)
plus synthetic sample photography assets for Left-Image and Full-Bleed-Image layouts.
"""

from __future__ import annotations

import json
from pathlib import Path

from PIL import Image, ImageDraw

ROOT = Path(__file__).resolve().parent.parent


def _palette() -> dict[str, object]:
    return json.loads((ROOT / "config" / "brand_palette.json").read_text(encoding="utf-8"))


ICON_SVGS: dict[str, str] = {
    "ic-enterprise-line": (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" '
        'stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">'
        '<rect x="3" y="4" width="10" height="17" rx="1.5"/>'
        '<path d="M13 10h6a2 2 0 0 1 2 2v9H13"/>'
        '<path d="M7 8h2M7 12h2M7 16h2M16 14h2M16 17h2"/>'
        '</svg>'
    ),
    "ic-network-line": (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" '
        'stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">'
        '<circle cx="6" cy="12" r="3"/><circle cx="18" cy="6" r="3"/><circle cx="18" cy="18" r="3"/>'
        '<path d="M8.7 10.7 15.3 7.3M8.7 13.3l6.6 3.4"/>'
        '</svg>'
    ),
    "ic-ai-assistant-line": (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" '
        'stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">'
        '<rect x="4" y="6" width="16" height="13" rx="3"/>'
        '<path d="M12 2v4M9 12h.01M15 12h.01M9 15.5c1.5 1 4.5 1 6 0"/>'
        '</svg>'
    ),
    "ic-dashboard-line": (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" '
        'stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">'
        '<rect x="3" y="3" width="8" height="8" rx="1.5"/>'
        '<rect x="13" y="3" width="8" height="5" rx="1.5"/>'
        '<rect x="13" y="10" width="8" height="11" rx="1.5"/>'
        '<rect x="3" y="13" width="8" height="8" rx="1.5"/>'
        '</svg>'
    ),
    "ic-contract-line": (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" '
        'stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">'
        '<path d="M6 3h9l5 5v13a1.5 1.5 0 0 1-1.5 1.5H6A1.5 1.5 0 0 1 4.5 21V4.5A1.5 1.5 0 0 1 6 3z"/>'
        '<path d="M15 3v5h5M8 12h8M8 16h5"/>'
        '</svg>'
    ),
    "ic-calendar-line": (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" '
        'stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">'
        '<rect x="3" y="5" width="18" height="16" rx="2"/>'
        '<path d="M16 3v4M8 3v4M3 10h18"/>'
        '</svg>'
    ),
}


def _hex_to_rgb(h: str) -> tuple[int, int, int]:
    s = h.lstrip("#")
    return int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)


def _draw_icon_png(name: str, out_path: Path, fg_hex: str, bg_hex: str = "EEF4FF", size: int = 128) -> None:
    fg = _hex_to_rgb(fg_hex)
    bg = _hex_to_rgb(bg_hex)
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    pad = 8
    d.rounded_rectangle((pad, pad, size - pad, size - pad), radius=24, fill=(*bg, 255))
    s = size / 24.0
    w = max(4, round(size * 0.065))

    if name == "ic-enterprise-line":
        d.rounded_rectangle((4 * s, 5 * s, 13 * s, 20 * s), radius=4, outline=fg, width=w)
        d.rectangle((13 * s, 10 * s, 20 * s, 20 * s), outline=fg, width=w)
        for yy in (8, 12, 16):
            d.line((7 * s, yy * s, 10 * s, yy * s), fill=fg, width=w)
    elif name == "ic-network-line":
        d.line((7 * s, 12 * s, 17 * s, 7 * s), fill=fg, width=w)
        d.line((7 * s, 12 * s, 17 * s, 17 * s), fill=fg, width=w)
        for cx, cy in ((6.5, 12), (17.5, 6.5), (17.5, 17.5)):
            r = 2.6 * s
            d.ellipse((cx * s - r, cy * s - r, cx * s + r, cy * s + r), fill=(*bg, 255), outline=fg, width=w)
    elif name == "ic-ai-assistant-line":
        d.rounded_rectangle((4.5 * s, 6.5 * s, 19.5 * s, 18.5 * s), radius=12, outline=fg, width=w)
        d.line((12 * s, 3 * s, 12 * s, 6.5 * s), fill=fg, width=w)
        d.ellipse((8.5 * s, 10.5 * s, 10.5 * s, 12.5 * s), fill=fg)
        d.ellipse((13.5 * s, 10.5 * s, 15.5 * s, 12.5 * s), fill=fg)
        d.arc((8.5 * s, 12.5 * s, 15.5 * s, 16.5 * s), start=10, end=170, fill=fg, width=w)
    elif name == "ic-dashboard-line":
        d.rounded_rectangle((4 * s, 4 * s, 11 * s, 11 * s), radius=4, outline=fg, width=w)
        d.rounded_rectangle((13 * s, 4 * s, 20 * s, 9 * s), radius=4, outline=fg, width=w)
        d.rounded_rectangle((13 * s, 11 * s, 20 * s, 20 * s), radius=4, outline=fg, width=w)
        d.rounded_rectangle((4 * s, 13 * s, 11 * s, 20 * s), radius=4, outline=fg, width=w)
    elif name == "ic-contract-line":
        d.rounded_rectangle((5 * s, 4 * s, 19 * s, 20 * s), radius=6, outline=fg, width=w)
        d.line((8 * s, 9 * s, 16 * s, 9 * s), fill=fg, width=w)
        d.line((8 * s, 13 * s, 16 * s, 13 * s), fill=fg, width=w)
        d.line((8 * s, 17 * s, 13 * s, 17 * s), fill=fg, width=w)
    else:
        d.rounded_rectangle((4 * s, 5 * s, 20 * s, 20 * s), radius=6, outline=fg, width=w)
        d.line((4 * s, 10 * s, 20 * s, 10 * s), fill=fg, width=w)
        d.line((8 * s, 3 * s, 8 * s, 7 * s), fill=fg, width=w)
        d.line((16 * s, 3 * s, 16 * s, 7 * s), fill=fg, width=w)

    img.save(out_path, format="PNG")


def _generate_synthetic_scene_images(asset_dir: Path, pal: dict[str, object]) -> None:
    colors = pal["theme_colors_12"]  # type: ignore[index]
    dk2 = _hex_to_rgb(colors["dk2"]["hex"])  # type: ignore[index]
    acc1 = _hex_to_rgb(colors["accent1"]["hex"])  # type: ignore[index]
    acc2 = _hex_to_rgb(colors["accent2"]["hex"])  # type: ignore[index]
    acc3 = _hex_to_rgb(colors["accent3"]["hex"])  # type: ignore[index]

    # 1. Left-image layout synthetic architectural & workspace illustration (1200x900)
    w, h = 1200, 900
    img1 = Image.new("RGB", (w, h), (242, 245, 250))
    d1 = ImageDraw.Draw(img1)
    for y in range(h):
        t = y / h
        r = int(dk2[0] * (1 - t * 0.35) + acc1[0] * (t * 0.35))
        g = int(dk2[1] * (1 - t * 0.35) + acc1[1] * (t * 0.35))
        b = int(dk2[2] * (1 - t * 0.35) + acc1[2] * (t * 0.35))
        d1.line((0, y, w, y), fill=(r, g, b))
    # Architectural modular blocks (fictional member hub)
    d1.rounded_rectangle((90, 120, 1110, 780), radius=28, fill=(255, 255, 255))
    d1.rounded_rectangle((130, 160, 620, 480), radius=18, fill=dk2)
    d1.rounded_rectangle((650, 160, 1070, 310), radius=18, fill=acc1)
    d1.rounded_rectangle((650, 335, 1070, 480), radius=18, fill=acc2)
    d1.rounded_rectangle((130, 510, 430, 740), radius=18, fill=(242, 245, 250), outline=acc1, width=4)
    d1.rounded_rectangle((460, 510, 760, 740), radius=18, fill=(242, 245, 250), outline=acc2, width=4)
    d1.rounded_rectangle((790, 510, 1070, 740), radius=18, fill=(242, 245, 250), outline=acc3, width=4)
    # Connection nodes
    d1.line((280, 625, 610, 625), fill=acc1, width=6)
    d1.line((610, 625, 930, 625), fill=acc2, width=6)
    for cx, c in ((280, acc1), (610, acc2), (930, acc3)):
        d1.ellipse((cx - 26, 625 - 26, cx + 26, 625 + 26), fill=c)
    img1.save(asset_dir / "scene_space_hub.png", format="PNG")

    # 2. Full-bleed hero image (1920x1080)
    fw, fh = 1920, 1080
    img2 = Image.new("RGB", (fw, fh), dk2)
    d2 = ImageDraw.Draw(img2)
    for y in range(fh):
        t = y / fh
        r = int(dk2[0] * (1 - t * 0.5) + 12 * t)
        g = int(dk2[1] * (1 - t * 0.5) + 45 * t)
        b = int(dk2[2] * (1 - t * 0.5) + 115 * t)
        d2.line((0, y, fw, y), fill=(r, g, b))
    # Subtle geometric network rings & architectural skyline silhouette
    for radius, col in ((680, acc1), (500, acc2), (340, acc3)):
        d2.ellipse((1420 - radius, 380 - radius, 1420 + radius, 380 + radius), outline=col, width=4)
    nodes = [(280, 320), (540, 220), (880, 360), (1180, 260), (1420, 380), (1640, 240)]
    for i in range(len(nodes) - 1):
        d2.line((nodes[i][0], nodes[i][1], nodes[i + 1][0], nodes[i + 1][1]), fill=acc2, width=5)
    for idx, (nx, ny) in enumerate(nodes):
        col = [acc1, acc2, acc3][idx % 3]
        d2.ellipse((nx - 18, ny - 18, nx + 18, ny + 18), fill=(255, 255, 255), outline=col, width=5)
    # Architectural columns
    heights = [260, 340, 220, 400, 310, 440, 290, 370]
    for i, bh in enumerate(heights):
        x0 = 140 + i * 210
        d2.rounded_rectangle((x0, fh - bh - 150, x0 + 150, fh - 150), radius=14, fill=(19, 58, 112), outline=acc1, width=2)
    img2.save(asset_dir / "scene_full_bleed.png", format="PNG")


def generate_all_assets() -> Path:
    pal = _palette()
    colors = pal["theme_colors_12"]  # type: ignore[index]
    asset_dir = ROOT / "assets"
    svg_dir = asset_dir / "icons" / "svg"
    png_dir = asset_dir / "icons" / "png"
    img_dir = asset_dir / "images"
    svg_dir.mkdir(parents=True, exist_ok=True)
    png_dir.mkdir(parents=True, exist_ok=True)
    img_dir.mkdir(parents=True, exist_ok=True)

    icon_palette = [
        colors["accent1"]["hex"],  # type: ignore[index]
        colors["accent2"]["hex"],  # type: ignore[index]
        colors["accent4"]["hex"],  # type: ignore[index]
        colors["accent1"]["hex"],  # type: ignore[index]
        colors["accent3"]["hex"],  # type: ignore[index]
        colors["accent2"]["hex"],  # type: ignore[index]
    ]
    for idx, (name, svg) in enumerate(ICON_SVGS.items()):
        (svg_dir / f"{name}.svg").write_text(svg + "\n", encoding="utf-8")
        _draw_icon_png(name, png_dir / f"{name}.png", icon_palette[idx % len(icon_palette)])

    _generate_synthetic_scene_images(img_dir, pal)
    return asset_dir


if __name__ == "__main__":
    out = generate_all_assets()
    print(f"Generated brand icons (6 SVG + 6 PNG) and synthetic scenes -> {out}")
