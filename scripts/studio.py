"""Build a working field sample. Run --help for artwork, type and staging options."""

import argparse
from pathlib import Path

import numpy as np
from atlas import Atlas
from motion import (
    H,
    W,
    animate,
    picture,
    polygon,
    rect,
    shutters,
    split_number,
    sunlight,
    text,
    vector,
)
from PIL import Image, ImageOps
from pptx import Presentation
from pptx.util import Pt


def landscape(origin):
    """Original paper-cut study; coordinate system also drives the ray origin."""
    width, height = 1600, 900
    yy, xx = np.mgrid[0:height, 0:width]
    u, v = xx / width, yy / height
    sx, sy = origin
    glow = np.exp(-(((u - sx) / 0.42) ** 2) - ((v - sy) / 0.46) ** 2)
    low = np.array([186, 180, 161])
    high = np.array([249, 231, 191])
    rgb = low + (high - low) * glow[..., None]
    disk = (u - sx) ** 2 + ((v - sy) * height / width) ** 2 < 0.021**2
    rgb[disk] = [255, 240, 194]
    rng = np.random.default_rng(217)
    for i, color in enumerate(
        ["C6BA9D", "AEA991", "949982", "737F70", "576B60", "41584E", "2B433C"]
    ):
        profile = (
            0.36
            + 0.084 * i
            + 0.071 * np.sin(u[0] * 8 + i * 0.84)
            + 0.037 * np.cos(u[0] * 21 + i * 1.52)
        )
        profile += np.interp(u[0], np.linspace(0, 1, 55), rng.normal(0, 0.009, 55))
        depth = v - profile[None, :]
        opacity = np.clip(depth * height + 1, 0, 1)
        rock = np.array(list(bytes.fromhex(color)))
        haze = np.exp(-np.maximum(depth, 0) / 0.10) * 0.24
        layer = rock + (np.array([230, 217, 183]) - rock) * haze[..., None]
        rgb = rgb * (1 - opacity[..., None]) + layer * opacity[..., None]
    # Fixed fine grain gives the flat colour bands a paper surface.
    rgb += rng.normal(0, 0.9, (height, width, 1))
    return Image.fromarray(np.clip(rgb, 0, 255).astype("uint8"))


def demo(args):
    prs = Presentation()
    prs.slide_width = Pt(W)
    prs.slide_height = Pt(H)
    prs.core_properties.author = "Cinematic History Slides"
    prs.core_properties.last_modified_by = "Cinematic History Slides"
    prs.core_properties.comments = "Editable history presentation."

    def page():
        return prs.slides.add_slide(prs.slide_layouts[6])

    art = (
        landscape(args.sun)
        if args.image is None
        else ImageOps.fit(Image.open(args.image).convert("RGB"), (1600, 900))
    )
    song, kai = args.body, args.title
    ivory = "F1E8D3"
    ink = "263E36"
    red = "995141"
    mute = "68523D"
    gold = "BEA06B"

    def label(s, name, value, frame, size, face, clr, center=False):
        return text(s, name, value, *frame, size, face, clr, center)

    # Cover: three ridges mask the left of a static landscape; a second clean plate
    # softly retires them. Type stays above the plate.
    s = page()
    picture(s, "底图", art)
    cues = []
    for i, color in enumerate(["A49270", "766B50", "4A5041"]):
        points = [
            (0, 0),
            (620 - i * 64, 0),
            (590 - i * 64, 68),
            (642 - i * 64, 137),
            (546 - i * 64, 246),
            (489 - i * 64, 322),
            (513 - i * 64, 442),
            (423 - i * 64, 540),
            (0, 540),
        ]
        o = vector(s, "山影" + str(i + 1), polygon(points), color)
        cues.append((o, "exit-left", 450 + (2 - i) * 150, 1150))
    landing = picture(s, "山影落版", art)
    cues.append((landing, "fade", 1730, 920))
    # Paper field is sized to the editorial column, not the full canvas.
    plate = rect(s, "标题纸", 0, 0, 348, H, ivory)
    cues.append((plate, "fade", 1720, 840))
    for name, value, frame, size, face, clr in [
        ("题签", "光影习作", (39, 62, 220, 27), 16, song, red),
        ("题名", "山河\n入画", (34, 132, 292, 213), 74, kai, ink),
        ("副题", "历史叙事的构图与放映", (41, 390, 285, 40), 20, song, mute),
    ]:
        cues.append((label(s, name, value, frame, size, face, clr), "fade", 1960, 870))
    animate(s, cues)

    s = page()
    rect(s, "纸面", 0, 0, W, H, ivory)
    label(s, "题", "地点之间", (40, 35, 290, 70), 48, kai, ink)
    label(s, "副题", "先读空间关系，再读解释。", (42, 110, 380, 35), 19, song, mute)
    at = Atlas((101.5, 29, 115, 36.5), (50, 161, 530, 335))
    rect(s, "定位图底", at.x, at.y, at.w, at.h, "E3D5B8")
    for lat in (30, 32, 34, 36):
        at.route(s, [(101.5, lat), (115, lat)], "BCAD92", 0.55)
    for lon in (102, 106, 110, 114):
        at.route(s, [(lon, 29), (lon, 36.5)], "BCAD92", 0.55)
    # Modern place anchors for a projection exercise, not evidence of an ancient boundary.
    cues = []
    for i, (name, lon, lat) in enumerate(
        [("成都", 104.07, 30.67), ("西安", 108.94, 34.34), ("襄阳", 112.14, 32.04)]
    ):
        dot, txt = at.place(s, lon, lat, name, song)
        for obj in [dot, txt]:
            cues.append((obj, "fade", 250 + i * 420, 650))
    label(
        s,
        "图注",
        "今城市中心概位 · Web Mercator 定位练习",
        (54, 493, 515, 28),
        13,
        song,
        mute,
    )
    label(s, "问题", "怎样读一张图？", (624, 164, 303, 44), 27, kai, ink)
    label(
        s,
        "解说",
        "先找到三个地点。\n让标记锚定经纬度，\n把文字让到地形外侧。",
        (627, 226, 300, 118),
        21,
        song,
        mute,
    )
    label(s, "结语", "位置是证据，颜色是解释。", (627, 382, 310, 65), 20, kai, red)
    animate(s, cues)

    s = page()
    rect(s, "纸面", 0, 0, W, H, ivory)
    label(s, "题", "山形随视点而变", (39, 35, 780, 73), 45, kai, ink)
    label(
        s,
        "题注",
        "同一幅图，依次读远山、山脊和谷地。",
        (42, 118, 820, 38),
        20,
        song,
        mute,
    )
    cues = []
    for j, (name, x, width, y, h, crop) in enumerate(
        [
            ("远山", 38, 352, 197, 220, (0, 140, 870, 620)),
            ("山脊", 400, 262, 172, 245, (320, 275, 1090, 895)),
            ("谷地", 672, 250, 219, 198, (820, 350, 1570, 894)),
        ]
    ):
        tile = ImageOps.fit(art.crop(crop), (int(width * 2), int(h * 2)))
        obj = picture(s, name, tile, x, y, width, h)
        title = label(s, "分镜题" + name, name, (x, 431, width, 40), 25, kai, ink)
        cues.extend([(obj, "fade", j * 480, 840), (title, "fade", j * 480 + 180, 690)])
    animate(s, cues)

    s = page()
    picture(s, "晨景", art)
    cues = []
    rays = sunlight(s, args.sun)
    for ray, start, dur in zip(rays, [0, 160, 460, 800], [1250, 1300, 1500, 1650]):
        cues.append((ray, "fade", start, dur))
    digit = split_number(
        s, args.number, args.font, (38, 44, 268, 442), ("485F51", "647A67"), args.axis
    )
    dirs = ["left", "right"] if args.axis == "vertical" else ["up", "down"]
    cues.extend((shape, direction, 130, 1320) for shape, direction in zip(digit, dirs))
    title = label(s, "章题", "向光而行", (333, 128, 500, 88), 58, kai, ink)
    cues.append((title, "fade", 390, 950))
    final = picture(s, "落版山水", art)
    cues.append((final, "fade", 2750, 1060))
    panel = rect(s, "落版纸", 0, 0, 343, H, ivory)
    cues.append((panel, "fade", 2830, 1000))
    finaltitle = label(s, "结题", "晨光入山", (33, 148, 285, 84), 46, kai, ink)
    line = label(
        s,
        "结句",
        "光从云隙穿过，\n再慢慢照亮山谷。",
        (37, 265, 270, 88),
        23,
        song,
        mute,
    )
    cues.extend([(finaltitle, "fade", 3100, 880), (line, "fade", 3260, 880)])
    animate(s, cues)

    s = page()
    picture(s, "全景", art)
    intro = label(s, "行书题", "鉴往知来", (120, 172, 720, 125), 75, kai, ink, True)
    sub = label(
        s, "辅助语", "谋定而后动 · 审势而后行", (170, 280, 620, 55), 23, song, ink, True
    )
    clean = picture(s, "清景", art)
    top, bottom, end = shutters(s, args.word, args.font, ink)
    footer = label(
        s, "结束语", "汇报完毕 · 敬请指正", (170, 470, 620, 30), 16, song, ivory, True
    )
    animate(
        s,
        [
            (intro, "fade", 200, 720),
            (sub, "fade", 410, 740),
            (clean, "fade", 2520, 520),
            (top, "up", 2520, 1780),
            (bottom, "down", 2520, 1780),
            (end, "fade", 4040, 260),
            (footer, "fade", 3720, 580),
        ],
    )
    args.out.parent.mkdir(parents=True, exist_ok=True)
    with args.out.open("xb") as f:
        prs.save(f)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("out", type=Path)
    parser.add_argument(
        "--font",
        required=True,
        type=Path,
        help="Local single-face TTF/OTF for outlines; rights must cover use.",
    )
    parser.add_argument(
        "--image", type=Path, help="Optional artwork; center-cropped to 16:9."
    )
    parser.add_argument(
        "--sun", nargs=2, type=float, default=(0.72, 0.25), metavar=("X", "Y")
    )
    parser.add_argument("--title", default="STXingkai")
    parser.add_argument("--body", default="SimSun")
    parser.add_argument("--number", type=int, default=8)
    parser.add_argument("--word", default="THANKS")
    parser.add_argument(
        "--axis", choices=["vertical", "horizontal"], default="horizontal"
    )
    a = parser.parse_args()
    if not all(0 <= v <= 1 for v in a.sun):
        parser.error("Sun coordinates must be in [0,1]")
    if not a.word.strip():
        parser.error("Set a visible display word")
    demo(a)
