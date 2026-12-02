"""Build new content pages from a UTF-8 scene manifest. Keeps copy editable and fails on overflow."""

import argparse
import json
import re
from pathlib import Path

from atlas import Atlas
from motion import H, W, animate, picture, rect, text
from PIL import Image, ImageFont, ImageOps
from pptx import Presentation
from pptx.util import Pt


def wrap(value, w, size, font):
    measure = ImageFont.truetype(str(font), round(size * 3))
    limit = w * 3
    lines = []
    for paragraph in value.split("\n"):
        current = ""
        for token in re.findall(r"[A-Za-z0-9]+(?:[.’'-][A-Za-z0-9]+)*|.", paragraph):
            if measure.getlength(token) > limit:
                raise ValueError("Unbreakable token exceeds column")
            if current and measure.getlength(current + token) > limit:
                if token in "，。！？、）》】；：”" and len(current) > 1:
                    lines.append(current[:-1])
                    current = current[-1:]
                else:
                    lines.append(current)
                    current = ""
            current += token
        lines.append(current)
    return lines


def compose(manifest, out, font, palette_file=None):
    spec = json.loads(manifest.read_text(encoding="utf-8-sig"))
    root = manifest.parent
    faces = spec["fonts"]
    pal = spec["palette"].copy()
    if palette_file:
        overrides = json.loads(palette_file.read_text(encoding="utf-8-sig"))
        if not isinstance(overrides, dict) or set(overrides) - set(pal):
            raise ValueError("Palette overrides must use existing manifest color roles")
        if any(
            not isinstance(color, str) or not re.fullmatch(r"[0-9A-Fa-f]{6}", color)
            for color in overrides.values()
        ):
            raise ValueError("Palette colors must be six hexadecimal digits")
        pal.update(overrides)
    prs = Presentation()
    prs.slide_width = Pt(W)
    prs.slide_height = Pt(H)
    prs.core_properties.author = "Cinematic History Slides"
    prs.core_properties.last_modified_by = "Cinematic History Slides"
    prs.core_properties.comments = "Editable history presentation."
    for page_no, data in enumerate(spec["pages"], 1):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        kind = data["layout"]
        cues = []

        def copy(name, value, x, y, w, h, size, role="body", color="ink", delay=0):
            lines = wrap(value, w - 5, size, font)
            if len(lines) * size * 1.2 > h + 1:
                raise ValueError(
                    f"Page {page_no}, {name}: {len(lines)} lines exceed {h} pt. Reallocate space."
                )
            obj = text(
                s, name, "\n".join(lines), x, y, w, h, size, faces[role], pal[color]
            )
            cues.append((obj, "fade", delay, 720))

        def art(name, file, x, y, w, h, delay):
            with Image.open(root / file) as im:
                img = ImageOps.fit(
                    ImageOps.exif_transpose(im).convert("RGB"),
                    (round(w * 2), round(h * 2)),
                )
            cues.append((picture(s, name, img, x, y, w, h), "fade", delay, 950))

        def node(items, i, x, y, w, h, delay):
            item = items[i]
            copy(
                f"节点题{i + 1}",
                item["title"],
                x,
                y,
                w,
                33,
                22,
                "title",
                "accent",
                delay,
            )
            copy(
                f"节点文{i + 1}",
                item["text"],
                x,
                y + 36,
                w,
                h - 36,
                data.get("body_pt", 17),
                delay=delay + 120,
            )

        rect(s, "纸面", 0, 0, W, H, pal["paper"])
        copy("题名", data["title"], 29, 12, 900, 58, 39, "title", "ink")
        if data.get("lead"):
            copy("导语", data["lead"], 31, 75, 898, 35, 17, delay=100)
        items = data["items"]
        if kind in ("portrait", "judgment"):
            if len(items) != 3:
                raise ValueError(f"{kind} takes three sections")
            if kind == "portrait":
                art("会面场景", data["image"], 30, 118, 390, 332, 100)
            else:
                draw_map(s, data["map"], root, (28, 117, 465, 326), faces, pal)
            x = 445 if kind == "portrait" else 512
            for i in range(3):
                node(items, i, x, 117 + i * 111, 928 - x, 108, 390 + i * 360)
        elif kind == "blueprint":
            draw_map(s, data["map"], root, (26, 110, 908, 224), faces, pal)
            if len(items) != 4:
                raise ValueError("blueprint takes four modules")
            for i in range(4):
                node(items, i, 28 + i * 231, 340, 211, 112, 600 + i * 210)
        elif kind in ("frieze", "spine"):
            if len(items) != 4:
                raise ValueError("Use four dated events")
            if kind == "frieze":
                widths = [246, 197, 246, 191]
                x = 28
                for i, (item, width) in enumerate(zip(items, widths)):
                    dy = [12, 0, 19, 5][i]
                    art(
                        item["title"] + "图",
                        item["image"],
                        x,
                        114 + dy,
                        width,
                        143 - dy,
                        180 + i * 310,
                    )
                    node(items, i, x, 272, width, 174, 410 + i * 310)
                    x += width + 9
            else:
                for i, item in enumerate(items):
                    y = 111 + 86 * i
                    art(
                        item["title"] + "图",
                        item["image"],
                        31,
                        y,
                        163,
                        77,
                        150 + i * 330,
                    )
                    copy(
                        "纪年" + str(i),
                        item["title"],
                        212,
                        y,
                        159,
                        74,
                        21,
                        "title",
                        "accent",
                        250 + i * 330,
                    )
                    copy(
                        "记事" + str(i),
                        item["text"],
                        381,
                        y,
                        548,
                        77,
                        data.get("body_pt", 17),
                        delay=330 + i * 330,
                    )
        elif kind == "turning":
            if len(items) != 3:
                raise ValueError("Use three connected analytical observations")
            art("中心事件", data["image"], 232, 120, 488, 244, 130)
            node(items, 0, 26, 137, 190, 227, 460)
            node(items, 1, 741, 151, 190, 212, 720)
            copy(
                "后果题",
                items[2]["title"],
                232,
                368,
                480,
                31,
                22,
                "title",
                "accent",
                1030,
            )
            copy(
                "后果",
                items[2]["text"],
                232,
                405,
                480,
                48,
                data.get("body_pt", 17),
                delay=1160,
            )
        elif kind == "reflection":
            if len(items) != 4:
                raise ValueError("Use four insights")
            art("山水主视觉", data["image"], 268, 124, 409, 311, 0)
            for i, (x, y) in enumerate([(30, 122), (704, 153), (30, 301), (704, 320)]):
                node(items, i, x, y, 226, 135, 410 + i * 290)
        else:
            raise ValueError(f"Unknown layout {kind}")
        if data.get("ending"):
            rect(s, "结论衬底", 0, 467, W, 73, pal["band"])
            copy("结论", data["ending"], 32, 474, 895, 58, 20, "title", "paper", 2240)
        animate(s, sorted(cues, key=lambda cue: cue[2]), data.get("clicks", []))
    with out.open("xb") as f:
        prs.save(f)


def draw_map(s, config, root, frame, faces, pal):
    if config.get("projection") != "EPSG:3857":
        raise ValueError("Supply a north-up EPSG:3857 image and its lon/lat bounds")
    a = Atlas(config["bounds"], frame)
    if config.get("image"):
        with Image.open(root / config["image"]) as im:
            if abs((im.width / im.height) / (a.w / a.h) - 1) > 0.02:
                raise ValueError("Basemap aspect differs from projected extent")
            picture(s, "地图底图", im.convert("RGB"), a.x, a.y, a.w, a.h)
    else:
        rect(s, "定位图纸", a.x, a.y, a.w, a.h, pal["map"])
    for item in config.get("routes", []):
        a.route(
            s,
            item["coordinates"],
            item.get("color", "916B35"),
            item.get("width", 1.4),
            item.get("arrow", False),
            item.get("dashed", False),
        )
    for location in config["places"]:
        a.place(
            s,
            location["lon"],
            location["lat"],
            location["name"],
            faces["body"],
            location.get("offset", (7, -13)),
        )


if __name__ == "__main__":
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("manifest", type=Path)
    p.add_argument("out", type=Path)
    p.add_argument(
        "--measure-font",
        type=Path,
        required=True,
        help="Local body font file; proof actual title and body in the target player.",
    )
    p.add_argument(
        "--palette-file",
        type=Path,
        help="Override the manifest color roles with a JSON palette.",
    )
    a = p.parse_args()
    compose(a.manifest, a.out, a.measure_font, a.palette_file)
