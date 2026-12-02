"""Editable 960 x 540 pt artwork and native PowerPoint animation primitives."""

import itertools
from bisect import bisect_right
from copy import deepcopy
from io import BytesIO
from pathlib import Path

import numpy as np
import pathops
from fontTools.pens.basePen import BasePen
from fontTools.pens.recordingPen import DecomposingRecordingPen
from fontTools.ttLib import TTFont
from lxml import etree as ET
from PIL import Image
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Pt

ROOT = Path(__file__).resolve().parents[1]
W, H = 960, 540


def rect(slide, name, x, y, width, height, color):
    obj = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, *map(Pt, (x, y, width, height)))
    obj.name = name
    obj.fill.solid()
    obj.fill.fore_color.rgb = RGBColor.from_string(color)
    obj.line.fill.background()
    return obj


def text(slide, name, value, x, y, width, height, size, face, color, centered=False):
    obj = slide.shapes.add_textbox(*map(Pt, (x, y, width, height)))
    obj.name = name
    frame = obj.text_frame
    frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
    frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    frame.word_wrap = False
    for index, line in enumerate(value.splitlines()):
        p = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        p.alignment = PP_ALIGN.CENTER if centered else PP_ALIGN.LEFT
        run = p.add_run()
        run.text = line
        run.font.name = face
        run.font.size = Pt(size)
        run.font.color.rgb = RGBColor.from_string(color)
        rp = run._r.get_or_add_rPr()
        rp.set("lang", "zh-CN")
        ET.SubElement(rp, qn("a:ea"), typeface=face)
    return obj


def picture(slide, name, im, x=0, y=0, width=W, height=H):
    data = BytesIO()
    im.save(data, format="PNG")
    data.seek(0)
    obj = slide.shapes.add_picture(data, *map(Pt, (x, y, width, height)))
    obj.name = name
    return obj


class OutlinePen(BasePen):
    def __init__(self, path, x, y):
        super().__init__(None)
        self.path, self.x, self.y = path, x, y

    def emit(self, op, *points):
        node = ET.SubElement(self.path, qn("a:" + op))
        for x, y in points:
            ET.SubElement(
                node,
                qn("a:pt"),
                x=str(round(1000 * (x - self.x))),
                y=str(round(1000 * (y - self.y))),
            )

    def _moveTo(self, p):
        self.emit("moveTo", p)

    def _lineTo(self, p):
        self.emit("lnTo", p)

    def _curveToOne(self, a, b, c):
        self.emit("cubicBezTo", a, b, c)

    def _qCurveToOne(self, a, b):
        self.emit("quadBezTo", a, b)

    def _closePath(self):
        self.emit("close")

    def _endPath(self):
        pass


def polygon(points):
    path = pathops.Path()
    path.moveTo(*points[0])
    for point in points[1:]:
        path.lineTo(*point)
    path.close()
    return path


def box(x1, y1, x2, y2):
    return polygon([(x1, y1), (x2, y1), (x2, y2), (x1, y2)])


def vector(slide, name, outline, color):
    x0, y0, x1, y1 = outline.bounds
    obj = rect(slide, name, x0, y0, x1 - x0, y1 - y0, color)
    props = obj._element.spPr
    geom = ET.Element(qn("a:custGeom"))
    for key in ["avLst", "gdLst", "ahLst", "cxnLst"]:
        ET.SubElement(geom, qn("a:" + key))
    ET.SubElement(geom, qn("a:rect"), l="l", t="t", r="r", b="b")
    plist = ET.SubElement(geom, qn("a:pathLst"))
    path = ET.SubElement(
        plist,
        qn("a:path"),
        w=str(round((x1 - x0) * 1000)),
        h=str(round((y1 - y0) * 1000)),
        stroke="0",
    )
    outline.draw(OutlinePen(path, x0, y0))
    props.replace(props.find(qn("a:prstGeom")), geom)
    return obj


def lettering(word, fontfile, frame, tracking=0.015):
    """Latin display lettering / digits only. Return a union of outlines in slide points."""
    x, y, width, height = frame
    outlines = pathops.Path()
    with TTFont(fontfile) as font:
        gs, cmap = font.getGlyphSet(), font.getBestCmap()
        pos = 0
        for char in word:
            if ord(char) not in cmap:
                raise ValueError(f"No glyph for {char!r} in {fontfile}")
            g = gs[cmap[ord(char)]]
            glyph = pathops.Path()
            recording = DecomposingRecordingPen(gs)
            g.draw(recording)
            recording.replay(glyph.getPen())
            outlines.addPath(glyph.transform(1, 0, 0, -1, pos, 0))
            pos += g.width + font["head"].unitsPerEm * tracking
    outlines = pathops.simplify(outlines)
    x0, y0, x1, y1 = outlines.bounds
    scale = min(width / (x1 - x0), height / (y1 - y0))
    left = x + (width - (x1 - x0) * scale) / 2
    top = y + (height - (y1 - y0) * scale) / 2
    return outlines.transform(scale, 0, 0, scale, left - x0 * scale, top - y0 * scale)


def split_number(slide, number, font, frame, colors, axis="vertical"):
    outline = lettering(str(number), font, frame)
    x0, y0, x1, y1 = outline.bounds
    midx, midy = (x0 + x1) / 2, (y0 + y1) / 2
    if axis == "vertical":
        region = polygon(
            [
                (x0 - 2, y0 - 2),
                (midx + 10, y0 - 2),
                (midx - 10, y1 + 2),
                (x0 - 2, y1 + 2),
            ]
        )
    else:
        region = polygon(
            [(x0 - 2, y0 - 2), (x1 + 2, y0 - 2), (x1 + 2, midy + 8), (x0 - 2, midy - 8)]
        )
    ops = [pathops.PathOp.INTERSECTION, pathops.PathOp.DIFFERENCE]
    return [
        vector(
            slide, f"数字{number}·{i + 1}", pathops.op(outline, region, op), colors[i]
        )
        for i, op in enumerate(ops)
    ]


def shutters(slide, word, font, color):
    outline = lettering(word, font, (78, 155, 804, 203))
    shapes = []
    # Fractional display scaling can expose an antialiased seam. Clip both pieces from
    # the SAME master stencil and overlap only their ink, never independent letter crops.
    for name, plate in [
        ("上幕", box(0, 0, W, 271)),
        ("下幕", box(0, 269, W, H)),
        ("定格字模", box(0, 0, W, H)),
    ]:
        shapes.append(
            vector(
                slide,
                name,
                pathops.op(plate, outline, pathops.PathOp.DIFFERENCE),
                color,
            )
        )
    return shapes


def sunlight(slide, origin):
    """Source is in normalized coordinates AFTER crop. Four spatially staggered PNGs."""
    pw, ph = 1440, 810
    y, x = np.mgrid[:ph, :pw].astype("float32")
    dx, dy = x - origin[0] * pw, y - origin[1] * ph
    depth = np.maximum(dy, 0)
    halo = 0.54 * np.exp(-0.5 * ((dx / 44) ** 2 + (dy / 24) ** 2))
    beam = np.zeros_like(x)
    for slope, width, weight in [
        (-0.73, 0.067, 0.44),
        (-0.44, 0.076, 0.57),
        (-0.19, 0.04, 0.23),
        (0.24, 0.07, 0.38),
        (0.55, 0.055, 0.34),
    ]:
        beam += weight * np.exp(
            -0.5 * ((dx - slope * depth) / (3 + depth * width)) ** 2
        )
    beam *= np.clip((dy + 4) / 18, 0, 1) * np.exp(-((depth / 245) ** 1.45))
    bands = np.stack(
        [
            np.exp(-0.5 * ((depth - c) / s) ** 2)
            for c, s in [(40, 53), (134, 70), (280, 106)]
        ]
    )
    bands /= np.maximum(bands.sum(axis=0), 1e-12)
    result = []
    for n, alpha in enumerate([halo, *(beam * bands)]):
        mask = Image.fromarray(np.uint8(np.clip(alpha * 255, 0, 235)))
        bbox = mask.getbbox()
        if not bbox:
            continue
        img = Image.new("RGBA", mask.size, (255, 224, 162, 0))
        img.putalpha(mask)
        l, t, r, b = bbox
        result.append(
            picture(
                slide,
                f"晨光·{n}",
                img.crop(bbox),
                W * l / pw,
                H * t / ph,
                W * (r - l) / pw,
                H * (b - t) / ph,
            )
        )
    return result


def animate(slide, cues, clicks=()):
    """New blank-slide timeline. Cues are (shape, kind, start_ms, duration_ms).
    Append only to a slide without an existing timeline, never replace its original cues."""
    if slide._element.find(qn("p:timing")) is not None:
        raise ValueError("Existing timeline: merge cues into its original clock group.")
    asset = ROOT / "assets" / "motion"
    timing = ET.parse(str(asset / "automatic.xml")).getroot()
    group = next(t for t in timing.iter(qn("p:cTn")) if t.get("id") == "4").find(
        qn("p:childTnLst")
    )
    ids = itertools.count(5)
    # Each click gets its own main-sequence child. Delays within it restart at zero.
    if list(clicks) != sorted(set(clicks)) or any(t <= 0 for t in clicks):
        raise ValueError("Click start times must be positive, increasing and unique")
    groups = [group]
    occurred = set()
    auto = group.getparent().getparent().getparent().getparent().getparent()
    for threshold in clicks:
        section = deepcopy(auto)
        holder = section.find(qn("p:cTn"))
        first = holder.find(qn("p:stCondLst"))
        for cond in list(first):
            if cond.get("evt"):
                first.remove(cond)
        for node in section.iter(qn("p:cTn")):
            node.set("id", str(next(ids)))
        groups.append(
            next(node for node in section.iter(qn("p:childTnLst")) if not len(node))
        )
        auto.getparent().append(section)
    starts = {
        "left": ("8", "0-#ppt_w/2", "#ppt_y"),
        "right": ("2", "1+#ppt_w/2", "#ppt_y"),
        "up": ("1", "#ppt_x", "0-#ppt_h/2"),
        "down": ("4", "#ppt_x", "1+#ppt_h/2"),
    }
    for shape, kind, start, duration in cues:
        if start < 0 or duration <= 0:
            raise ValueError("Invalid cue time")
        index = bisect_right(clicks, start)
        group = groups[index]
        first_on_click = index > 0 and index not in occurred
        if index:
            start -= clicks[index - 1]
        occurred.add(index)
        template = {"fade": "fade.xml", "exit-left": "exit-left.xml"}.get(
            kind, "fly.xml"
        )
        action = ET.parse(str(asset / template)).getroot()
        root = action.find(qn("p:cTn"))
        if first_on_click:
            root.set("nodeType", "clickEffect")
        root.find(".//" + qn("p:cond")).set("delay", str(start))
        for node in action.iter(qn("p:cTn")):
            node.set("id", str(next(ids)))
            if node.get("dur") not in (None, "1"):
                node.set("dur", str(duration))
            if kind == "exit-left" and node.get("dur") == "1":
                node.find(".//" + qn("p:cond")).set("delay", str(duration - 1))
        for target in action.iter(qn("p:spTgt")):
            target.set("spid", str(shape.shape_id))
        if kind in starts:
            subtype, px, py = starts[kind]
            root.set("presetSubtype", subtype)
            for anim, val in zip(action.iter(qn("p:anim")), [px, py]):
                next(anim.iter(qn("p:strVal"))).set("val", val)
        if kind not in {*starts, "fade", "exit-left"}:
            raise ValueError(f"Unknown effect {kind}")
        group.append(action)
    if any(i not in occurred for i in range(1, len(groups))):
        raise ValueError("Empty click group")
    slide._element.insert_element_before(timing, "p:extLst")
