"""Place labels over a registered north-up Web Mercator basemap, using one transform."""

import math

from lxml import etree
from motion import text
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.util import Pt


def mercator(lat):
    if abs(lat) > 85.051129:
        raise ValueError("Outside Web Mercator latitude range")
    return math.log(math.tan(math.pi / 4 + math.radians(lat) / 2))


class Atlas:
    def __init__(self, bounds, frame):
        west, south, east, north = bounds
        if not (-180 <= west < east <= 180 and south < north):
            raise ValueError("Use ordered bounds without antimeridian crossing")
        self.west, self.east = west, east
        self.bottom, self.top = mercator(south), mercator(north)
        x, y, width, height = frame
        units = min(
            width / math.radians(east - west), height / (self.top - self.bottom)
        )
        self.w = units * math.radians(east - west)
        self.h = units * (self.top - self.bottom)
        self.x = x + (width - self.w) / 2
        self.y = y + (height - self.h) / 2

    def point(self, lon, lat):
        return (
            self.x + self.w * (lon - self.west) / (self.east - self.west),
            self.y + self.h * (self.top - mercator(lat)) / (self.top - self.bottom),
        )

    def place(self, slide, lon, lat, name, face, offset=(8, -12)):
        x, y = self.point(lon, lat)
        if not self.x <= x <= self.x + self.w or not self.y <= y <= self.y + self.h:
            raise ValueError(f"Location out of bounds: {name}")
        dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Pt(x - 3), Pt(y - 3), Pt(6), Pt(6))
        dot.name = "地点·" + name
        dot.fill.solid()
        dot.fill.fore_color.rgb = RGBColor.from_string("A04D3F")
        dot.line.fill.background()
        return dot, text(
            slide,
            "地名·" + name,
            name,
            x + offset[0],
            y + offset[1],
            112,
            28,
            17,
            face,
            "4A392B",
        )

    def route(
        self, slide, coordinates, color="916B35", width=1.4, arrow=False, dashed=False
    ):
        coords = [tuple(round(v * 100) for v in self.point(*p)) for p in coordinates]
        if len(coords) < 2:
            raise ValueError("At least two points")
        path = slide.shapes.build_freeform(*coords[0], scale=127)
        path.add_line_segments(coords[1:], close=False)
        shape = path.convert_to_shape()
        shape.name = "示意连线"
        shape.fill.background()
        shape.line.color.rgb = RGBColor.from_string(color)
        shape.line.width = Pt(width)
        if dashed:
            shape.line.dash_style = MSO_LINE_DASH_STYLE.DASH
        if arrow:
            etree.SubElement(
                shape._element.spPr.get_or_add_ln(),
                qn("a:tailEnd"),
                type="triangle",
                w="sm",
                len="sm",
            )
        return shape
