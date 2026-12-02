"""Selective shadow lift and restrained split toning; preserves resolution and alpha."""

import argparse
from pathlib import Path

import numpy as np
from PIL import Image, ImageOps

LOOKS = {
    "paper": ("766754", "FBF2DE", 0.33, 0.45),
    "bronze": ("564536", "F6E2B6", 0.23, 0.50),
    "mineral": ("354D43", "EFE2C6", 0.18, 0.48),
    "cinnabar": ("6E4438", "F2E2C5", 0.24, 0.46),
}


def hexrgb(s):
    return np.array(list(bytes.fromhex(s)), dtype=float)


def grade(image, look, strength, protect):
    im = ImageOps.exif_transpose(image).convert("RGBA")
    rgba = np.array(im)
    rgb = rgba[:, :, :3].astype(float)
    Y = rgb @ np.array([0.299, 0.587, 0.114]) / 255
    lo, hi, lift, chroma = LOOKS[look]
    # Lift the toe of the luminance curve without clipping paper highlights.
    t = np.clip(Y + lift * Y * (1 - Y), 0, 1)
    paint = hexrgb(lo) + (hexrgb(hi) - hexrgb(lo)) * t[..., None]
    paint += chroma * (rgb - 255 * Y[..., None])
    mask = np.full(Y.shape, strength)
    h, w = Y.shape
    yy, xx = np.ogrid[:h, :w]
    for x, y, rx, ry in protect:
        if not (0 <= x <= 1 and 0 <= y <= 1 and rx > 0 and ry > 0):
            raise ValueError("Invalid protection ellipse")
        mask *= 1 - 0.92 * np.exp(
            -2 * ((xx / w - x) / rx) ** 2 - 2 * ((yy / h - y) / ry) ** 2
        )
    rgba[:, :, :3] = (
        np.clip(rgb + (paint - rgb) * mask[..., None], 0, 255).round().astype("uint8")
    )
    return Image.fromarray(rgba)


if __name__ == "__main__":
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("image", type=Path)
    p.add_argument("out", type=Path, help="New PNG path")
    p.add_argument("--look", choices=LOOKS, default="paper")
    p.add_argument("--strength", type=float, default=0.65)
    p.add_argument(
        "--protect",
        nargs=4,
        type=float,
        action="append",
        default=[],
        metavar=("X", "Y", "RX", "RY"),
    )
    a = p.parse_args()
    if not 0 <= a.strength <= 1 or a.out.suffix.lower() != ".png":
        p.error("Use PNG output and strength in [0,1]")
    with Image.open(a.image) as img:
        result = grade(img, a.look, a.strength, a.protect)
    with a.out.open("xb") as f:
        result.save(f, "PNG")
