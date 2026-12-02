"""Sample timestamps with FFmpeg, in an inclusive start..end interval (seconds)."""

import argparse
import shutil
import subprocess
from io import BytesIO
from pathlib import Path

from PIL import Image, ImageDraw


def contact_sheet(video, start, end, count, out, ffmpeg):
    if not 0 <= start < end or not 2 <= count <= 40:
        raise ValueError("Check interval and sample count (2–40)")
    columns = min(4, count)
    tw, th = 360, 203
    sheet = Image.new(
        "RGB", (columns * tw, ((count + columns - 1) // columns) * (th + 24)), "#EEE6D4"
    )
    for i in range(count):
        t = start + (end - start) * i / (count - 1)
        frame = subprocess.check_output(
            [
                ffmpeg,
                "-v",
                "error",
                "-ss",
                f"{t:.4f}",
                "-i",
                str(video),
                "-frames:v",
                "1",
                "-vf",
                f"scale={tw}:{th}:force_original_aspect_ratio=decrease",
                "-f",
                "image2pipe",
                "-vcodec",
                "png",
                "-",
            ]
        )
        if not frame:
            raise ValueError(f"No frame at {t:.3f}s; end before the last timestamp.")
        im = Image.open(BytesIO(frame)).convert("RGB")
        x = (i % columns) * tw
        y = (i // columns) * (th + 24)
        sheet.paste(im, (x + (tw - im.width) // 2, y + (th - im.height) // 2))
        ImageDraw.Draw(sheet).text((x + 8, y + th + 4), f"{t:.3f} s", fill="#574739")
    with out.open("xb") as f:
        sheet.save(f, "JPEG", quality=92)


if __name__ == "__main__":
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("video", type=Path)
    p.add_argument("out", type=Path)
    p.add_argument("--start", required=True, type=float)
    p.add_argument("--end", required=True, type=float)
    p.add_argument("--count", type=int, default=12)
    p.add_argument("--ffmpeg", default=shutil.which("ffmpeg"))
    a = p.parse_args()
    if not a.ffmpeg:
        p.error("Install FFmpeg or pass --ffmpeg with the executable path.")
    contact_sheet(a.video, a.start, a.end, a.count, a.out, a.ffmpeg)
