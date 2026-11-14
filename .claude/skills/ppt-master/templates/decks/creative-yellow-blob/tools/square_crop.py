#!/usr/bin/env python3
"""
PPT Master - Square Crop For Circle Masks

Cuts a square image whose subject stays inside the circle a round mask inscribes.
`preserveAspectRatio="slice"` centres on the image, not on the subject, so a 3:2 photo
dropped into a circle usually shows background with the people sliced off at the rim.
Even a centred square cuts the top of a head, because the usable area is the inscribed
circle rather than the square. This places the subject so that at head height the circle
is still wider than it, and fills what is missing with the photo's own corner colour,
which is invisible on the flat backgrounds AI image tools produce.

Usage:
    python3 square_crop.py <in.png> <out.png> --subject x0,y0,x1,y1 --head <y> [options]

Examples:
    python3 square_crop.py images/family.png images/family_sq.png --subject 950,460,1500,1024 --head 460
    python3 square_crop.py images/dad.png images/dad_sq.png --subject 560,95,1010,850 --head 95 --pad 1.45

Options:
    --subject  subject box in source pixels (required)
    --head     y of the top of the heads, in source pixels (required)
    --pad      side = pad x the larger subject dimension (default 1.30; raise it if a head still grazes the rim)
    --size     output side in pixels (default 900)

Dependencies:
    Pillow
"""

import argparse
import sys
from typing import Tuple

from PIL import Image

HEAD_FRACTION = 0.18          # heads sit this far down the square; there the inscribed circle is 0.77 x side


def square_crop(
    source: str,
    output: str,
    subject: Tuple[int, int, int, int],
    head: int,
    pad: float = 1.30,
    size: int = 900,
) -> Tuple[int, int, int]:
    """Write the square crop and return the (side, left, top) actually used, in source pixels."""
    image = Image.open(source).convert("RGB")
    x0, y0, x1, y1 = subject
    side = int(round(max(x1 - x0, y1 - y0) * pad))
    left = (x0 + x1) // 2 - side // 2
    top = int(round(head - HEAD_FRACTION * side))

    canvas = Image.new("RGB", (side, side), image.getpixel((4, 4)))
    canvas.paste(image, (-left, -top))
    canvas.resize((size, size), Image.LANCZOS).save(output)
    return side, left, top


def parse_box(text: str) -> Tuple[int, int, int, int]:
    parts = text.split(",")
    if len(parts) != 4:
        raise argparse.ArgumentTypeError("--subject needs four integers: x0,y0,x1,y1")
    try:
        x0, y0, x1, y1 = (int(p) for p in parts)
    except ValueError:
        raise argparse.ArgumentTypeError("--subject values must be integers")
    if x1 <= x0 or y1 <= y0:
        raise argparse.ArgumentTypeError("--subject must read x0,y0,x1,y1 with x1 > x0 and y1 > y0")
    return x0, y0, x1, y1


def main() -> int:
    parser = argparse.ArgumentParser(description="Square crop that keeps the subject inside a circle mask.")
    parser.add_argument("source")
    parser.add_argument("output")
    parser.add_argument("--subject", required=True, type=parse_box, help="x0,y0,x1,y1 in source pixels")
    parser.add_argument("--head", required=True, type=int, help="y of the top of the heads")
    parser.add_argument("--pad", type=float, default=1.30)
    parser.add_argument("--size", type=int, default=900)
    args = parser.parse_args()

    side, left, top = square_crop(args.source, args.output, args.subject, args.head, args.pad, args.size)
    print(f"side={side} left={left} top={top} -> {args.output}")
    return 0


def _self_check() -> None:
    """A 1536x1024 source with the subject on the right must pad above and keep the heads inside."""
    import tempfile
    from pathlib import Path

    with tempfile.TemporaryDirectory() as tmp:
        src = Path(tmp) / "in.png"
        dst = Path(tmp) / "out.png"
        Image.new("RGB", (1536, 1024), (240, 244, 248)).save(src)

        side, left, top = square_crop(str(src), str(dst), (950, 460, 1500, 1024), 460)
        assert side == int(round(564 * 1.30)), side
        assert top == int(round(460 - HEAD_FRACTION * side)), top
        assert left == 1225 - side // 2, left
        # the heads must clear the inscribed circle: at their height it is wider than the subject
        head_offset = abs((head_y := HEAD_FRACTION * side) - side / 2)
        half_width = (side / 2) ** 2 - head_offset ** 2
        assert half_width > 0 and 2 * half_width ** 0.5 >= (1500 - 950), (head_y, half_width)
        assert Image.open(dst).size == (900, 900)
    print("square_crop self-check ok")


if __name__ == "__main__":
    if "--self-check" in sys.argv:
        _self_check()
    else:
        sys.exit(main())
