#!/usr/bin/env python3
"""Process the documentation screenshots of an Excel run (#616) into docs/assets.

tools/Take-SACCR-Screenshots.ps1 pictures the sheets of the documentation on the self-hosted
Windows runner, through the Excel quick check workflow in its mode ``screenshots``; the
pictures come in the run's artifact, folder ``screenshots``. This script reduces each
picture to a 256-colour PNG palette without dithering, the processing of docs/assets
(docs/assets/README.md, screenshots), and writes it as docs/assets/NAME.png. The pictures
are not otherwise edited: they are already cut to their rows and columns.

With ``--manual DIR``, the same picture also replaces the copy that the user manual in DIR keeps
of it, ``DIR/assets/NAME.png`` with NAME the name without ``SACCR_``, in lower case
(``SACCR_Results_EAD.png`` is ``results_ead.png``), so that one retake serves the README, the wiki
and the manual (#1015). Only the copies the manual already has are replaced: which pictures it
shows is its own choice.

Usage::

    python tools/screenshots.py ARTIFACT/screenshots          # list what would be written
    python tools/screenshots.py ARTIFACT/screenshots --write  # write it
    python tools/screenshots.py ARTIFACT/screenshots --manual docs/user-manual/v1.3.6 --write

``--redact`` covers one rectangle of pictures already in the repository with a grey box, in place, when
they show something that must not be published, such as a folder of the machine that took them (#1096).
The box is meant to be seen: the picture says that something was covered, and nothing is painted over it
to look like the original. Every pixel outside the box stays as it was::

    python tools/screenshots.py --redact 248 112 588 129 docs/user-manual/v1.3.6/assets/import_nettingsets.png

Processing needs Pillow.
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
ASSETS = "docs/assets"
PREFIX = "SACCR_"  # the pictures of the documentation; any other file is left out
COLOURS = 256
REDACTION = (128, 128, 128)  # the box of --redact: the grey of the picture's palette nearest to this one


def pictures(source: Path) -> list[Path]:
    """The pictures of the documentation in a folder, in name order."""
    return sorted(p for p in source.glob(PREFIX + "*.png") if p.is_file())


def manual_name(picture: str) -> str:
    """The name of the user manual's copy of a picture: SACCR_Results_EAD.png is results_ead.png."""
    return picture[len(PREFIX):].lower() if picture.startswith(PREFIX) else picture.lower()


def palette(source: Path, target: Path) -> tuple[int, int]:
    """Write source as a 256-colour PNG palette without dithering; return its size."""
    from PIL import Image  # type: ignore[import-not-found, unused-ignore]

    with Image.open(source) as image:
        rgb = image.convert("RGB")
        reduced = rgb.quantize(colors=COLOURS, method=Image.Quantize.MEDIANCUT, dither=Image.Dither.NONE)
        target.parent.mkdir(parents=True, exist_ok=True)
        reduced.save(target, optimize=True)
        width, height = reduced.size
        return int(width), int(height)


def redact(picture: Path, box: tuple[int, int, int, int]) -> None:
    """Cover the box (left, top, right, bottom, all included) of a palette picture with grey, in place.

    The picture keeps its palette, so no pixel outside the box changes.
    """
    from PIL import Image  # type: ignore[import-not-found, unused-ignore]

    left, top, right, bottom = box
    with Image.open(picture) as image:
        if image.mode != "P":
            raise ValueError(f"{picture}: not a palette picture; write it with this script first")
        if not (0 <= left <= right < image.width and 0 <= top <= bottom < image.height):
            raise ValueError(f"{picture}: the box {box} is not inside {image.width} x {image.height}")
        covered = image.copy()
    colours = covered.getpalette("RGB") or []
    entries = [colours[i:i + 3] for i in range(0, len(colours), 3)]
    grey = min(range(len(entries)), key=lambda i: sum((a - b) ** 2 for a, b in zip(entries[i], REDACTION)))
    covered.paste(grey, (left, top, right + 1, bottom + 1))
    covered.save(picture, optimize=True)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("source", type=Path, nargs="+",
                        help="the folder screenshots of the run's artifact; with --redact, the pictures to cover")
    parser.add_argument("--redact", type=int, nargs=4, metavar=("LEFT", "TOP", "RIGHT", "BOTTOM"),
                        help="cover this rectangle, in pixels, of each picture with a grey box, in place")
    parser.add_argument("--root", type=Path, default=ROOT)
    parser.add_argument("--manual", type=Path, help="a user manual folder whose copies of the pictures are replaced too")
    parser.add_argument("--write", action="store_true", help="write the pictures into docs/assets")
    args = parser.parse_args(argv)
    if args.redact is not None:
        left, top, right, bottom = args.redact
        try:
            for picture in args.source:
                redact(picture, (left, top, right, bottom))
                print(f"covered {left},{top} to {right},{bottom} of {picture}")
        except (OSError, ValueError) as error:
            print(error, file=sys.stderr)
            return 1
        return 0
    if len(args.source) != 1:
        parser.error("give one folder of screenshots")
    source = args.source[0]
    found = pictures(source)
    if not found:
        print(f"{source}: no {PREFIX}*.png picture", file=sys.stderr)
        return 1
    for picture in found:
        target = args.root / ASSETS / picture.name
        if args.write:
            width, height = palette(picture, target)
            print(f"wrote {ASSETS}/{picture.name} ({width} x {height}, {COLOURS} colours)")
        else:
            print(f"would write {ASSETS}/{picture.name}")
        if args.manual is not None:
            copy = args.manual / "assets" / manual_name(picture.name)
            if not copy.is_file():
                continue
            if args.write:
                palette(picture, copy)
                print(f"wrote {copy}")
            else:
                print(f"would write {copy}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
