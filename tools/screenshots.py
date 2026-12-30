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


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("source", type=Path, help="the folder screenshots of the run's artifact")
    parser.add_argument("--root", type=Path, default=ROOT)
    parser.add_argument("--manual", type=Path, help="a user manual folder whose copies of the pictures are replaced too")
    parser.add_argument("--write", action="store_true", help="write the pictures into docs/assets")
    args = parser.parse_args(argv)
    found = pictures(args.source)
    if not found:
        print(f"{args.source}: no {PREFIX}*.png picture", file=sys.stderr)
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
