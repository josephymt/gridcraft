#!/usr/bin/env python3
"""Regenerate background.tiff and dmg-layout.DS_Store for the macOS DMG window (see README.md here).

Needs resvg on PATH and:
    pip install 'pillow>=12' ds_store==1.3.3 mac_alias==2.2.3

Runs on any OS, no Mac needed. Both outputs come from this script alone, so they carry nothing
from the machine that made them: no local paths, user or disk names, dates or volume UUIDs.

    python3 packaging/macos/dmg/generate.py
"""

import argparse
import base64
import datetime
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile

from PIL import Image, ImageCms

HERE = os.path.dirname(os.path.abspath(__file__))

# Keep in sync with package.sh (volume name) and README.md (layout).
VOLUME = "GridCraft"
WIDTH, HEIGHT = 660, 400  # window content, pt; the background's 1x size
TITLE_BAR = 32
ICON_SIZE = 128
PALETTE = 64  # colours in background.tiff (smooth emerald gradient, stays well under 100 KB)
ICONS = {"GridCraft.app": (326, 205), "Applications": (574, 205)}
# A fixed date for the alias and the colour profile. Finder never matches it against the image
# (each build is a new volume): it finds the background by volume name and path.
FIXED_DATE = datetime.datetime(2026, 10, 8, tzinfo=datetime.timezone.utc)
CHROME_NAMES = ("chrome-headless-shell", "chromium", "chromium-browser", "google-chrome", "google-chrome-stable")


def pick_renderer(kind):
    if kind in ("auto", "resvg"):
        found = shutil.which("resvg")
        if found:
            return ("resvg", found)
        if kind == "resvg":
            sys.exit("error: resvg not found (brew install resvg / cargo install resvg --locked)")
    for name in CHROME_NAMES:
        found = shutil.which(name)
        if found:
            return ("chrome", found)
    sys.exit("error: neither resvg nor headless Chrome found on PATH")


def inline_svg_images(svg_text, base_dir):
    def repl(match):
        href = match.group(1)
        if href.startswith("data:"):
            return match.group(0)
        target = (Path(base_dir) / href).resolve()
        b64 = base64.b64encode(target.read_bytes()).decode("ascii")
        return f'href="data:image/svg+xml;base64,{b64}"'

    return re.sub(r'href="([^"]+\.svg)"', repl, svg_text)


def render(svg, width, out, renderer):
    kind, program = renderer
    height = round(width * HEIGHT / WIDTH)
    if kind == "resvg":
        # The SVG's text is already outlined and no fonts are loaded, so every machine draws the
        # same pixels.
        subprocess.run(
            [program, "--skip-system-fonts", "-w", str(width), svg, out],
            check=True,
        )
    else:
        svg_path = Path(svg)
        svg_text = inline_svg_images(svg_path.read_text(), svg_path.parent)
        svg_text = svg_text.replace(
            f'width="{WIDTH}" height="{HEIGHT}"',
            f'width="{width}" height="{height}"',
            1,
        )
        page = (
            '<!doctype html><html><head><meta charset="utf-8"><style>'
            "html,body{margin:0;padding:0;overflow:hidden}svg{display:block}"
            f"</style></head><body>{svg_text}</body></html>"
        )
        with tempfile.TemporaryDirectory() as work:
            doc = Path(work) / "bg.html"
            doc.write_text(page)
            subprocess.run(
                [
                    program, "--headless", "--disable-gpu", "--hide-scrollbars", "--no-first-run",
                    "--no-sandbox", "--force-device-scale-factor=1",
                    f"--window-size={width},{height}", f"--screenshot={out}", doc.as_uri(),
                ],
                check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            )
    with Image.open(out) as im:
        return im.convert("RGB")


def quantize(im):
    # No dithering: dither noise compresses badly and the artwork has smooth vector fills.
    return im.quantize(PALETTE, method=Image.Quantize.FASTOCTREE, dither=Image.Dither.NONE)


def srgb_profile():
    # LittleCMS's built-in sRGB ("No copyright, use freely"), with its creation date fixed.
    icc = bytearray(ImageCms.ImageCmsProfile(ImageCms.createProfile("sRGB")).tobytes())
    d = FIXED_DATE
    icc[24:36] = b"".join(v.to_bytes(2, "big") for v in (d.year, d.month, d.day, 0, 0, 0))
    if icc[84:100] != bytes(16):
        sys.exit("error: the sRGB profile has an ID; recompute it after fixing the date")
    return bytes(icc)


def write_tiff(svg, out, renderer):
    """1x (72 dpi) and 2x (144 dpi) in one TIFF, as `tiffutil -cathidpicheck` writes them."""
    with tempfile.TemporaryDirectory() as tmp:
        one, two = (
            quantize(render(svg, WIDTH * s, os.path.join(tmp, f"{s}x.png"), renderer)) for s in (1, 2)
        )
    two.encoderinfo = {"dpi": (144, 144)}  # the rest as the first page
    # Opaque palette, Deflate: keeps the file under ~100 KB (repository assets must stay small).
    one.save(
        out,
        "TIFF",
        save_all=True,
        append_images=[two],
        compression="tiff_adobe_deflate",  # brand-ok: Pillow's name for TIFF compression 8 (Deflate)
        dpi=(72, 72),
        icc_profile=srgb_profile(),
    )
    with Image.open(out) as im:
        im.seek(1)
        if im.info.get("dpi") != (144, 144):
            sys.exit("error: the 2x page isn't 144 dpi (needs Pillow 12 or later)")
        strips = []
        for page in (0, 1):
            im.seek(page)
            strips += zip(im.tag_v2[273], im.tag_v2[279])  # StripOffsets, StripByteCounts
    # TIFF keeps directories and tag data on even offsets. When a strip ends on an odd one, libtiff
    # leaves the padding byte after it uninitialised, so the file changed from run to run with
    # identical pixels. Zero it: nothing refers to that byte.
    starts = {o for o, _ in strips}
    with open(out, "r+b") as f:
        for o, n in strips:
            if (o + n) % 2 and o + n not in starts:
                f.seek(o + n)
                f.write(bytes(1))


def background_alias():
    from mac_alias import Alias, TargetInfo, VolumeInfo
    # What Finder stores for /.background/background.tiff on the volume, minus anything about the
    # machine (dmgbuild writes the same kind of alias from a mounted image). Disk type 5 (ejectable),
    # the volume flags and the folder/file ids (25, 26) are what Finder wrote on a test image; the ids
    # are only hints, as the volume's creation date.
    volume = VolumeInfo(VOLUME, FIXED_DATE, b"H+", 5, 0x0D02, b"\0\0")
    volume.posix_path = f"/Volumes/{VOLUME}"
    target = TargetInfo(0, "background.tiff", 25, 26, FIXED_DATE, b"\0\0\0\0", b"\0\0\0\0")
    target.folder_name = ".background"
    target.cnid_path = [25]
    target.carbon_path = f"{VOLUME}:.background:\0background.tiff"
    target.posix_path = "/.background/background.tiff"
    return Alias(volume=volume, target=target).to_bytes()


def write_ds_store(out):
    from ds_store import DSStore
    if os.path.exists(out):
        os.remove(out)
    with DSStore.open(out, "w+") as d:
        d["."]["bwsp"] = {
            "ShowStatusBar": False,
            "ShowToolbar": False,
            "ShowTabView": False,
            "ContainerShowSidebar": False,
            "ShowSidebar": False,
            "WindowBounds": f"{{{{200, 528}}, {{{WIDTH}, {HEIGHT + TITLE_BAR}}}}}",
        }
        d["."]["icvp"] = {
            "viewOptionsVersion": 1,
            "backgroundType": 2,
            "backgroundImageAlias": background_alias(),
            "backgroundColorRed": 1.0,
            "backgroundColorGreen": 1.0,
            "backgroundColorBlue": 1.0,
            "gridOffsetX": 0.0,
            "gridOffsetY": 0.0,
            "gridSpacing": 100.0,
            "arrangeBy": "none",
            "showIconPreview": True,
            "showItemInfo": False,
            "labelOnBottom": True,
            "textSize": 16.0,
            "iconSize": float(ICON_SIZE),
        }
        d["."]["vSrn"] = ("long", 1)
        for name, pos in ICONS.items():
            d[name]["Iloc"] = pos


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--renderer", choices=("auto", "resvg", "chrome"), default="auto")
    parser.add_argument("--tiff-only", action="store_true", help="only regenerate background.tiff (leave dmg-layout.DS_Store untouched)")
    args = parser.parse_args()
    renderer = pick_renderer(args.renderer)
    write_tiff(os.path.join(HERE, "background.svg"), os.path.join(HERE, "background.tiff"), renderer)
    if not args.tiff_only:
        write_ds_store(os.path.join(HERE, "dmg-layout.DS_Store"))


if __name__ == "__main__":
    main()
