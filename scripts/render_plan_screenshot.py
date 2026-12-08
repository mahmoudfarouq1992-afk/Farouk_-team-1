#!/usr/bin/env python3
"""Render a manager plan sheet to a single landscape PNG screenshot.

Usage: python3 render_plan_screenshot.py INPUT.xlsx OUTPUT.png [dpi]

The workbook itself is never modified. A temporary copy is made with a
landscape, fit-to-one-page page setup (sheetPr/pageSetup injected into the
sheet XML, since these files are patched at XML level and openpyxl cannot
read their stylesheet), that copy is converted to PDF with LibreOffice, the
first page is rasterised with pdftoppm, and the surrounding white space is
trimmed.

Requires: libreoffice (soffice), pdftoppm, Pillow.
"""
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile

from PIL import Image, ImageChops

PAGE_SETUP = ('<pageSetup orientation="landscape" fitToWidth="1" '
              'fitToHeight="1" paperSize="9"/>')


def make_landscape_copy(src, dst):
    with zipfile.ZipFile(src) as zin, \
         zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                s = data.decode("utf-8")
                if "<sheetPr" not in s:
                    s = re.sub(r"(<worksheet[^>]*>)",
                               r'\1<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>',
                               s, count=1)
                if "<pageMargins" in s:
                    s = re.sub(r"(<pageMargins[^>]*/>)", r"\1" + PAGE_SETUP, s, count=1)
                else:
                    s = s.replace("</worksheet>", PAGE_SETUP + "</worksheet>")
                data = s.encode("utf-8")
            zout.writestr(item, data)


def trim(path, pad=16):
    im = Image.open(path).convert("RGB")
    box = ImageChops.difference(im, Image.new("RGB", im.size, "white")).getbbox()
    if not box:
        return im.size
    l, t, r, b = box
    im = im.crop((max(0, l - pad), max(0, t - pad),
                  min(im.width, r + pad), min(im.height, b + pad)))
    im.save(path)
    return im.size


def main():
    if len(sys.argv) < 3:
        sys.exit("usage: render_plan_screenshot.py INPUT.xlsx OUTPUT.png [dpi]")
    src, out = sys.argv[1], sys.argv[2]
    dpi = sys.argv[3] if len(sys.argv) > 3 else "150"

    tmpdir = tempfile.mkdtemp(prefix="plan-shot-")
    try:
        copy = os.path.join(tmpdir, "landscape.xlsx")
        make_landscape_copy(src, copy)
        subprocess.run(["soffice", "--headless", "--convert-to", "pdf",
                        "--outdir", tmpdir, copy], check=True,
                       stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
        pdf = os.path.join(tmpdir, "landscape.pdf")
        base = os.path.join(tmpdir, "page")
        subprocess.run(["pdftoppm", "-singlefile", "-png", "-r", dpi, pdf, base],
                       check=True)
        shutil.copy(base + ".png", out)
        size = trim(out)
        print(f"wrote {out} ({size[0]}x{size[1]})")
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)


if __name__ == "__main__":
    main()
