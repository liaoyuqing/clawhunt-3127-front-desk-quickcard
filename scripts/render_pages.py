# -*- coding: utf-8 -*-
"""Render both PDF pages to docs/checks/page1.png / page2.png (150 dpi)."""
import os

import fitz

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(HERE)
PDF = os.path.join(REPO, "artifact", "front-desk-quickcard-A4.pdf")
OUT = os.path.join(REPO, "docs", "checks")


def main():
    doc = fitz.open(PDF)
    for i, page in enumerate(doc, 1):
        pix = page.get_pixmap(dpi=150)
        path = os.path.join(OUT, "page%d.png" % i)
        pix.save(path)
        print("SAVED", path, pix.width, "x", pix.height)


if __name__ == "__main__":
    main()
