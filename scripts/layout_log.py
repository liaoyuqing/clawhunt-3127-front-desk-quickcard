# -*- coding: utf-8 -*-
"""Write docs/checks/layout.log: every rendered line with its box, read from the PDF.

One line per text line: "[x0,top -> x1,bottom] text". The log exists so a reviewer
can check page count, page size, the bottom-most y of each page and the position of
the escalation block without opening the PDF by hand.
"""
import os

import pdfplumber

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(HERE)
PDF = os.path.join(REPO, "artifact", "front-desk-quickcard-A4.pdf")
OUT = os.path.join(REPO, "docs", "checks", "layout.log")


def main():
    rows = []
    with pdfplumber.open(PDF) as pdf:
        for i, page in enumerate(pdf.pages, 1):
            w = round(float(page.width), 1)
            h = round(float(page.height), 1)
            rows.append("===== PAGE %d size=%.1f x %.1f pt (%.1f x %.1f mm) =====" % (
                i, w, h, w * 25.4 / 72.0, h * 25.4 / 72.0))
            words = page.extract_words(extra_attrs=["size"], use_text_flow=True)
            lines = {}
            for word in words:
                key = round(word["top"] / 4.0)
                lines.setdefault(key, []).append(word)
            ordered = sorted(lines.values(), key=lambda ws: (min(w["top"] for w in ws), min(w["x0"] for w in ws)))
            for ws in ordered:
                ws.sort(key=lambda w: w["x0"])
                text = " ".join(w["text"] for w in ws)
                x0 = min(w["x0"] for w in ws)
                x1 = max(w["x1"] for w in ws)
                top = min(w["top"] for w in ws)
                bottom = max(w["bottom"] for w in ws)
                rows.append("[%d,%d -> %d,%d] %s" % (round(x0), round(top), round(x1), round(bottom), text))
            bottom_most = max((w["bottom"] for w in words), default=0.0)
            rows.append("PAGE_%d content_bottom=%.1f pt limit=%.1f pt" % (i, bottom_most, h - 30.0))
    with open(OUT, "w", encoding="utf-8", newline="\n") as fh:
        fh.write("\n".join(rows) + "\n")
    print("WROTE", OUT, "lines", len(rows))


if __name__ == "__main__":
    main()
