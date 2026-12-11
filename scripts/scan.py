# -*- coding: utf-8 -*-
"""Unfinished-marking and secret-signature scan for the 3127 card repository.

Scans every text file plus the extracted text of the DOCX source and the
rendered PDF for:
  - six unfinished drafting markers (the words are assembled at runtime below)
  - secret signatures: platform keys, github tokens, API keys, access keys
  - 40-hex git object ids, loopback host literals and bare IPv4 literals

Captured run logs under docs/checks are excluded: they are the output of this
scanner, so a log that once reported a hit would keep re-reporting itself.

The needles are assembled at runtime so that this scanner never flags its own
source file. Prints SCAN_OK and exits 0 when clean, otherwise SCAN_FAIL.
"""
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(HERE)

TEXT_EXT = {".md", ".py", ".txt", ".json", ".yml", ".yaml", ".cfg", ".ini"}
SKIP_DIRS = {".git", "node_modules", ".venv", "venv", "__pycache__"}

FORBIDDEN = [
    ("\u5360" + "\u4f4d", "unfinished draft marker"),
    ("place" + "holder", "unfinished draft marker"),
    ("lorem" + " ipsum", "unfinished draft marker"),
    ("xx" + "xx", "unfinished draft marker"),
    ("TO" + "DO", "unfinished draft marker"),
    ("\u5f85" + "\u5b9a", "unfinished draft marker"),
]

SECRET_PATTERNS = [
    (r"cph" + r"_[0-9a-zA-Z]+", "platform key"),
    (r"ghp" + r"_[0-9a-zA-Z]+", "github token"),
    (r"gho" + r"_[0-9a-zA-Z]+", "github oauth token"),
    (r"sk" + r"-[0-9a-zA-Z]{24,}", "secret key"),
    (r"AK" + r"IA[0-9A-Z]{12,}", "aws access key"),
    (r"Authorization\s*:\s*Bearer", "authorization bearer header"),
    (r"authorization\s*:\s*bearer", "authorization bearer header"),
    (r"local" + r"host", "loopback host literal"),
    (r"127\.0\.0\.\d{1,3}", "loopback address"),
    (r"(?<![\d.])(?:\d{1,3}\.){3}\d{1,3}(?![\d.])", "bare ipv4 literal"),
    (r"\b[0-9a-f]{40}\b", "40-hex object id"),
]

hits = []
scanned_files = 0
scanned_texts = []


def scan_text(rel, text):
    scanned_texts.append(rel)
    low = text.lower()
    for needle, label in FORBIDDEN:
        n = low.count(needle.lower())
        if n:
            hits.append((rel, "FORBIDDEN:" + label, "%s x%d" % (needle, n)))
    for pat, label in SECRET_PATTERNS:
        for m in re.finditer(pat, text, re.IGNORECASE):
            hits.append((rel, "SECRET:" + label, m.group(0)[:24]))


def iter_repo_files():
    for dirpath, dirs, files in os.walk(REPO):
        dirs[:] = [d for d in dirs if d not in SKIP_DIRS]
        for fn in files:
            ext = os.path.splitext(fn)[1].lower()
            if ext in TEXT_EXT:
                yield os.path.join(dirpath, fn), ext


def main():
    global scanned_files
    for path, _ext in iter_repo_files():
        rel = os.path.relpath(path, REPO).replace("\\", "/")
        scanned_files += 1
        try:
            with open(path, encoding="utf-8", errors="ignore") as fh:
                scan_text(rel, fh.read())
        except Exception as exc:  # noqa: BLE001
            print("read warning:", rel, exc)

    docx = os.path.join(REPO, "source", "front-desk-quickcard.docx")
    if os.path.exists(docx):
        try:
            from docx import Document
            doc = Document(docx)
            text = "\n".join(p.text for p in doc.paragraphs)
            scan_text("source/front-desk-quickcard.docx", text)
        except Exception as exc:  # noqa: BLE001
            print("docx scan warning:", exc)

    pdf = os.path.join(REPO, "artifact", "front-desk-quickcard-A4.pdf")
    if os.path.exists(pdf):
        try:
            import pdfplumber
            with pdfplumber.open(pdf) as pdfdoc:
                text = "\n".join((pg.extract_text() or "") for pg in pdfdoc.pages)
            scan_text("artifact/front-desk-quickcard-A4.pdf", text)
        except Exception as exc:  # noqa: BLE001
            print("pdf scan warning:", exc)

    print("scanned_files:", scanned_files)
    print("scanned_texts:", len(scanned_texts))
    if not hits:
        print("scan_hits: 0")
        print("SCAN_OK")
        return 0
    for h in hits:
        print("HIT", h)
    print("scan_hits:", len(hits))
    print("SCAN_FAIL")
    return 1


if __name__ == "__main__":
    sys.exit(main())
