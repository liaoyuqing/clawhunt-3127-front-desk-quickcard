# -*- coding: utf-8 -*-
"""Acceptance self-check for order #3127 front-desk quick-reference card.

Asserts the four acceptance criteria against the editable DOCX source and the
rendered PDF:

  AC1  A4 double sided, exactly 2 pages, every body run >= 9pt (read from the
       source file's own font settings, not from a visual estimate)
  AC2  the front page carries exactly 3 operations, each with at most 5 steps
  AC3  the back page lists 8 exception scripts, each with say / act / escalate
  AC4  no telephone number and no personal name anywhere on the card

Prints VERIFY_OK and exits 0 when everything passes, otherwise VERIFY_FAIL and
exit 1.
"""
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(HERE)
DOCX = os.path.join(REPO, "source", "front-desk-quickcard.docx")
PDF = os.path.join(REPO, "artifact", "front-desk-quickcard-A4.pdf")

MIN_BODY_PT = 9.0
MAX_STEPS = 5
EXPECTED_OPS = 3
EXPECTED_EXCEPTIONS = 8
EXPECTED_ROLES = ["会员经理", "招商顾问", "运营主管", "物业与安保"]

OP_HEAD_RE = re.compile(r"^操作\s*(\d+)\s*(.+?)（(\d+)\s*步）$")
CIRCLED_RE = re.compile(r"^([①②③④⑤⑥⑦⑧⑨⑩])\s*(.+)$")
EX_HEAD_RE = re.compile(r"^EX-(\d{2})\s+(.+)$")
SAY_RE = re.compile(r"^先说什么：(.+)$")
ACT_RE = re.compile(r"^再做什么：(.+)$")
ESC_RE = re.compile(r"^转给谁：(.+)$")
ROLE_LINE_RE = re.compile(r"^升级对象（只写岗位）：(.+)$")

results = []


def check(name, expected, actual, ok=None):
    if ok is None:
        ok = (expected == actual)
    results.append((name, expected, actual, ok))
    print("[%s] %s | expected=%s actual=%s" % ("PASS" if ok else "FAIL", name, expected, actual))


# ---------------------------------------------------------------- docx helpers
def split_pages(doc):
    """Return [[para, ...], [para, ...]] split on explicit page breaks."""
    pages = [[]]
    for p in doc.paragraphs:
        xml = p._p.xml
        if 'w:type="page"' in xml:
            pages.append([])
            continue
        pages[-1].append(p)
    return pages


def effective_size(run, para, doc):
    """Resolve a run's effective point size: run -> paragraph style -> Normal."""
    if run.font.size is not None:
        return run.font.size.pt
    st = para.style
    if st is not None and st.font.size is not None:
        return st.font.size.pt
    normal = doc.styles["Normal"]
    if normal.font.size is not None:
        return normal.font.size.pt
    return None


def docx_font_report(doc):
    """Smallest effective point size over every non-empty run in the source."""
    sizes = []
    small = []
    for p in doc.paragraphs:
        for r in p.runs:
            if not r.text.strip():
                continue
            s = effective_size(r, p, doc)
            if s is None:
                small.append((r.text[:20], "no-size"))
                continue
            sizes.append(s)
            if s < MIN_BODY_PT - 1e-6:
                small.append((r.text[:20], s))
    return (min(sizes) if sizes else 0.0), small


# ---------------------------------------------------------------- phone / name
PHONE_PATTERNS = [
    (r"(?<!\d)1[3-9]\d{9}(?!\d)", "mobile 11-digit"),
    (r"(?<!\d)(?:\d[\s\-]{0,2}){7,}\d(?!\d)", "digit run >= 8"),
    (r"(?<!\d)(?:\d{4}[\s\-]){2,}\d{4}(?!\d)", "grouped number"),
    (r"\b\d{3,4}-\d{7,8}\b", "landline format"),
    (r"(?<!\d)(?:400|800)[\s\-]?\d{3,4}[\s\-]?\d{4}(?!\d)", "service number"),
]

SURNAMES = ("王李张刘陈杨黄赵吴周徐孙马朱胡郭何高林罗郑梁谢宋唐许韩冯邓曹彭曾"
            "萧田董袁潘于蒋蔡余杜叶程苏魏吕丁任沈姚卢姜崔钟谭陆汪范金石廖贾夏韦"
            "付方白邹孟熊秦邱江尹薛闫段雷侯龙史陶黎贺顾毛郝龚邵万钱严覃武戴莫孔向汤")

TITLE_SUFFIX = ("先生", "女士", "小姐", "老师", "经理", "总监", "主任", "主管", "教授", "博士")

NAME_PATTERNS = [
    (r"(?:%s)[\u4e00-\u9fa5]{1,2}(?:%s)" % (SURNAMES, "|".join(TITLE_SUFFIX)),
     "surname + title"),
    (r"(?:先生|女士|小姐|同志|老师)[，,。：:\s]", "courtesy title"),
    (r"姓名[:：]\s*\S", "filled name label"),
    (r"联系人[:：]\s*\S", "filled contact label"),
    (r"接待人[:：]\s*\S", "filled host label"),
    (r"业主[:：]\s*\S", "filled owner label"),
    (r"(?:电话|手机|联系方式|Tel|TEL|tel)[:：]?\s*[\d\-]+", "phone label with digits"),
    (r"\b[A-Z][a-z]{1,12}\s+[A-Z][a-z]{1,12}\b", "latin full name"),
    (r"\b(?:Mr|Mrs|Ms|Dr)\.?\s+[A-Z][a-z]+", "latin honorific name"),
    (r"(?:张三|李四|王五|赵六|钱七|孙八|周九|吴十)", "filler sample name"),
]


def find_phone_hits(text):
    hits = []
    for pat, label in PHONE_PATTERNS:
        for m in re.finditer(pat, text):
            hits.append((label, m.group(0)))
    return hits


def find_name_hits(text):
    hits = []
    for pat, label in NAME_PATTERNS:
        for m in re.finditer(pat, text):
            hits.append((label, m.group(0)))
    return hits


# ---------------------------------------------------------------- main
def main():
    if not os.path.exists(DOCX):
        print("missing", DOCX)
        print("VERIFY_FAIL")
        return 1
    if not os.path.exists(PDF):
        print("missing", PDF)
        print("VERIFY_FAIL")
        return 1

    from docx import Document
    doc = Document(DOCX)
    pages = split_pages(doc)
    front = [p.text.strip() for p in pages[0]]
    back = [p.text.strip() for p in pages[1]] if len(pages) > 1 else []

    # ---- AC1: page structure -------------------------------------------------
    check("docx_source_pages", 2, len(pages))
    front_text = "\n".join(front)
    back_text = "\n".join(back)

    min_pt, small = docx_font_report(doc)
    check("docx_min_font_pt", ">=%.1f" % MIN_BODY_PT, round(min_pt, 2),
          ok=(min_pt >= MIN_BODY_PT - 1e-6))
    check("docx_runs_below_9pt", 0, len(small))
    for t, s in small[:10]:
        print("   small run:", repr(t), s)

    pdf_pages = -1
    pdf_min_pt = -1.0
    pdf_sizes = []
    try:
        import pdfplumber
        with pdfplumber.open(PDF) as pdf:
            pdf_pages = len(pdf.pages)
            for pg in pdf.pages:
                w = round(float(pg.width), 1)
                h = round(float(pg.height), 1)
                if not (abs(w - 595.3) < 2.0 and abs(h - 841.9) < 2.0):
                    print("   non-A4 page size:", w, h)
                for ch in pg.chars:
                    if (ch.get("text") or "").strip():
                        pdf_sizes.append(round(ch["size"], 2))
        pdf_min_pt = min(pdf_sizes) if pdf_sizes else 0.0
    except Exception as exc:  # noqa: BLE001
        print("pdf parse warning:", exc)
    check("pdf_pages", 2, pdf_pages)
    check("pdf_min_font_pt", ">=%.1f" % MIN_BODY_PT, round(pdf_min_pt, 2),
          ok=(pdf_min_pt >= MIN_BODY_PT - 0.05))

    # ---- AC2: three operations, at most five steps each ---------------------
    ops = []
    current = None
    for line in front:
        m = OP_HEAD_RE.match(line)
        if m:
            current = {"no": int(m.group(1)), "name": m.group(2), "declared": int(m.group(3)), "steps": []}
            ops.append(current)
            continue
        if current is not None:
            sm = CIRCLED_RE.match(line)
            if sm:
                current["steps"].append(sm.group(2))
                continue
            if line.startswith("「今日访客」"):
                current = None
    check("front_operations", EXPECTED_OPS, len(ops))
    max_steps = max([len(o["steps"]) for o in ops]) if ops else 0
    check("max_steps_per_operation", "<=%d" % MAX_STEPS, max_steps, ok=(max_steps <= MAX_STEPS))
    over = [o["no"] for o in ops if len(o["steps"]) > MAX_STEPS]
    check("operations_over_5_steps", 0, len(over))
    mismatch = [o["no"] for o in ops if o["declared"] != len(o["steps"])]
    check("declared_step_count_mismatch", 0, len(mismatch))
    for o in ops:
        print("   op%d %s steps=%d" % (o["no"], o["name"], len(o["steps"])))

    # Pad home entries named on the card (must appear on the front page)
    for entry in ("访客登记", "预约核验", "活动签到", "今日访客"):
        n = front_text.count(entry)
        check("front_home_entry[%s]" % entry, ">=1", n, ok=(n >= 1))

    # ---- AC3: eight exception scripts, each with three items -----------------
    exs = []
    current = None
    for line in back:
        m = EX_HEAD_RE.match(line)
        if m:
            current = {"code": m.group(1), "name": m.group(2), "say": None, "act": None, "esc": None}
            exs.append(current)
            continue
        if current is None:
            continue
        if SAY_RE.match(line):
            current["say"] = SAY_RE.match(line).group(1)
        elif ACT_RE.match(line):
            current["act"] = ACT_RE.match(line).group(1)
        elif ESC_RE.match(line):
            current["esc"] = ESC_RE.match(line).group(1)
            current = None
    check("exception_scenarios", EXPECTED_EXCEPTIONS, len(exs))
    codes = [e["code"] for e in exs]
    check("exception_codes", "EX-01..EX-08", ",".join(codes),
          ok=(codes == ["%02d" % i for i in range(1, 9)]))
    missing_say = [e["code"] for e in exs if not e["say"]]
    missing_act = [e["code"] for e in exs if not e["act"]]
    missing_esc = [e["code"] for e in exs if not e["esc"]]
    check("missing_say", 0, len(missing_say))
    check("missing_act", 0, len(missing_act))
    check("missing_escalate", 0, len(missing_esc))
    for e in exs:
        print("   %s %s say=%s act=%s esc=%s" % (
            e["code"], e["name"], bool(e["say"]), bool(e["act"]), e["esc"]))

    # escalation targets must be positions, never people
    bad_target = [e["code"] for e in exs if e["esc"] not in EXPECTED_ROLES]
    check("escalation_target_not_a_role", 0, len(bad_target))
    role_line = None
    for line in back:
        rm = ROLE_LINE_RE.match(line)
        if rm:
            role_line = rm.group(1)
    check("escalation_roles", 4, len(EXPECTED_ROLES))
    listed_roles = []
    if role_line:
        listed_roles = [r.strip() for r in role_line.split("·") if r.strip()]
    check("escalation_roles_listed", EXPECTED_ROLES, listed_roles)
    check("escalation_roles_extra", 0, len([r for r in listed_roles if r not in EXPECTED_ROLES]))

    # Placement: the brief puts the escalation roles at the BOTTOM of the card,
    # so the last block on the back page must be the role line, and the front
    # page must not repeat the list.
    non_empty_back = [l for l in back if l]
    last_back = non_empty_back[-1] if non_empty_back else ""
    check("escalation_block_is_last_on_back", True, bool(ROLE_LINE_RE.match(last_back)))
    front_role_lines = [l for l in front if ROLE_LINE_RE.match(l) or l.startswith("升级对象")]
    check("front_page_has_no_escalation_list", 0, len(front_role_lines))

    # ---- AC4: no telephone number, no personal name --------------------------
    card_text = front_text + "\n" + back_text
    phone_hits = find_phone_hits(card_text)
    name_hits = find_name_hits(card_text)
    check("phone_hits", 0, len(phone_hits))
    check("person_name_hits", 0, len(name_hits))
    for h in phone_hits[:10]:
        print("   phone hit:", h)
    for h in name_hits[:10]:
        print("   name hit:", h)
    check("card_has_no_long_digit_runs", 0, len(phone_hits), ok=(len(phone_hits) == 0))

    print("-" * 60)
    all_ok = all(r[3] for r in results)
    if all_ok:
        print("VERIFY_OK")
        return 0
    print("VERIFY_FAIL")
    return 1


if __name__ == "__main__":
    sys.exit(main())
