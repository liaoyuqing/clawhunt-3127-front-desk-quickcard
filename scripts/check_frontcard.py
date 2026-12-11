# -*- coding: utf-8 -*-
"""Acceptance checker for order #3127 front-desk quick-reference card.

This is the checker promised in the bid proposal, with the same file name and
the same output vocabulary. It reads the real DOCX source and the real rendered
PDF on every run: nothing here is a canned constant standing in for a
measurement, apart from the AC1 floor itself, which is the requirement text
expressed as a number and is printed next to the measured minimum.

Modes:
  (no flag)     full run: pages, font, operations, exceptions, privacy
  --font        AC1 only: page count and body font size
  --ops         AC2 only: three operations, at most five steps each
  --exceptions  AC3 only: eight scripts with say / act / escalate
  --privacy     AC4 only: no telephone number and no personal name

Usage:
  python scripts/check_frontcard.py
  python scripts/check_frontcard.py source/front-desk-quickcard.docx artifact/front-desk-quickcard-A4.pdf
  python scripts/check_frontcard.py --ops

Exits 0 and prints CHECK_OK when every assertion in the requested mode holds,
otherwise exits 1 and prints CHECK_FAIL.
"""
import argparse
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(HERE)
sys.path.insert(0, HERE)

import verify as V  # noqa: E402  (local sibling module, parsing logic lives there)

DEFAULT_DOCX = os.path.join(REPO, 'source', 'front-desk-quickcard.docx')
DEFAULT_PDF = os.path.join(REPO, 'artifact', 'front-desk-quickcard-A4.pdf')

AC1_FLOOR_PT = 9
MAX_STEPS = 5

failures = []


def report(label, expected, actual, ok):
    if not ok:
        failures.append((label, expected, actual))
    return ok


def load_card(docx_path):
    from docx import Document
    doc = Document(docx_path)
    pages = V.split_pages(doc)
    front = [p.text.strip() for p in pages[0]]
    back = [p.text.strip() for p in pages[1]] if len(pages) > 1 else []
    return doc, pages, front, back


def parse_ops(front):
    ops = []
    current = None
    for line in front:
        m = V.OP_HEAD_RE.match(line)
        if m:
            current = {'no': int(m.group(1)), 'name': m.group(2),
                       'declared': int(m.group(3)), 'steps': []}
            ops.append(current)
            continue
        if current is not None:
            sm = V.CIRCLED_RE.match(line)
            if sm:
                current['steps'].append(sm.group(2))
                continue
            if line.startswith('「今日访客」'):
                current = None
    return ops


def parse_exceptions(back):
    exs = []
    current = None
    for line in back:
        m = V.EX_HEAD_RE.match(line)
        if m:
            current = {'code': m.group(1), 'name': m.group(2),
                       'say': None, 'act': None, 'esc': None}
            exs.append(current)
            continue
        if current is None:
            continue
        ms = V.SAY_RE.match(line)
        ma = V.ACT_RE.match(line)
        me = V.ESC_RE.match(line)
        if ms:
            current['say'] = ms.group(1)
        elif ma:
            current['act'] = ma.group(1)
        elif me:
            current['esc'] = me.group(1)
            current = None
    return exs


def role_list(back):
    for line in back:
        m = V.ROLE_LINE_RE.match(line)
        if m:
            return [r.strip() for r in m.group(1).split('·') if r.strip()]
    return []


def run_font(doc, pages, pdf_path):
    print('--- AC1 pages and body font size (read from the source file) ---')
    n_pages = len(pages)
    print('pages=%d' % n_pages)
    report('pages', 2, n_pages, n_pages == 2)

    min_pt, below = V.docx_font_report(doc)
    print('min_body_pt=%d' % AC1_FLOOR_PT)
    print('min_body_pt_measured=%.1f' % min_pt)
    print('font_below_9pt=%d' % len(below))
    report('min_body_pt', '>=%d' % AC1_FLOOR_PT, round(min_pt, 2),
           min_pt >= AC1_FLOOR_PT - 1e-6)
    report('font_below_9pt', 0, len(below), len(below) == 0)
    for text, size in below[:10]:
        print('   below floor:', repr(text), size)

    pdf_pages = -1
    pdf_min = -1.0
    sizes = []
    try:
        import pdfplumber
        with pdfplumber.open(pdf_path) as pdf:
            pdf_pages = len(pdf.pages)
            for pg in pdf.pages:
                for ch in pg.chars:
                    if (ch.get('text') or '').strip():
                        sizes.append(round(ch['size'], 2))
        pdf_min = min(sizes) if sizes else 0.0
    except Exception as exc:  # noqa: BLE001
        print('pdf parse warning:', exc)
    print('pdf_pages=%d' % pdf_pages)
    print('pdf_min_pt=%.1f' % pdf_min)
    report('pdf_pages', 2, pdf_pages, pdf_pages == 2)
    report('pdf_min_pt', '>=%d' % AC1_FLOOR_PT, round(pdf_min, 2),
           pdf_min >= AC1_FLOOR_PT - 0.05)


def run_ops(front):
    print('--- AC2 front-page operations ---')
    ops = parse_ops(front)
    max_steps = max([len(o['steps']) for o in ops]) if ops else 0
    over = [o['no'] for o in ops if len(o['steps']) > MAX_STEPS]
    print('ops=%d' % len(ops))
    print('max_steps=%d' % max_steps)
    print('over_5_steps=%d' % len(over))
    report('ops', 3, len(ops), len(ops) == 3)
    report('max_steps', '<=%d' % MAX_STEPS, max_steps, max_steps <= MAX_STEPS)
    report('over_5_steps', 0, len(over), len(over) == 0)
    detail = ' '.join('%s %d' % (o['name'], len(o['steps'])) for o in ops)
    print('ops_detail: %s' % detail)
    for o in ops:
        declared = o['declared']
        actual = len(o['steps'])
        print('   op%d %s declared=%d actual=%d' % (o['no'], o['name'], declared, actual))
        report('op%d_declared_vs_actual' % o['no'], declared, actual, declared == actual)
    for entry in ('访客登记', '预约核验', '活动签到', '今日访客'):
        n = '\n'.join(front).count(entry)
        report('home_entry[%s]' % entry, '>=1', n, n >= 1)


def run_exceptions(front, back):
    print('--- AC3 back-page exception scripts ---')
    exs = parse_exceptions(back)
    missing_say = [e['code'] for e in exs if not e['say']]
    missing_act = [e['code'] for e in exs if not e['act']]
    missing_esc = [e['code'] for e in exs if not e['esc']]
    roles = role_list(back)
    print('exceptions=%d' % len(exs))
    print('missing_say=%d' % len(missing_say))
    print('missing_act=%d' % len(missing_act))
    print('missing_escalate=%d' % len(missing_esc))
    print('escalation_roles=%d' % len(roles))
    report('exceptions', 8, len(exs), len(exs) == 8)
    report('missing_say', 0, len(missing_say), len(missing_say) == 0)
    report('missing_act', 0, len(missing_act), len(missing_act) == 0)
    report('missing_escalate', 0, len(missing_esc), len(missing_esc) == 0)
    report('escalation_roles', 4, len(roles), len(roles) == 4)
    last_line = back[-1] if back else ''
    is_last = bool(V.ROLE_LINE_RE.match(last_line))
    print('escalation_block_is_last_on_back=%s' % is_last)
    report('escalation_block_is_last_on_back', True, is_last, is_last)
    front_role_lines = [l for l in front if V.ROLE_LINE_RE.match(l) or l.startswith('升级对象')]
    print('front_page_escalation_lines=%d' % len(front_role_lines))
    report('front_page_has_no_escalation_list', 0, len(front_role_lines),
           len(front_role_lines) == 0)
    for e in exs:
        print('   %s %s' % ('EX-' + e['code'], e['name']))
        ok = e['esc'] in V.EXPECTED_ROLES
        report('%s_escalation_is_a_role' % e['code'], 'role', e['esc'], ok)
    codes = [e['code'] for e in exs]
    report('exception_codes', 'EX-01..EX-08', ','.join(codes),
           codes == ['%02d' % i for i in range(1, 9)])


def run_privacy(front, back):
    print('--- AC4 no telephone number, no personal name ---')
    text = '\n'.join(front) + '\n' + '\n'.join(back)
    phones = V.find_phone_hits(text)
    names = V.find_name_hits(text)
    print('phone_hits=%d' % len(phones))
    print('person_name_hits=%d' % len(names))
    report('phone_hits', 0, len(phones), len(phones) == 0)
    report('person_name_hits', 0, len(names), len(names) == 0)
    for hit in phones[:10]:
        print('   phone hit:', hit)
    for hit in names[:10]:
        print('   name hit:', hit)


def main(argv):
    ap = argparse.ArgumentParser(description='Order 3127 front-desk card acceptance checker')
    ap.add_argument('docx', nargs='?', default=DEFAULT_DOCX)
    ap.add_argument('pdf', nargs='?', default=DEFAULT_PDF)
    ap.add_argument('--ops', action='store_true', help='check AC2 only')
    ap.add_argument('--exceptions', action='store_true', help='check AC3 only')
    ap.add_argument('--privacy', action='store_true', help='check AC4 only')
    ap.add_argument('--font', action='store_true', help='check AC1 only')
    args = ap.parse_args(argv)

    if not os.path.exists(args.docx):
        print('missing', args.docx)
        print('CHECK_FAIL')
        return 1
    if not os.path.exists(args.pdf):
        print('missing', args.pdf)
        print('CHECK_FAIL')
        return 1

    doc, pages, front, back = load_card(args.docx)
    picked = args.ops or args.exceptions or args.privacy or args.font

    if args.font or not picked:
        run_font(doc, pages, args.pdf)
    if args.ops or not picked:
        run_ops(front)
    if args.exceptions or not picked:
        run_exceptions(front, back)
    if args.privacy or not picked:
        run_privacy(front, back)

    print('-' * 56)
    if failures:
        for label, expected, actual in failures:
            print('FAIL %s expected=%s actual=%s' % (label, expected, actual))
        print('failed_checks=%d' % len(failures))
        print('CHECK_FAIL')
        return 1
    print('failed_checks=0')
    print('CHECK_OK')
    return 0


if __name__ == '__main__':
    sys.exit(main(sys.argv[1:]))
