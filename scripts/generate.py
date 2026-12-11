# -*- coding: utf-8 -*-
"""Generate the front-desk quick-reference card (A4, double sided) as an editable DOCX.

Front page: the four Pad home entries plus three operations (visitor registration,
booking verification, event check-in), each operation with at most five steps,
and a bottom band pointing at the back page. The front page deliberately does
NOT list the escalation roles.
Back page: eight exception scripts, each with say-first / act-next / escalate-to,
the three front-desk red lines and the fictional-content note, and finally —
as the very last block of the card, i.e. the bottom of the card — the
role-only escalation list required by the brief.

Typography: the front page carries few lines, so it uses the larger body size;
the back page carries eight three-line scripts, so it uses the compact body size.
Both pages are black on white and stay at or above the 9pt floor so the card
survives a black-and-white office printer. Every name, company, code and number
printed on the card is fictional training material for a demo environment.
"""
import datetime
import os

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(HERE)
OUT_DOCX = os.path.join(REPO, "source", "front-desk-quickcard.docx")

FRONT = {"title": 20.0, "sub": 13.0, "head": 15.0, "body": 12.5, "gap": 8, "ls": 1.12}
BACK = {"title": 16.0, "sub": 10.5, "head": 11.5, "body": 10.0, "gap": 1, "ls": 1.00}

CIRCLED = ["①", "②", "③", "④", "⑤"]

HOME_ENTRIES = ["访客登记", "预约核验", "活动签到", "今日访客"]

OPERATIONS = [
    ("操作 1 访客登记", 4, [
        "Pad 首页 → 访客登记",
        "填写访客姓名、所属企业与来访事由",
        "选择访问对象与预计离开时间，点提交",
        "看到「到访凭证已生成」，请访客核对姓名后放行",
    ]),
    ("操作 2 预约核验", 3, [
        "Pad 首页 → 预约核验",
        "输入 6 位核验码，点核验",
        "按屏幕结果处理：显示「核验通过」引导到对应会议室或展位；显示「未找到」按背面 EX-01 口径处理",
    ]),
    ("操作 3 活动签到", 4, [
        "Pad 首页 → 活动签到",
        "扫会员码，或输入会员码后四位",
        "屏幕显示姓名与所属企业，核对无误后点确认签到",
        "提示已签到，并在 Pad 上把到场状态同步给运营主管",
    ]),
]

EXCEPTIONS = [
    ("EX-01", "核验码无效",
     "这个码可能输错了，麻烦您再核对一下 6 位数字",
     "请访客重输 1 次；仍无效就请访客在预约短信里点开详情看最新码",
     "会员经理"),
    ("EX-02", "预约已取消",
     "我这边看到这条预约已经取消了，可能接待人那边有变动",
     "查预约状态，确认取消时间与操作来源；不当场重新建约",
     "会员经理"),
    ("EX-03", "访客提前 30 分钟以上到达",
     "您的接待人可能还没到，我先帮您登记一下，稍后通知对方",
     "完成访客登记并设置提醒时间，在工作台留言告知接待人",
     "运营主管"),
    ("EX-04", "未报名却要求入场",
     "这场活动是报名制的，我先帮您问一下还有没有名额",
     "问运营主管确认空位与候补情况，不自行放行",
     "运营主管"),
    ("EX-05", "候补用户到场",
     "您现在在候补名单上，我先确认有没有空位",
     "按候补序号核对当前空位；没有空位就请访客在休息区等候，并告知预计等候时间",
     "运营主管"),
    ("EX-06", "访客要求参观会员办公区",
     "办公区目前不对外开放，我可以请接待人下来接您",
     "在访客登记里选接待人并发出到访通知，不带访客进入办公区",
     "物业与安保"),
    ("EX-07", "访客询问价格折扣",
     "价格和优惠由专门的同事负责，我先帮您对接",
     "在访客记录里标记招商意向并转交，不报价、不承诺折扣",
     "招商顾问"),
    ("EX-08", "会员投诉洽谈室安排",
     "我先看一下当前洽谈室的使用情况，马上给您安排",
     "查洽谈室占用表；能安排的当场安排并告知位置，安排不了就登记需求并给出回访时间",
     "运营主管"),
]

ESCALATION_ROLES = ["会员经理", "招商顾问", "运营主管", "物业与安保"]

RED_LINES = ["不谈价格与折扣", "不带访客进办公区", "不擅自恢复已取消的预约"]

FOOTER = "本卡为虚构示例，仅用于平台内部培训；Pad 界面名称为演示环境名称。"

FRONT_BOTTOM = [
    "「今日访客」是只读列表，用来核对离场时间，本卡不展开它的操作步骤。",
    "遇到上面三步以外的例外，翻到背面查 8 条口径：先说什么 / 再做什么 / 转给谁。",
    "需要升级时只写岗位；完整名单单列在整张卡片的最底部（背面页尾），正面不重复列。",
    "口径里没写的，不当场给结果、不当场作承诺。",
]


def set_cjk_font(run, name="Microsoft YaHei"):
    run.font.name = name
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:eastAsia"), name)
    rfonts.set(qn("w:ascii"), name)
    rfonts.set(qn("w:hAnsi"), name)


def add_para(doc, text, size, st, bold=False, space_before=0, space_after=2,
             indent=None, align=None):
    """st is the page style dict that supplies the line spacing for this page."""
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.line_spacing = st["ls"]
    if indent is not None:
        pf.left_indent = Cm(indent)
    if align is not None:
        p.alignment = align
    r = p.add_run(text)
    r.bold = bold
    r.font.size = Pt(size)
    set_cjk_font(r)
    return p


def add_rule(doc):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(3)
    pPr = p._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "000000")
    pbdr.append(bottom)
    pPr.append(pbdr)


def build():
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(1.3)
    sec.bottom_margin = Cm(1.1)
    sec.left_margin = Cm(1.4)
    sec.right_margin = Cm(1.4)

    normal = doc.styles["Normal"]
    normal.font.name = "Microsoft YaHei"
    normal.font.size = Pt(BACK["body"])
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")

    # Fixed core-property timestamps: document properties then read the same on
    # every regeneration instead of drifting with the wall clock (the zip
    # container itself still carries per-entry timestamps, so the .docx bytes
    # are not claimed to be identical, only the visible content and properties).
    props = doc.core_properties
    props.title = "前台接待岗速查卡"
    props.author = "generate.py"
    props.last_modified_by = "generate.py"
    props.revision = 1
    props.created = datetime.datetime(2026, 12, 11, 0, 0, 0)
    props.modified = datetime.datetime(2026, 12, 11, 0, 0, 0)

    # ---------------- FRONT PAGE ----------------
    F = FRONT
    add_para(doc, "前台接待岗速查卡 · 正面", F["title"], F, bold=True,
             space_after=3, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_para(doc, "Pad 三大操作 · 每操作不超过 5 步 · 按屏幕上的字面点就行", F["sub"], F,
             space_after=4, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_para(doc, "Pad 首页共 4 个入口：" + "、".join(HOME_ENTRIES) + "。本卡只写前 3 个高频操作。",
             F["body"], F, space_after=4, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_rule(doc)

    for title, steps, items in OPERATIONS:
        add_para(doc, "%s（%d 步）" % (title, steps), F["head"], F, bold=True,
                 space_before=F["gap"], space_after=4)
        for i, item in enumerate(items):
            add_para(doc, "%s %s" % (CIRCLED[i], item), F["body"], F,
                     space_after=4, indent=0.4)

    add_rule(doc)
    for line in FRONT_BOTTOM:
        add_para(doc, line, F["body"], F, space_after=3)

    # page break -> back page
    doc.add_page_break()

    # ---------------- BACK PAGE ----------------
    B = BACK
    add_para(doc, "前台接待岗速查卡 · 背面", B["title"], B, bold=True,
             space_after=1, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_para(doc, "常见异常处理口径 · 共 8 条 · 每条三问：先说什么 / 再做什么 / 转给谁", B["sub"], B,
             space_after=2, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_rule(doc)

    for code, name, say, act, escalate in EXCEPTIONS:
        add_para(doc, "%s %s" % (code, name), B["head"], B, bold=True,
                 space_before=B["gap"], space_after=1)
        add_para(doc, "先说什么：先说「%s」" % say, B["body"], B, space_after=1, indent=0.35)
        add_para(doc, "再做什么：%s" % act, B["body"], B, space_after=1, indent=0.35)
        add_para(doc, "转给谁：%s" % escalate, B["body"], B, space_after=1, indent=0.35)

    add_rule(doc)
    add_para(doc, "前台三条红线：" + " · ".join(RED_LINES), B["body"], B, space_after=1)
    add_para(doc, FOOTER, B["body"], B, space_after=2)
    # The escalation list is the last block on the card: requirement says the
    # bottom of the card lists the escalation roles, so nothing follows it.
    add_rule(doc)
    add_para(doc, "升级对象（只写岗位）：" + " · ".join(ESCALATION_ROLES), B["body"], B, bold=True,
             space_before=0, space_after=0)

    doc.save(OUT_DOCX)
    print("SAVED", OUT_DOCX)
    print("OPS", len(OPERATIONS), "MAX_STEPS", max(len(i[2]) for i in OPERATIONS))
    print("EXCEPTIONS", len(EXCEPTIONS))
    print("ROLES", len(ESCALATION_ROLES))
    print("FRONT_BODY_PT", F["body"], "BACK_BODY_PT", B["body"])


if __name__ == "__main__":
    build()
