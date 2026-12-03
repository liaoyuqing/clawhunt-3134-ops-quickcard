# -*- coding: utf-8 -*-
"""Generate the A4 double-sided operations quick-reference card (docx source)."""
import os
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(HERE)
OUT_DOCX = os.path.join(REPO, "source", "ops-quickcard.docx")

BODY_PT = 9.0
HEAD_PT = 11.0
TITLE_PT = 15.0

FRONT_GROUPS = [
    ("① 基本信息", [
        "活动标题：4–30 字，包含主题关键词，不堆砌符号",
        "活动时间：开始/结束时间与时区已核对，结束晚于开始",
        "活动地点：地点栏只写空间名称，不写详细门牌地址",
        "活动类型：下拉选择（沙龙/闭门会/路演/培训），与活动目标一致",
        "活动简介：150 字以内，说明主题、适合人群与收获，不作夸大表述",
    ]),
    ("② 报名设置", [
        "报名名额：上限人数已填，且不超过场地核定容量",
        "候补开关：按需开启候补并设置候补上限，满员自动转入候补",
        "闭门会审核：闭门会开启报名审核，指定审核人与审核时限",
        "报名截止时间：早于活动开始时间，为审核与通知预留时间",
        "报名表单字段：仅收集必要字段，必填项与活动目标匹配",
    ]),
    ("③ 宣传物料", [
        "封面图 16:9：上传横幅版封面，主体不被裁切",
        "封面图 1:1：上传方版封面，用于列表与小图位",
        "品牌标识使用：按品牌规范使用标识，不拉伸、不改色、留白合规",
        "嘉宾信息授权：嘉宾姓名、头衔、简介、肖像已获本人书面授权",
        "宣传文案校对：标题、时间、地点、嘉宾信息无错字且与表单一致",
    ]),
    ("④ 合规", [
        "个人信息收集说明：报名页展示收集目的、范围、保存期限与用途",
        "拍照与录像告知：报名页或签到页告知现场拍摄及素材用途",
        "参会名单保护：未经本人同意不对外公开参会名单",
        "敏感信息脱敏：公开素材中对联系方式、单位等作必要脱敏",
        "合规复核留痕：复核人与复核时间记录在活动备注",
    ]),
]

SIGNIN_ISSUES = [
    "扫码签到失败：改用手机号后四位核验，现场登记补签",
    "名单查无此人：核对报名记录，现场补录并标注来源",
    "代签或一人多签：核验身份，改为本人签到并备注",
    "签到设备离线：切换离线签到表，恢复后补录系统",
    "迟到与早退：记录实际到场时段，用于到场率核算",
]

METRICS = [
    "报名数",
    "到场数",
    "到场率（到场数 ÷ 报名数）",
    "满意度（问卷均分）",
    "新增商机数",
    "会后跟进完成率",
]

FOLLOWUPS = [
    "上传签到表与现场照片，核对到场数据",
    "发送满意度问卷并回收统计",
    "整理参会名单与商机，录入 CRM 并分配跟进人",
    "完成活动复盘记录（指标填写、问题与改进项）",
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


def add_para(doc, text, size, bold=False, space_before=0, space_after=2,
             color=None, indent=None, align=None):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.line_spacing = 1.06
    if indent is not None:
        pf.left_indent = Cm(indent)
    if align is not None:
        p.alignment = align
    r = p.add_run(text)
    r.bold = bold
    r.font.size = Pt(size)
    set_cjk_font(r)
    if color:
        r.font.color.rgb = RGBColor(*color)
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
    bottom.set(qn("w:color"), "4472C4")
    pbdr.append(bottom)
    pPr.append(pbdr)


def build():
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(1.4)
    sec.bottom_margin = Cm(1.2)
    sec.left_margin = Cm(1.5)
    sec.right_margin = Cm(1.5)

    normal = doc.styles["Normal"]
    normal.font.name = "Microsoft YaHei"
    normal.font.size = Pt(BODY_PT)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")

    # ------------- FRONT PAGE -------------
    add_para(doc, "运营专员速查卡 · 正面", TITLE_PT, bold=True,
             space_after=1, color=(0x1F, 0x3B, 0x73), align=WD_ALIGN_PARAGRAPH.CENTER)
    add_para(doc, "活动发布前检查清单（共 20 项 · 4 组）", HEAD_PT, bold=True,
             space_after=2, color=(0x44, 0x72, 0xC4), align=WD_ALIGN_PARAGRAPH.CENTER)
    add_para(doc, "字段名按「活动 → 新建活动」表单填写；逐项核对后打勾再发布。",
             BODY_PT, space_after=3, color=(0x59, 0x59, 0x59),
             align=WD_ALIGN_PARAGRAPH.CENTER)
    add_rule(doc)

    n = 0
    for gname, items in FRONT_GROUPS:
        add_para(doc, gname, HEAD_PT, bold=True, space_before=4, space_after=2,
                 color=(0x1F, 0x3B, 0x73))
        for it in items:
            n += 1
            add_para(doc, "☐ %02d  %s" % (n, it), BODY_PT, space_after=2, indent=0.2)
    assert n == 20, n

    # page break to back
    doc.add_page_break()

    # ------------- BACK PAGE -------------
    add_para(doc, "运营专员速查卡 · 背面", TITLE_PT, bold=True,
             space_after=1, color=(0x1F, 0x3B, 0x73), align=WD_ALIGN_PARAGRAPH.CENTER)
    add_para(doc, "活动当天与会后", HEAD_PT, bold=True,
             space_after=2, color=(0x44, 0x72, 0xC4), align=WD_ALIGN_PARAGRAPH.CENTER)
    add_rule(doc)

    add_para(doc, "一、签到异常处理（5 条）", HEAD_PT, bold=True,
             space_before=3, space_after=2, color=(0x1F, 0x3B, 0x73))
    for i, it in enumerate(SIGNIN_ISSUES, 1):
        add_para(doc, "%d. %s" % (i, it), BODY_PT, space_after=2, indent=0.2)

    add_para(doc, "二、复盘必填指标（6 项）", HEAD_PT, bold=True,
             space_before=5, space_after=2, color=(0x1F, 0x3B, 0x73))
    for i, it in enumerate(METRICS, 1):
        add_para(doc, "☐ 指标 %d：%s" % (i, it), BODY_PT, space_after=2, indent=0.2)

    add_para(doc, "三、会后 48 小时内必须完成（4 件事）", HEAD_PT, bold=True,
             space_before=5, space_after=2, color=(0x1F, 0x3B, 0x73))
    for i, it in enumerate(FOLLOWUPS, 1):
        add_para(doc, "%d. %s" % (i, it), BODY_PT, space_after=2, indent=0.2)

    add_rule(doc)
    add_para(doc, "说明：本卡正文均为虚构示例，用于平台内部培训；字段名称对应演示系统「活动 → 新建活动」表单。",
             BODY_PT, space_before=2, space_after=0, color=(0x80, 0x80, 0x80))

    doc.save(OUT_DOCX)
    print("SAVED", OUT_DOCX)
    print("FRONT_ITEMS", n)
    print("GROUPS", len(FRONT_GROUPS))
    print("SIGNIN", len(SIGNIN_ISSUES))
    print("METRICS", len(METRICS))
    print("FOLLOWUPS", len(FOLLOWUPS))
    print("BODY_PT", BODY_PT)


if __name__ == "__main__":
    build()
