# -*- coding: utf-8 -*-
"""从 content.py 单一正源构建 28 页 PPTX（每页讲师备注）+ page_register.md + instructor_notes.md。"""
import copy
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from content import SLIDES, GLOSSARY_UI, CHAPTERS, WF, PAGE_COUNT

DARK = RGBColor(0x1A, 0x1A, 0x1A)
GRAY = RGBColor(0x6B, 0x74, 0x84)
PRIM = RGBColor(0x1F, 0x4E, 0x9D)
ACCENT = RGBColor(0x2A, 0x5D, 0xB0)
LIGHT = RGBColor(0xEE, 0xF1, 0xF8)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
RED = RGBColor(0xB0, 0x3A, 0x2E)

EMU_IN = 914400
SW, SH = 13.333, 7.5

def set_font(run, size, bold=False, color=DARK, name="Microsoft YaHei"):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = name
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs"):
        e = rPr.find(qn(tag))
        if e is None:
            e = rPr.makeelement(qn(tag), {})
            rPr.append(e)
        e.set("typeface", "微软雅黑")

def add_box(slide, x, y, w, h):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    return tf

def add_rect(slide, x, y, w, h, fill, line=None):
    from pptx.enum.shapes import MSO_SHAPE
    sp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    sp.fill.solid()
    sp.fill.fore_color.rgb = fill
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = line
        sp.line.width = Pt(0.75)
    sp.shadow.inherit = False
    return sp

def chrome(slide, s, idx):
    """页眉标题区 + 页脚页码（封面页只画页脚）。"""
    add_rect(slide, 0, 0, SW, 0.12, PRIM)
    if s["id"] != "P01":
        tf = add_box(slide, 0.55, 0.28, 12.3, 0.9)
        p = tf.paragraphs[0]
        r = p.add_run(); r.text = s["title"]
        set_font(r, 27, bold=True, color=DARK)
        if s.get("subtitle"):
            p2 = tf.add_paragraph()
            r2 = p2.add_run(); r2.text = s["subtitle"]
            set_font(r2, 14, color=GRAY)
    tf2 = add_box(slide, 0.55, 7.05, 12.3, 0.35)
    p = tf2.paragraphs[0]
    r = p.add_run()
    r.text = f"{s['id']}  ·  会员空间平台 · 运营主管培训（案例与数据均为虚构示例值）  ·  {idx}/{PAGE_COUNT}"
    set_font(r, 10, color=GRAY)

def add_chapter_tag(slide, s):
    if s["chapter"]:
        tf = add_box(slide, 10.0, 0.36, 2.95, 0.4)
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.RIGHT
        r = p.add_run(); r.text = CHAPTERS[s["chapter"] - 1]
        set_font(r, 12, bold=True, color=PRIM)

def add_bullets(slide, s, x, y, w, size=16, line_gap=8):
    tf = add_box(slide, x, y, w, 5.6)
    first = True
    for item in s["points"]:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.space_after = Pt(line_gap)
        r0 = p.add_run(); r0.text = "▪ "
        set_font(r0, size, bold=True, color=ACCENT)
        r = p.add_run(); r.text = item
        set_font(r, size, color=DARK)

def add_table(slide, tbl, x, y, w, col_w=None, font_size=11, header_size=11):
    rows, cols = len(tbl["rows"]) + 1, len(tbl["headers"])
    shape = slide.shapes.add_table(rows, cols, Inches(x), Inches(y), Inches(w), Inches(0.4 * rows))
    table = shape.table
    if col_w:
        total = sum(col_w)
        for i, cw in enumerate(col_w):
            table.columns[i].width = Emu(int(Inches(w) * cw / total))
    for j, htext in enumerate(tbl["headers"]):
        c = table.cell(0, j)
        c.fill.solid(); c.fill.fore_color.rgb = PRIM
        c.text_frame.word_wrap = True
        p = c.text_frame.paragraphs[0]
        r = p.add_run(); r.text = htext
        set_font(r, header_size, bold=True, color=WHITE)
        c.vertical_anchor = MSO_ANCHOR.MIDDLE
    for i, row in enumerate(tbl["rows"], start=1):
        for j, val in enumerate(row):
            c = table.cell(i, j)
            c.fill.solid()
            c.fill.fore_color.rgb = WHITE if i % 2 else LIGHT
            c.text_frame.word_wrap = True
            p = c.text_frame.paragraphs[0]
            r = p.add_run(); r.text = str(val)
            set_font(r, font_size, color=DARK)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
    return shape

def add_wireframe(slide, s):
    key = s["image"]
    meta = WF[key]
    # 左列要点
    add_bullets(slide, s, 0.55, 1.55, 3.9, size=14, line_gap=10)
    # 右侧线框图（16:9）
    img_w = 8.35
    img = slide.shapes.add_picture(f"slides/{meta['file']}.png", Inches(4.55), Inches(1.5), width=Inches(img_w))
    cap = add_box(slide, 4.55, 1.5 + img.height / EMU_IN + 0.05, img_w, 0.4)
    p = cap.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = f"线框示意图：{meta['title']}（虚构示例值）"
    set_font(r, 11, color=GRAY)

def build():
    prs = Presentation()
    prs.slide_width = Inches(SW)
    prs.slide_height = Inches(SH)
    blank = prs.slide_layouts[6]
    cp = prs.core_properties
    cp.author = ""
    cp.last_modified_by = ""
    cp.title = "会员空间平台 · 运营主管培训"
    cp.comments = "案例与数据均为虚构示例值"

    for idx, s in enumerate(SLIDES, start=1):
        slide = prs.slides.add_slide(blank)
        chrome(slide, s, idx)
        add_chapter_tag(slide, s)

        if s["id"] == "P01":  # 封面（无左侧竖线/无衬底，按 AI 味禁用清单）
            tf = add_box(slide, 0.95, 2.55, 11.8, 2.0)
            p = tf.paragraphs[0]
            r = p.add_run(); r.text = "会员空间平台 · 运营主管培训"
            set_font(r, 40, bold=True, color=DARK)
            p2 = tf.add_paragraph()
            r2 = p2.add_run(); r2.text = "审批处理、带教看板与认证评估"
            set_font(r2, 24, color=PRIM)
            tf2 = add_box(slide, 0.95, 4.9, 11.8, 1.2)
            for line in ["授课对象：运营主管 ｜ 时长：约 90 分钟 ｜ 共 28 页 · 每页附讲师备注",
                         "内部培训材料：案例全部虚构，界面为线框示意图，阈值为示例值"]:
                p = tf2.paragraphs[0] if line.startswith("授课对象") else tf2.add_paragraph()
                r = p.add_run(); r.text = line
                set_font(r, 15, color=GRAY)
        elif s.get("image"):
            add_wireframe(slide, s)
        else:
            y = 1.6
            if s.get("table"):
                if s["id"] == "P20":
                    add_table(slide, s["table"], 0.55, y, 12.25,
                              col_w=[0.7, 2.2, 2.8, 1.6, 2.9, 1.5], font_size=10.5, header_size=11)
                    y = y + 0.45 * 4 + 0.25
                    add_bullets(slide, s, 0.55, y, 12.2, size=14, line_gap=6)
                else:  # P03 / P05
                    add_table(slide, s["table"], 0.55, y, 12.25, font_size=12, header_size=12)
                    y = y + 0.42 * (len(s["table"]["rows"]) + 1) + 0.3
                    add_bullets(slide, s, 0.55, y, 12.2, size=13, line_gap=5)
            else:
                add_bullets(slide, s, 0.55, 1.7, 12.2, size=17, line_gap=14)

        # 讲师备注（逐字稿）
        notes = slide.notes_slide.notes_text_frame
        notes.text = s["note"]

    prs.save("member-space-supervisor-training.pptx")
    print(f"saved member-space-supervisor-training.pptx slides={len(prs.slides.__iter__.__self__._sldIdLst)}")

def gen_register():
    lines = ["# 页面登记表（Page Register）", "",
             "28 页；每页绑定讲师备注（page id 锁定，修订不得脱离）。", "",
             "| 页 id | 章节 | 标题 | 有无讲师备注 |", "|---|---|---|---|"]
    for s in SLIDES:
        ch = "前置/收尾" if s["chapter"] == 0 else CHAPTERS[s["chapter"] - 1]
        has_note = "有" if s["note"].strip() else "无"
        lines.append(f"| {s['id']} | {ch} | {s['title']} | {has_note} |")
    open("page_register.md", "w", encoding="utf-8").write("\n".join(lines) + "\n")

def gen_notes():
    lines = ["# 讲师备注（Instructor Notes）", "",
             "每页备注含【时长】与【讲稿】（逐字稿级）与【教学动作】；合计约 90 分钟。", ""]
    for s in SLIDES:
        lines += [f"## {s['id']} {s['title']}", "", s["note"], ""]
    open("instructor_notes.md", "w", encoding="utf-8").write("\n".join(lines) + "\n")

if __name__ == "__main__":
    build()
    gen_register()
    gen_notes()
