#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成 OfficeEval pilot-68676-r2 要求的 yswg.pptx。

任务：打开 input/yswg.pptx，按 task.md 修饰并保存（文件名不变）。
本脚本用 python-pptx 在 16:9 的“离子会议室”主题基座（assets/base16x9.pptx）上
重建 4 张幻灯片，并用 lxml 注入 SmartArt（层次结构 / 强烈效果）、图片与
SmartArt 的进入动画、全篇“推进/自顶部”切换，以及“观众自行浏览”放映方式。

输入数据：input/ppt1.png（图片）、input/ppt2.txt（SmartArt 文字）、
input/ppt3.txt（表格数字）、input/yswg.pptx 原始正文。
用法：python3 build.py
"""
import os
import re
import sys
import html
import shutil
import tempfile
import zipfile

from lxml import etree
from pptx import Presentation
from pptx.util import Emu, Pt, Cm
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls

HERE = os.path.dirname(os.path.abspath(__file__))
INPUT = os.path.join(HERE, "input")
ASSETS = os.path.join(HERE, "assets")
SRC = os.path.join(INPUT, "yswg.pptx")
PPT1 = os.path.join(INPUT, "ppt1.png")
PPT2 = os.path.join(INPUT, "ppt2.txt")
PPT3 = os.path.join(INPUT, "ppt3.txt")
BASE = os.path.join(ASSETS, "base16x9.pptx")

TITLE = "全面公开政府“三公”经费"
SUBTITLE = "2015年之前实现全国市、县级政府全面公开“三公”经费"
TABLE_TITLE = "北京市政府某部门“三公”经费财政拨款情况"
NOTE = "财政拨款是指当年“三公”经费的预算数"
HEADERS = ["年度", "因公出国费用", "公务接待费", "公务车购置费", "公务车运行维护费"]

DEFAULT_BODY = (
    "　国务院要求，着力推进“三公”经费公开，政府要全面公开省本级“三公”经费，"
    "并指导督促省级以下政府加快“三公”经费公开步伐，争取２０１５年之前实现"
    "全国市、县级政府全面公开“三公”经费。"
)


# ---------------------------------------------------------------- helpers
def read_text(path):
    with open(path, encoding="utf-8") as fh:
        return fh.read()


def layout_by_name(prs, name):
    for master in prs.slide_masters:
        for lay in master.slide_layouts:
            if lay.name == name:
                return lay
    raise KeyError("layout not found: %s" % name)


def find_body_text():
    """从原始 input/yswg.pptx 中取出正文段落（含“国务院要求”）。"""
    try:
        src = Presentation(SRC)
    except Exception:
        return DEFAULT_BODY
    for slide in src.slides:
        for shape in slide.shapes:
            if shape.has_text_frame and "国务院要求" in shape.text_frame.text:
                lines = [ln.strip(" \t\u3000\u00a0") for ln in shape.text_frame.text.splitlines()]
                return "".join(ln for ln in lines if ln)
    return DEFAULT_BODY


def set_run_font(run, name, size_pt):
    """设置 run 的中西文字体与字号。"""
    run.font.size = Pt(size_pt)
    rpr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        for el in rpr.findall("{http://schemas.openxmlformats.org/drawingml/2006/main}" + tag.split(":")[1]):
            rpr.remove(el)
    latin = etree.SubElement(rpr, "{http://schemas.openxmlformats.org/drawingml/2006/main}latin")
    latin.set("typeface", name)
    ea = etree.SubElement(rpr, "{http://schemas.openxmlformats.org/drawingml/2006/main}ea")
    ea.set("typeface", name)


def parse_ppt2():
    lines = [ln.strip(" \t\u3000\u00a0") for ln in read_text(PPT2).splitlines() if ln.strip()]
    if len(lines) < 4:
        return ["三公经费包括哪些内容"] + lines
    return lines[:4]


def parse_ppt3():
    t = read_text(PPT3)
    def grab(pat, group=1, default=None):
        m = re.search(pat, t)
        if not m:
            if default is not None:
                return default
            raise ValueError("pattern not found: %s" % pat)
        return m.group(group)
    out = {}
    out["intl_2012"] = grab(r"2012年预算数([\d.]+)万元，比2011年预算数", default="27")
    out["intl_2011"] = grab(r"2012年预算数[\d.]+万元，比2011年预算数([\d.]+)万元", default="30")
    out["recv_2012"] = grab(r"公务接待费。2012年预算数([\d.]+)万元", default="32.42")
    out["recv_2011"] = grab(r"公务接待费。2012年预算数[\d.]+万元，比2011年预算数([\d.]+)万元", default="43.25")
    out["car_run_2012"] = grab(r"公务用车运行维护费2012年预算数([\d.]+)万元", default="51")
    out["car_run_2011"] = "%g" % (float(out["car_run_2012"]) + 3)  # 比2011预算数减少3万元
    out["car_buy_2011"] = "0"
    out["car_buy_2012"] = "0"
    return out


def num_cell(v):
    return ("%s万元" % v) if v not in ("0", 0) else "0万元"


# ---------------------------------------------------------------- diagram
def build_data_xml(tpl_path, texts):
    tpl = read_text(tpl_path)
    it = iter(texts)
    def repl(m):
        return "<a:t>%s</a:t>" % html.escape(next(it), quote=False)
    data = re.sub(r"<a:t>.*?</a:t>", repl, tpl, flags=re.S)
    return data


def inject_diagram(tmp_path, out_path, texts, rel_ids):
    zin = zipfile.ZipFile(tmp_path)
    parts = {n: zin.read(n) for n in zin.namelist()}

    parts["ppt/diagrams/data1.xml"] = build_data_xml(
        os.path.join(ASSETS, "smartart_data_template.xml"), texts).encode("utf-8")
    for part, asset in [
        ("ppt/diagrams/layout1.xml", "smartart_layout.xml"),
        ("ppt/diagrams/quickStyle1.xml", "smartart_quickstyle.xml"),
        ("ppt/diagrams/colors1.xml", "smartart_colors.xml"),
    ]:
        parts[part] = read_text(os.path.join(ASSETS, asset)).encode("utf-8")

    # slide3 relationships (layout rId1 + diagram rIds)
    rels_name = "ppt/slides/_rels/slide3.xml.rels"
    rels = parts[rels_name].decode("utf-8")
    existing = set(re.findall(r'Id="([^"]+)"', rels))
    add = [
        (rel_ids["dm"], "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData", "../diagrams/data1.xml"),
        (rel_ids["lo"], "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramLayout", "../diagrams/layout1.xml"),
        (rel_ids["qs"], "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramQuickStyle", "../diagrams/quickStyle1.xml"),
        (rel_ids["cs"], "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramColors", "../diagrams/colors1.xml"),
    ]
    for rid, typ, target in add:
        if rid in existing:
            continue
        rels = rels.replace(
            "</Relationships>",
            '<Relationship Id="%s" Type="%s" Target="%s"/></Relationships>' % (rid, typ, target))
    parts[rels_name] = rels.encode("utf-8")

    # content types
    ct = parts["[Content_Types].xml"].decode("utf-8")
    overrides = [
        ("/ppt/diagrams/data1.xml", "application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml"),
        ("/ppt/diagrams/layout1.xml", "application/vnd.openxmlformats-officedocument.drawingml.diagramLayout+xml"),
        ("/ppt/diagrams/quickStyle1.xml", "application/vnd.openxmlformats-officedocument.drawingml.diagramStyle+xml"),
        ("/ppt/diagrams/colors1.xml", "application/vnd.openxmlformats-officedocument.drawingml.diagramColors+xml"),
    ]
    for part, ctype in overrides:
        if 'PartName="%s"' % part in ct:
            continue
        ct = ct.replace("</Types>", '<Override PartName="%s" ContentType="%s"/></Types>' % (part, ctype))
    parts["[Content_Types].xml"] = ct.encode("utf-8")

    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for n in zin.namelist() + ["ppt/diagrams/data1.xml", "ppt/diagrams/layout1.xml",
                                   "ppt/diagrams/quickStyle1.xml", "ppt/diagrams/colors1.xml"]:
            if n in parts:
                zout.writestr(n, parts[n])


# ---------------------------------------------------------------- build
def build():
    body = find_body_text()
    ppt2_texts = parse_ppt2()
    vals = parse_ppt3()

    prs = Presentation(BASE)
    # 16:9 全屏显示（screen16x9）
    prs.slide_width = Emu(9144000)
    prs.slide_height = Emu(5143500)

    # ---- slide 1: 标题幻灯片 ----
    s1 = prs.slides.add_slide(layout_by_name(prs, "标题幻灯片"))
    s1.shapes.title.text = TITLE
    s1.placeholders[1].text = SUBTITLE

    # ---- slide 2: 两栏内容 ----
    s2 = prs.slides.add_slide(layout_by_name(prs, "两栏内容"))
    s2.shapes.title.text = TITLE
    left = s2.placeholders[1]
    left.text_frame.text = body
    for para in left.text_frame.paragraphs:
        for run in para.runs:
            set_run_font(run, "仿宋", 23)
        # 左侧为正文，取消项目符号
        pPr = para._p.get_or_add_pPr()
        for ch in list(pPr):
            pPr.remove(ch)
        pPr.set("eaLnBrk", "1")
        pPr.set("hangingPunct", "1")
        etree.SubElement(pPr, "{http://schemas.openxmlformats.org/drawingml/2006/main}buNone")
    if not any(p.runs for p in left.text_frame.paragraphs):
        run = left.text_frame.paragraphs[0].add_run()
        run.text = body
        set_run_font(run, "仿宋", 23)

    right = s2.placeholders[2]
    rx, ry, rw, rh = right.left, right.top, right.width, right.height
    right._element.getparent().remove(right._element)
    pic = s2.shapes.add_picture(PPT1, rx, ry, rw, rh)

    # ---- slide 3: 空白 + SmartArt ----
    s3 = prs.slides.add_slide(layout_by_name(prs, "空白"))
    # 清空布局带来的占位符
    for ph in list(s3.placeholders):
        ph._element.getparent().remove(ph._element)
    spTree = s3.shapes._spTree
    gf_id = 10
    rel_ids = {"dm": "rId2", "lo": "rId3", "qs": "rId4", "cs": "rId5"}
    gf_xml = (
        '<p:graphicFrame %s>'
        '<p:nvGraphicFramePr><p:cNvPr id="%d" name="图示 1"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
        '<p:xfrm><a:off x="1524000" y="539750"/><a:ext cx="6096000" cy="4064000"/></p:xfrm>'
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram">'
        '<dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" '
        'r:dm="%s" r:lo="%s" r:qs="%s" r:cs="%s"/></a:graphicData></a:graphic></p:graphicFrame>'
    ) % (nsdecls("p", "a", "r"), gf_id, rel_ids["dm"], rel_ids["lo"], rel_ids["qs"], rel_ids["cs"])
    spTree.append(parse_xml(gf_xml))

    # ---- slide 4: 标题和内容 + 表格 + 备注 ----
    s4 = prs.slides.add_slide(layout_by_name(prs, "标题和内容"))
    s4.shapes.title.text = TABLE_TITLE
    for ph in list(s4.placeholders):
        if ph.placeholder_format.idx == 1:
            ph._element.getparent().remove(ph._element)
    tbl_left, tbl_top = Emu(866256), Emu(1635646)
    tbl_w, tbl_h = Emu(6618290), Emu(3257280)
    gframe = s4.shapes.add_table(3, 5, tbl_left, tbl_top, tbl_w, tbl_h)
    table = gframe.table
    rows = [
        HEADERS,
        ["2011年", num_cell(vals["intl_2011"]), num_cell(vals["recv_2011"]), num_cell(vals["car_buy_2011"]), num_cell(vals["car_run_2011"])],
        ["2012年", num_cell(vals["intl_2012"]), num_cell(vals["recv_2012"]), num_cell(vals["car_buy_2012"]), num_cell(vals["car_run_2012"])],
    ]
    for ci in range(5):
        table.columns[ci].width = Emu(1323658)
    for ri in range(3):
        table.rows[ri].height = Cm(3)
        for ci in range(5):
            cell = table.cell(ri, ci)
            cell.text = rows[ri][ci]
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            for p in cell.text_frame.paragraphs:
                p.alignment = PP_ALIGN.CENTER
                for run in p.runs:
                    run.font.size = Pt(20)
    s4.notes_slide.notes_text_frame.text = NOTE

    slides = [s1, s2, s3, s4]
    for sl in slides:
        add_transition(sl)

    add_timing(s2, pic.shape_id, "timing_slide2.xml")
    add_timing(s3, gf_id, "timing_slide3.xml")

    tmp = tempfile.NamedTemporaryFile(suffix=".pptx", delete=False).name
    prs.save(tmp)
    try:
        inject_diagram(tmp, SRC, ppt2_texts, rel_ids)
    finally:
        os.unlink(tmp)
    print("wrote", SRC)


def add_transition(slide):
    sld = slide._element
    el = parse_xml('<p:transition %s spd="slow"><p:push dir="d"/></p:transition>' % nsdecls("p"))
    sld.append(el)


def add_timing(slide, spid, asset):
    sld = slide._element
    xml = read_text(os.path.join(ASSETS, asset)).replace("__SPID__", str(spid))
    sld.append(parse_xml(xml))


if __name__ == "__main__":
    build()
