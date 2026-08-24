from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


OUTPUT = Path("/home/tt/code/first/ROS2_C++专项学习方案_6周.docx")

FONT = "Noto Sans CJK SC"
MONO = "Noto Sans Mono CJK SC"
INK = "203040"
BLUE = "22577A"
BLUE_DARK = "173B57"
TEAL = "2A9D8F"
PALE_BLUE = "E8F1F7"
PALE_TEAL = "E7F4F1"
PALE_GOLD = "FFF5D8"
MUTED = "607080"
WHITE = "FFFFFF"
GRID = "B9C8D3"


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=100, start=130, bottom=100, end=130):
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for m, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{m}"))
        if node is None:
            node = OxmlElement(f"w:{m}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def set_table_borders(table, color=GRID, size="6"):
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        tag = borders.find(qn(f"w:{edge}"))
        if tag is None:
            tag = OxmlElement(f"w:{edge}")
            borders.append(tag)
        tag.set(qn("w:val"), "single")
        tag.set(qn("w:sz"), size)
        tag.set(qn("w:color"), color)


def mark_table_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = tr_pr.find(qn("w:tblHeader"))
    if tbl_header is None:
        tbl_header = OxmlElement("w:tblHeader")
        tr_pr.append(tbl_header)
    tbl_header.set(qn("w:val"), "true")


def set_table_widths(table, widths):
    table.autofit = False
    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.first_child_found_in("w:tblW")
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    total = sum(widths)
    tbl_w.set(qn("w:w"), str(total))
    tbl_w.set(qn("w:type"), "dxa")
    tbl_ind = tbl_pr.first_child_found_in("w:tblInd")
    if tbl_ind is None:
        tbl_ind = OxmlElement("w:tblInd")
        tbl_pr.append(tbl_ind)
    tbl_ind.set(qn("w:w"), "120")
    tbl_ind.set(qn("w:type"), "dxa")
    grid = table._tbl.tblGrid
    for child in list(grid):
        grid.remove(child)
    for width in widths:
        col = OxmlElement("w:gridCol")
        col.set(qn("w:w"), str(width))
        grid.append(col)
    for row in table.rows:
        for idx, cell in enumerate(row.cells):
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_w = tc_pr.first_child_found_in("w:tcW")
            if tc_w is None:
                tc_w = OxmlElement("w:tcW")
                tc_pr.append(tc_w)
            tc_w.set(qn("w:w"), str(widths[idx]))
            tc_w.set(qn("w:type"), "dxa")


def set_run_font(run, name=FONT, size=None, color=None, bold=None, italic=None):
    run.font.name = name
    run._element.get_or_add_rPr().rFonts.set(qn("w:ascii"), name)
    run._element.get_or_add_rPr().rFonts.set(qn("w:hAnsi"), name)
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), name)
    if size is not None:
        run.font.size = Pt(size)
    if color is not None:
        run.font.color.rgb = RGBColor.from_string(color)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic


def style_run(run, role="body"):
    if role == "code":
        set_run_font(run, MONO, 9.3, INK)
    elif role == "muted":
        set_run_font(run, FONT, 9.5, MUTED)
    elif role == "label":
        set_run_font(run, FONT, 10.5, BLUE_DARK, True)
    else:
        set_run_font(run, FONT, 10.5, INK)


def add_hyperlink(paragraph, text, url, color=BLUE, underline=True):
    part = paragraph.part
    r_id = part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    r_fonts = OxmlElement("w:rFonts")
    for key in ("ascii", "hAnsi", "eastAsia"):
        r_fonts.set(qn(f"w:{key}"), FONT)
    r_pr.append(r_fonts)
    c = OxmlElement("w:color")
    c.set(qn("w:val"), color)
    r_pr.append(c)
    if underline:
        u = OxmlElement("w:u")
        u.set(qn("w:val"), "single")
        r_pr.append(u)
    run.append(r_pr)
    text_node = OxmlElement("w:t")
    text_node.text = text
    run.append(text_node)
    hyperlink.append(run)
    paragraph._p.append(hyperlink)
    return hyperlink


def add_page_number(paragraph):
    run = paragraph.add_run()
    fld_char1 = OxmlElement("w:fldChar")
    fld_char1.set(qn("w:fldCharType"), "begin")
    instr_text = OxmlElement("w:instrText")
    instr_text.set(qn("xml:space"), "preserve")
    instr_text.text = "PAGE"
    fld_char2 = OxmlElement("w:fldChar")
    fld_char2.set(qn("w:fldCharType"), "end")
    run._r.append(fld_char1)
    run._r.append(instr_text)
    run._r.append(fld_char2)
    set_run_font(run, FONT, 9, MUTED)


def add_para(doc, text="", *, bold_prefix=None, style=None, before=0, after=6, line=1.25, keep=False):
    p = doc.add_paragraph(style=style)
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = line
    p.paragraph_format.keep_with_next = keep
    if bold_prefix and text.startswith(bold_prefix):
        r1 = p.add_run(bold_prefix)
        set_run_font(r1, FONT, 10.5, BLUE_DARK, True)
        r2 = p.add_run(text[len(bold_prefix):])
        style_run(r2)
    else:
        r = p.add_run(text)
        style_run(r)
    return p


def add_bullet(doc, text, level=0):
    style = "List Bullet" if level == 0 else "List Bullet 2"
    return add_para(doc, text, style=style, after=3.5, line=1.2)


def add_number(doc, text, level=0):
    style = "List Number" if level == 0 else "List Number 2"
    return add_para(doc, text, style=style, after=4, line=1.2)


def create_decimal_num_id(document):
    """Create a real, independent Word numbering definition starting at 1."""
    numbering = document.part.numbering_part.element
    abstract_ids = [
        int(node.get(qn("w:abstractNumId")))
        for node in numbering.findall(qn("w:abstractNum"))
    ]
    num_ids = [
        int(node.get(qn("w:numId")))
        for node in numbering.findall(qn("w:num"))
    ]
    abstract_id = (max(abstract_ids) + 1) if abstract_ids else 0
    num_id = (max(num_ids) + 1) if num_ids else 1

    abstract = OxmlElement("w:abstractNum")
    abstract.set(qn("w:abstractNumId"), str(abstract_id))
    multi = OxmlElement("w:multiLevelType")
    multi.set(qn("w:val"), "singleLevel")
    abstract.append(multi)
    lvl = OxmlElement("w:lvl")
    lvl.set(qn("w:ilvl"), "0")
    start = OxmlElement("w:start")
    start.set(qn("w:val"), "1")
    lvl.append(start)
    num_fmt = OxmlElement("w:numFmt")
    num_fmt.set(qn("w:val"), "decimal")
    lvl.append(num_fmt)
    lvl_text = OxmlElement("w:lvlText")
    lvl_text.set(qn("w:val"), "%1.")
    lvl.append(lvl_text)
    lvl_jc = OxmlElement("w:lvlJc")
    lvl_jc.set(qn("w:val"), "left")
    lvl.append(lvl_jc)
    p_pr = OxmlElement("w:pPr")
    tabs = OxmlElement("w:tabs")
    tab = OxmlElement("w:tab")
    tab.set(qn("w:val"), "num")
    tab.set(qn("w:pos"), "540")
    tabs.append(tab)
    p_pr.append(tabs)
    ind = OxmlElement("w:ind")
    ind.set(qn("w:left"), "540")
    ind.set(qn("w:hanging"), "270")
    p_pr.append(ind)
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:after"), "80")
    spacing.set(qn("w:line"), "290")
    spacing.set(qn("w:lineRule"), "auto")
    p_pr.append(spacing)
    lvl.append(p_pr)
    r_pr = OxmlElement("w:rPr")
    fonts = OxmlElement("w:rFonts")
    for key in ("ascii", "hAnsi", "eastAsia"):
        fonts.set(qn(f"w:{key}"), FONT)
    r_pr.append(fonts)
    lvl.append(r_pr)
    abstract.append(lvl)
    numbering.append(abstract)

    num = OxmlElement("w:num")
    num.set(qn("w:numId"), str(num_id))
    abstract_ref = OxmlElement("w:abstractNumId")
    abstract_ref.set(qn("w:val"), str(abstract_id))
    num.append(abstract_ref)
    numbering.append(num)
    return num_id


def apply_numbering(paragraph, num_id):
    p_pr = paragraph._p.get_or_add_pPr()
    num_pr = p_pr.find(qn("w:numPr"))
    if num_pr is None:
        num_pr = OxmlElement("w:numPr")
        p_pr.append(num_pr)
    ilvl = num_pr.find(qn("w:ilvl"))
    if ilvl is None:
        ilvl = OxmlElement("w:ilvl")
        num_pr.append(ilvl)
    ilvl.set(qn("w:val"), "0")
    num_id_node = num_pr.find(qn("w:numId"))
    if num_id_node is None:
        num_id_node = OxmlElement("w:numId")
        num_pr.append(num_id_node)
    num_id_node.set(qn("w:val"), str(num_id))


def add_code_block(doc, lines):
    for i, line in enumerate(lines.splitlines()):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.22)
        p.paragraph_format.right_indent = Inches(0.12)
        p.paragraph_format.space_before = Pt(4 if i == 0 else 0)
        p.paragraph_format.space_after = Pt(4 if i == len(lines.splitlines()) - 1 else 0)
        p.paragraph_format.line_spacing = 1.05
        pPr = p._p.get_or_add_pPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:fill"), "F2F5F7")
        pPr.append(shd)
        r = p.add_run(line if line else " ")
        style_run(r, "code")


def add_callout(doc, label, text, fill=PALE_BLUE):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.right_indent = Inches(0.08)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(8)
    p.paragraph_format.line_spacing = 1.22
    p_pr = p._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    p_pr.append(shd)
    p_bdr = OxmlElement("w:pBdr")
    left = OxmlElement("w:left")
    left.set(qn("w:val"), "single")
    left.set(qn("w:sz"), "18")
    left.set(qn("w:space"), "8")
    left.set(qn("w:color"), TEAL)
    p_bdr.append(left)
    p_pr.append(p_bdr)
    r1 = p.add_run(label + "  ")
    set_run_font(r1, FONT, 10.5, BLUE_DARK, True)
    r2 = p.add_run(text)
    set_run_font(r2, FONT, 10.5, INK)
    return p


def add_source(doc, name, description, url):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.line_spacing = 1.2
    r = p.add_run(name + "：")
    set_run_font(r, FONT, 10.5, BLUE_DARK, True)
    r = p.add_run(description + " ")
    style_run(r)
    add_hyperlink(p, "打开链接", url)
    return p


doc = Document()
section = doc.sections[0]
section.page_width = Inches(8.5)
section.page_height = Inches(11)
section.top_margin = Inches(0.85)
section.bottom_margin = Inches(0.8)
section.left_margin = Inches(1.0)
section.right_margin = Inches(1.0)
section.header_distance = Inches(0.45)
section.footer_distance = Inches(0.45)

# Core styles: compact_reference_guide resolved tokens.
normal = doc.styles["Normal"]
normal.font.name = FONT
normal._element.rPr.rFonts.set(qn("w:ascii"), FONT)
normal._element.rPr.rFonts.set(qn("w:hAnsi"), FONT)
normal._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
normal.font.size = Pt(10.5)
normal.font.color.rgb = RGBColor.from_string(INK)
normal.paragraph_format.space_after = Pt(6)
normal.paragraph_format.line_spacing = 1.25

for style_name, size, color, before, after in (
    ("Title", 29, BLUE_DARK, 0, 8),
    ("Subtitle", 14, MUTED, 0, 10),
    ("Heading 1", 16, BLUE, 18, 9),
    ("Heading 2", 13, BLUE, 14, 7),
    ("Heading 3", 11.5, BLUE_DARK, 10, 5),
):
    st = doc.styles[style_name]
    st.font.name = FONT
    st._element.rPr.rFonts.set(qn("w:ascii"), FONT)
    st._element.rPr.rFonts.set(qn("w:hAnsi"), FONT)
    st._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    st.font.size = Pt(size)
    st.font.color.rgb = RGBColor.from_string(color)
    st.font.bold = style_name != "Subtitle"
    st.paragraph_format.space_before = Pt(before)
    st.paragraph_format.space_after = Pt(after)
    st.paragraph_format.keep_with_next = True

for style_name in ("List Bullet", "List Bullet 2", "List Number", "List Number 2"):
    st = doc.styles[style_name]
    st.font.name = FONT
    st._element.rPr.rFonts.set(qn("w:ascii"), FONT)
    st._element.rPr.rFonts.set(qn("w:hAnsi"), FONT)
    st._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    st.font.size = Pt(10.5)
    st.paragraph_format.space_after = Pt(4)
    st.paragraph_format.line_spacing = 1.2

# Quiet running header/footer.
header = section.header.paragraphs[0]
header.text = "ROS2 C++ 专项学习方案"
header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
header.paragraph_format.space_after = Pt(2)
for run in header.runs:
    set_run_font(run, FONT, 8.8, MUTED)
footer = section.footer.paragraphs[0]
footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
r = footer.add_run("第 ")
set_run_font(r, FONT, 9, MUTED)
add_page_number(footer)
r = footer.add_run(" 页")
set_run_font(r, FONT, 9, MUTED)

# Cover: editorial-cover inspired, without decorative header rule.
p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(64)
p.paragraph_format.space_after = Pt(12)
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("机器人系统开发 · 第一阶段")
set_run_font(r, FONT, 11, TEAL, True)

p = doc.add_paragraph(style="Title")
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("ROS2 C++专项学习方案")
set_run_font(r, FONT, 29, BLUE_DARK, True)

p = doc.add_paragraph(style="Subtitle")
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("6周：从“学过C++”到独立完成ROS2小型系统")
set_run_font(r, FONT, 14, MUTED)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(18)
p.paragraph_format.space_after = Pt(20)
r = p.add_run("每周 10—20 小时  ·  以 rclcpp 实践为主  ·  面向机器人实习")
set_run_font(r, FONT, 10.5, BLUE, True)

add_callout(doc, "适用目标", "机器人系统开发为基本盘，视觉感知为应用能力，边缘AI部署为差异化竞争力。本阶段只解决ROS2工程基础，不提前分散到Nav2、MoveIt2、复杂Gazebo或TensorRT。", PALE_TEAL)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(75)
r = p.add_run("制定日期：2026年8月23日")
set_run_font(r, FONT, 10, MUTED)
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("版本：1.0")
set_run_font(r, FONT, 9.5, MUTED)

doc.add_page_break()

doc.add_heading("一、先给结论", level=1)
add_callout(doc, "结论", "现在开始ROS2。C++不再单独闭门学习，而是在ROS2节点、CMake、回调和调试中继续巩固。六周后如果通过文档中的验收门槛，就进入RGB-D、相机几何和三维定位阶段。", PALE_TEAL)

add_para(doc, "六周结束时，你应该能独立完成：", keep=True)
for item in (
    "建立ROS2工作空间，创建、编译、运行ament_cmake C++功能包。",
    "使用rclcpp编写Topic、Service、Action、Parameter和Timer。",
    "设计自定义msg/srv/action，并正确维护package.xml与CMakeLists.txt。",
    "使用Launch、YAML参数、Namespace、Remapping和基础QoS组织多节点系统。",
    "使用TF2完成相机坐标系到机器人基坐标系的变换，并用RViz2检查。",
    "使用rosbag2复现实验，利用ROS2 CLI、日志和GDB定位常见问题。",
    "整理一个可公开展示的小型仓库：代码、README、架构图、演示和验收记录齐全。",
):
    add_bullet(doc, item)

doc.add_heading("二、版本与环境选择", level=1)
add_para(doc, "先在Ubuntu终端执行：", keep=True)
add_code_block(doc, "lsb_release -a\nuname -a")

table = doc.add_table(rows=1, cols=3)
table.alignment = WD_TABLE_ALIGNMENT.LEFT
table.style = "Table Grid"
hdr = table.rows[0].cells
for i, text in enumerate(("你的系统", "建议组合", "说明")):
    hdr[i].text = text
    set_cell_shading(hdr[i], BLUE)
    for run in hdr[i].paragraphs[0].runs:
        set_run_font(run, FONT, 10, WHITE, True)
    hdr[i].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
mark_table_header(table.rows[0])
rows = (
    ("Ubuntu 24.04", "ROS2 Jazzy", "优先选择；当前官方推荐的LTS路线。"),
    ("Ubuntu 22.04", "ROS2 Humble", "可以继续使用；不要混用Jazzy教程中的安装命令。"),
    ("其他版本", "先不要硬装", "优先换到匹配的原生Ubuntu或使用容器做隔离。"),
)
for row_data in rows:
    cells = table.add_row().cells
    for i, text in enumerate(row_data):
        cells[i].text = text
        cells[i].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_margins(cells[i])
        for run in cells[i].paragraphs[0].runs:
            set_run_font(run, FONT, 9.7, INK, i == 1)
set_table_widths(table, [1900, 1900, 5560])
set_table_borders(table)

add_callout(doc, "环境原则", "优先使用双系统中的原生Ubuntu，不以Windows或WSL作为主学习环境；安装步骤只跟对应发行版的官方页面。不要把Humble、Jazzy、Rolling的命令和软件源混在一起。", PALE_GOLD)

doc.add_heading("三、去哪里学习：只保留四类资源", level=1)
add_para(doc, "不要同时追五六套视频。采用“一个主教材＋一个中文辅助＋一个源码库”的组合。", keep=True)

doc.add_heading("1. 主教材：ROS2官方文档", level=2)
add_source(doc, "ROS版本总览", "确认当前LTS、支持周期和平台。", "https://docs.ros.org/index.html")
add_source(doc, "Jazzy文档首页", "Ubuntu 24.04用户从这里进入安装、教程和How-to。", "https://docs.ros.org/en/jazzy/")
add_source(doc, "Jazzy教程目录", "按 Beginner: CLI Tools → Beginner: Client Libraries → Intermediate 顺序学习。", "https://docs.ros.org/en/jazzy/Tutorials.html")
add_source(doc, "Humble文档首页", "Ubuntu 22.04用户使用这一套，页面版本不要切错。", "https://docs.ros.org/en/humble/")
add_source(doc, "接口选择说明", "弄清Topic、Service、Action分别适合什么通信。", "https://docs.ros.org/en/jazzy/How-To-Guides/Topics-Services-Actions.html")

doc.add_heading("2. 中文辅助：鱼香ROS", level=2)
add_source(doc, "动手学ROS2仓库", "中文讲解和配套代码，主体基于Humble；适合辅助理解，不替代你所用版本的官方命令。", "https://github.com/fishros/d2l-ros2")
add_source(doc, "鱼香ROS资料入口", "教程、视频和安装工具索引。安装主环境仍建议对照官方步骤。", "https://www.fishros.com/docs/")

doc.add_heading("3. 快速概览：古月ROS2入门21讲", level=2)
add_source(doc, "古月ROS2入门21讲", "适合前两周建立概念图；只看与本周主题相关的视频，不连续刷完整套。", "https://www.bilibili.com/list/ml2808259149?bvid=BV16B4y1Q7jQ")
add_source(doc, "古月居配套资料", "查课程代码和命令，注意其示例版本与自己的发行版是否一致。", "https://dev.guyuehome.com/ROS2_Book/0.%E5%89%8D%E8%A8%80/")

doc.add_heading("4. 源码参考：ROS2官方examples", level=2)
add_source(doc, "ros2/examples", "完成教程后再对照最小rclcpp实现；不要直接下载、编译后就算完成。", "https://github.com/ros2/examples")

add_callout(doc, "每个知识点的学习顺序", "先读官方概念和教程 → 自己关掉网页重写一遍 → 改需求并制造错误 → 最后才对照中文教程或examples查漏。", PALE_BLUE)

doc.add_heading("四、每周时间分配", level=1)
table = doc.add_table(rows=1, cols=3)
table.alignment = WD_TABLE_ALIGNMENT.LEFT
table.style = "Table Grid"
for i, text in enumerate(("模块", "10小时/周", "20小时/周")):
    cell = table.rows[0].cells[i]
    cell.text = text
    set_cell_shading(cell, BLUE)
    for run in cell.paragraphs[0].runs:
        set_run_font(run, FONT, 10, WHITE, True)
mark_table_header(table.rows[0])
for row_data in (
    ("阅读/视频", "2小时", "3—4小时"),
    ("独立编码", "5小时", "10小时"),
    ("调试与变式练习", "2小时", "4小时"),
    ("README/复盘", "1小时", "2小时"),
):
    cells = table.add_row().cells
    for i, text in enumerate(row_data):
        cells[i].text = text
        cells[i].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_margins(cells[i])
        for run in cells[i].paragraphs[0].runs:
            set_run_font(run, FONT, 9.8, INK, i == 0)
set_table_widths(table, [3400, 2980, 2980])
set_table_borders(table)
add_para(doc, "建议安排为每周3次：第一次学概念并跑通；第二次关掉教程独立重写；第三次做变式、调试和文档。连续看视频不计为完成实践。", before=7)

doc.add_heading("五、六周执行方案", level=1)

doc.add_heading("第0周（半天至1天）：环境与仓库初始化", level=2)
add_para(doc, "目标：只解决环境可用性，不在安装上耗一整周。", keep=True)
add_para(doc, "学习与操作", bold_prefix="学习与操作")
for item in (
    "确认Ubuntu版本，进入对应发行版官方安装页面，安装Desktop版及开发工具。",
    "验证talker/listener；理解每个新终端都需要source环境。",
    "创建Git仓库ros2_cpp_learning，配置.gitignore排除build/、install/、log/。",
    "建立学习日志docs/weekly_log.md，每周记录问题、原因、解决过程和验收结果。",
):
    add_bullet(doc, item)
add_para(doc, "最低验收", bold_prefix="最低验收")
add_code_block(doc, "ros2 --help\nros2 run demo_nodes_cpp talker\nros2 run demo_nodes_cpp listener")
add_bullet(doc, "两个终端可以稳定通信；能够解释/opt/ros/<distro>/setup.bash的作用。")
add_bullet(doc, "仓库第一次提交完成，且git status中没有build/install/log。")

doc.add_heading("第1周：ROS图、CLI、工作空间与功能包", level=2)
add_para(doc, "本周重点：从“会运行ROS”变成“知道系统里有哪些节点、接口和数据”。")
add_para(doc, "去哪里学", bold_prefix="去哪里学")
add_bullet(doc, "官方Tutorials → Beginner: CLI Tools：nodes、topics、services、parameters、actions、rqt、rosbag。")
add_bullet(doc, "官方Tutorials → Beginner: Client Libraries：Using colcon、Creating a workspace、Creating a package。")
add_bullet(doc, "古月21讲只看命令行、工作空间、功能包和节点对应章节。")
add_para(doc, "实践任务", bold_prefix="实践任务")
for item in (
    "创建ros2_ws/src，创建ament_cmake包robot_basics。",
    "手工维护package.xml和CMakeLists.txt，编译一个hello_node。",
    "使用ros2 node/topic/interface命令查看系统；用rqt_graph画出运行图。",
    "故意制造一次缺依赖、可执行文件未安装、忘记source三类错误并记录排查过程。",
):
    add_bullet(doc, item)
add_para(doc, "验收标准", bold_prefix="验收标准")
for item in (
    "不看教程，能从空目录创建工作空间和C++包并成功运行。",
    "能解释src、build、install、log分别保存什么。",
    "能说出package.xml、CMakeLists.txt、source和colcon各自负责什么。",
):
    add_bullet(doc, item)
add_para(doc, "本周交付：robot_basics包＋第1周复盘＋一张rqt_graph截图。", bold_prefix="本周交付：")

doc.add_heading("第2周：rclcpp、Topic、Timer与回调", level=2)
add_para(doc, "本周重点：用C++独立写稳定的发布/订阅节点。")
add_para(doc, "去哪里学", bold_prefix="去哪里学")
add_bullet(doc, "官方Client Libraries中的C++ Publisher/Subscriber教程。")
add_bullet(doc, "完成后查看ros2/examples中的minimal_publisher与minimal_subscriber。")
add_para(doc, "实践任务", bold_prefix="实践任务")
for item in (
    "sensor_simulator_node：Timer以10 Hz发布模拟距离数据。",
    "filter_node：订阅原始数据，滑动平均后发布/filtered_distance。",
    "monitor_node：订阅处理结果，统计消息数、均值和超时。",
    "用ros2 topic echo/hz/info和日志验证；改变频率、队列深度和异常输入。",
):
    add_bullet(doc, item)
add_para(doc, "必须理解", bold_prefix="必须理解")
for item in (
    "为什么节点常继承rclcpp::Node；Publisher、Subscription和Timer为什么通常保存为成员。",
    "回调什么时候运行；std::bind、Lambda与shared_ptr在示例中分别做什么。",
    "消息频率、队列深度和处理速度不匹配时会出现什么现象。",
):
    add_bullet(doc, item)
add_para(doc, "验收标准", bold_prefix="验收标准")
for item in (
    "关掉网页后，在45分钟内独立完成一组C++发布/订阅节点。",
    "发布频率可通过参数或常量修改，接收端能检测1秒无数据超时。",
    "能使用GDB或日志定位一次空指针/越界/节点退出问题。",
):
    add_bullet(doc, item)
add_para(doc, "本周交付：3个C++节点＋运行截图＋错误排查记录。", bold_prefix="本周交付：")

doc.add_heading("第3周：Service、Action、Parameter与自定义接口", level=2)
add_para(doc, "本周重点：能根据任务性质选择接口，而不是所有通信都用Topic。")
add_para(doc, "去哪里学", bold_prefix="去哪里学")
add_bullet(doc, "官方C++ Service/Client、Action Server/Client、Parameter、自定义msg/srv教程。")
add_bullet(doc, "官方How-to：Interfaces (topics, services, actions)。")
add_para(doc, "实践任务", bold_prefix="实践任务")
for item in (
    "建立独立接口包robot_learning_interfaces。",
    "定义Target3D.msg：Header、类别、置信度、geometry_msgs/Point、valid。",
    "定义ResetFilter.srv：请求重置统计量，响应成功状态与说明。",
    "定义ApproachTarget.action：目标距离、反馈进度、最终结果；动作过程用定时器模拟。",
    "把filter_node的阈值、窗口大小和超时时间改为ROS2参数。",
):
    add_bullet(doc, item)
add_para(doc, "接口选择自测", bold_prefix="接口选择自测")
for item in (
    "连续传感器流 → Topic。",
    "立即完成的查询或开关 → Service。",
    "耗时、需要反馈、可取消的任务 → Action。",
):
    add_bullet(doc, item)
add_para(doc, "验收标准", bold_prefix="验收标准")
for item in (
    "自定义接口可以被另一个包find_package并正常使用。",
    "Action客户端能够接收反馈并取消任务，服务调用不会阻塞整个系统。",
    "能解释为什么接口包与业务节点包分开。",
):
    add_bullet(doc, item)
add_para(doc, "本周交付：接口包＋Service/Action示例＋接口选择说明。", bold_prefix="本周交付：")

doc.add_heading("第4周：Launch、YAML、QoS、rosbag2与系统组织", level=2)
add_para(doc, "本周重点：把零散节点变成可一键启动、可配置、可复现实验的小系统。")
add_para(doc, "去哪里学", bold_prefix="去哪里学")
add_bullet(doc, "官方Intermediate → Launch；官方CLI Tools中的参数、日志和录包章节。")
add_bullet(doc, "QoS先掌握reliability、durability、history、depth，不钻DDS实现细节。")
add_para(doc, "实践任务", bold_prefix="实践任务")
for item in (
    "建立robot_learning_bringup包，用一个Python Launch启动第2—3周全部节点。",
    "把频率、阈值、窗口大小、超时写入config/system.yaml。",
    "练习Namespace、Remapping和Launch Argument，让同一套节点可启动两组实例。",
    "录制/raw_distance、/filtered_distance、/target_3d，停止节点后回放并复现实验。",
    "模拟发布快、处理慢或网络丢包场景，对比不同QoS设置。",
):
    add_bullet(doc, item)
add_para(doc, "验收标准", bold_prefix="验收标准")
for item in (
    "ros2 launch一条命令启动全部节点，修改YAML即可改变行为。",
    "ros2 bag info能显示正确话题、时长和消息数量；回放时下游节点正常工作。",
    "能解释sensor data为何常偏向best effort，而重要状态为何可能选reliable。",
):
    add_bullet(doc, item)
add_para(doc, "本周交付：bringup包＋YAML＋一份rosbag＋QoS对比记录。", bold_prefix="本周交付：")

doc.add_heading("第5周：TF2、时间戳、坐标系与RViz2", level=2)
add_para(doc, "本周重点：为后续RGB-D三维定位打地基。这一周比Gazebo、Nav2和MoveIt2更重要。")
add_para(doc, "去哪里学", bold_prefix="去哪里学")
add_bullet(doc, "官方Intermediate → tf2：静态广播、动态广播、监听、添加坐标系、时间。")
add_bullet(doc, "只补齐变换链路所需的Eigen/四元数基础，不在本周深入手眼标定。")
add_para(doc, "实践任务", bold_prefix="实践任务")
for item in (
    "建立map（可选）→ base_link → camera_link → target的TF树。",
    "发布base_link到camera_link的静态变换；发布或计算target动态坐标。",
    "target_localizer_node接收相机坐标中的Target3D，并转换到base_link。",
    "在RViz2中显示坐标轴和目标点；故意反转父子坐标系并观察错误。",
    "处理时间戳过旧、目标无效、TF暂不可用三类情况。",
):
    add_bullet(doc, item)
add_para(doc, "验收标准", bold_prefix="验收标准")
for item in (
    "能手画TF树，并解释T_base_camera和T_camera_base为什么不同。",
    "给定相机坐标点，程序能输出机器人基坐标下的位置。",
    "能用tf2_tools/view_frames或ros2 run tf2_ros tf2_echo检查变换。",
    "系统在TF暂时缺失时记录错误并继续运行，而不是直接崩溃。",
):
    add_bullet(doc, item)
add_para(doc, "本周交付：TF2转换节点＋RViz配置＋TF树截图＋错误案例。", bold_prefix="本周交付：")

doc.add_heading("第6周：综合项目、异常恢复与仓库交付", level=2)
add_para(doc, "本周重点：不再加新知识，把前五周内容收拢成一个能展示、能解释、能复现的项目。")
add_para(doc, "项目名称", bold_prefix="项目名称")
add_para(doc, "基于ROS2 C++与TF2的模拟目标三维定位和任务执行系统")
add_para(doc, "系统流程", bold_prefix="系统流程")
add_code_block(doc, "sensor_simulator_node\n        ↓  /target_camera（自定义消息）\ntarget_localizer_node  ←  TF2: base_link ↔ camera_link\n        ↓  /target_base\ndecision_node  ── Service: reset / enable\n        ↓  Action: approach_target（反馈、取消、超时）\nsystem_monitor_node  ── 统计频率、延迟、异常数")
add_para(doc, "硬性验收", bold_prefix="硬性验收")
for item in (
    "至少4个C++节点、1个独立接口包、1个bringup包。",
    "同时包含Topic、Service、Action、Parameter、自定义消息、Launch、YAML、TF2和rosbag2。",
    "至少处理：目标无效、数据超时、TF不可用、Action取消、节点重启五类情况。",
    "一条命令启动；新环境按README能在30分钟内复现。",
    "README包含架构图、节点与接口表、安装、运行、演示、问题复盘和个人工作说明。",
    "录制2—3分钟演示：启动、正常流程、故障注入、恢复、rosbag回放。",
):
    add_bullet(doc, item)
add_para(doc, "加分项（20小时/周再做）", bold_prefix="加分项（20小时/周再做）")
for item in (
    "加入Callback Group和MultiThreadedExecutor，对比单线程与多线程行为。",
    "加入基础单元测试或launch测试。",
    "统计消息端到端延迟、P95延迟、处理频率和丢弃数量。",
):
    add_bullet(doc, item)

doc.add_heading("六、推荐仓库结构", level=1)
add_code_block(doc, "ros2_cpp_learning/\n├── README.md\n├── docs/\n│   ├── architecture.md\n│   ├── debugging_notes.md\n│   └── weekly_log.md\n├── src/\n│   ├── robot_learning_interfaces/\n│   ├── sensor_simulator/\n│   ├── target_localizer/\n│   ├── task_manager/\n│   ├── system_monitor/\n│   └── robot_learning_bringup/\n│       ├── launch/\n│       ├── config/\n│       └── rviz/\n├── bags/              # 仅放小型示例或下载说明\n└── .gitignore")
add_callout(doc, "提交原则", "每周至少2—3次有意义的Git提交。不要一次性提交整个项目；提交信息应说明完成了什么，例如“feat: add timeout handling for target stream”。", PALE_BLUE)

doc.add_heading("七、每周通用验收模板", level=1)
add_para(doc, "每周末按以下顺序自测；只看懂、只跑通教程不算完成。")
for item in (
    "关掉教程：能否从空文件独立写出本周核心节点？",
    "改需求：能否修改话题名、频率、消息类型和参数而不推倒重来？",
    "做解释：能否向别人解释节点、接口、回调、构建和运行链路？",
    "造故障：能否主动制造至少两种错误并定位原因？",
    "做复现：清理build/install/log后能否重新编译并一键启动？",
    "做记录：README和weekly_log是否记录运行命令、截图、问题与解决方法？",
):
    add_number(doc, item)
add_callout(doc, "通过规则", "六项中至少通过五项，才进入下一周；未通过时只补缺口，不重新看整套课程。", PALE_GOLD)

doc.add_heading("八、调试清单", level=1)
doc.add_heading("编译失败", level=2)
for item in (
    "先看第一个error，不要从最后一行开始猜。",
    "检查find_package、ament_target_dependencies、target链接和install规则。",
    "检查package.xml依赖是否完整；执行rosdep install --from-paths src --ignore-src -r -y。",
    "只编译目标包：colcon build --packages-select <package> --event-handlers console_direct+。",
):
    add_bullet(doc, item)
doc.add_heading("运行或通信异常", level=2)
for item in (
    "检查是否按顺序source：先/opt/ros/<distro>/setup.bash，再工作空间install/setup.bash。",
    "用ros2 node list、topic list/info/echo/hz确认图中实际存在什么。",
    "检查消息类型、话题名、Namespace、Remapping和QoS是否一致。",
    "用rqt_graph、ros2 doctor、日志级别和GDB缩小范围。",
):
    add_bullet(doc, item)
doc.add_heading("TF2异常", level=2)
for item in (
    "先画父子坐标系和目标变换方向，再写代码。",
    "检查frame_id、child_frame_id、时间戳、单位和四元数是否合法。",
    "使用tf2_echo验证数值，不只凭RViz画面判断。",
):
    add_bullet(doc, item)

doc.add_heading("九、学习范围控制", level=1)
table = doc.add_table(rows=1, cols=3)
table.alignment = WD_TABLE_ALIGNMENT.LEFT
table.style = "Table Grid"
for i, text in enumerate(("必须掌握", "理解即可", "本阶段暂不学")):
    cell = table.rows[0].cells[i]
    cell.text = text
    set_cell_shading(cell, (TEAL, PALE_BLUE, PALE_GOLD)[i])
    for run in cell.paragraphs[0].runs:
        set_run_font(run, FONT, 10, WHITE if i == 0 else BLUE_DARK, True)
mark_table_header(table.rows[0])
row = table.add_row().cells
content = (
    "工作空间、ament_cmake、rclcpp、Topic、Service、Action、参数、自定义接口、Launch、YAML、QoS基础、TF2、rosbag2、CLI调试。",
    "Executor、Callback Group、Lifecycle、Composition、DDS/RMW关系、基础测试。",
    "Nav2、MoveIt2、复杂Gazebo、ros2_control、SLAM核心、PCL、TensorRT、CUDA、micro-ROS。",
)
for i, text in enumerate(content):
    row[i].text = text
    row[i].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    set_cell_margins(row[i], top=140, bottom=140)
    for run in row[i].paragraphs[0].runs:
        set_run_font(run, FONT, 9.5, INK)
set_table_widths(table, [3400, 2760, 3200])
set_table_borders(table)

doc.add_heading("十、六周后如何衔接主线项目", level=1)
add_para(doc, "通过六周验收后，进入下一阶段：机器人视觉与三维坐标。建议顺序：")
for item in (
    "第1—2周：针孔模型、内参、深度图、像素到相机三维坐标。",
    "第3周：OpenCV/Eigen与RGB-D数据处理。",
    "第4周：点云生成、滤波和相机坐标到base_link转换。",
    "之后：把目标检测模型接入detector_node，再恢复ONNX/TensorRT C++推理。",
):
    add_number(doc, item)
add_callout(doc, "进入下一阶段的门槛", "不看教程能在2小时内创建一个新的C++ ROS2包，完成自定义消息发布/订阅、参数、Launch和TF2转换，并能自己排查至少一种构建或运行错误。", PALE_TEAL)

doc.add_heading("十一、最后提醒", level=1)
for item in (
    "学习目标不是“看完一套ROS2课程”，而是“独立写出可运行、可调试、可复现的机器人软件模块”。",
    "视频用于降低理解门槛，官方文档用于确认当前版本，自己的仓库才是最终学习成果。",
    "遇到问题先记录现象、复现条件和错误日志，再搜索；不要只保存最终命令。",
    "六周内不购买机器人硬件。仿真数据、自己发布的模拟数据和现有电脑足够完成本阶段。",
):
    add_bullet(doc, item)

doc.add_heading("参考链接与版本说明", level=1)
add_para(doc, "链接核对日期：2026年8月23日。ROS2文档会更新；执行安装命令前再次确认页面顶部的发行版名称与自己的Ubuntu版本一致。", after=7)
sources = (
    ("ROS开发者文档与发行版总览", "https://docs.ros.org/index.html"),
    ("ROS2 Jazzy文档", "https://docs.ros.org/en/jazzy/"),
    ("ROS2 Jazzy Tutorials", "https://docs.ros.org/en/jazzy/Tutorials.html"),
    ("ROS2 Humble文档", "https://docs.ros.org/en/humble/"),
    ("ROS2接口选择How-to", "https://docs.ros.org/en/jazzy/How-To-Guides/Topics-Services-Actions.html"),
    ("ROS2官方examples", "https://github.com/ros2/examples"),
    ("鱼香ROS：动手学ROS2", "https://github.com/fishros/d2l-ros2"),
    ("古月ROS2入门21讲配套资料", "https://dev.guyuehome.com/ROS2_Book/0.%E5%89%8D%E8%A8%80/"),
)
for label, url in sources:
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(3)
    add_hyperlink(p, label, url)

# Keep headings with following content and avoid isolated rows.
for p in doc.paragraphs:
    if p.style.name.startswith("Heading"):
        p.paragraph_format.keep_with_next = True
    for run in p.runs:
        if run.font.name is None:
            set_run_font(run, FONT)

# Give each separated numbered sequence its own real numbering definition.
active_num_id = None
previous_was_numbered = False
for p in doc.paragraphs:
    is_numbered = p.style.name in ("List Number", "List Number 2")
    if is_numbered:
        if not previous_was_numbered:
            active_num_id = create_decimal_num_id(doc)
        apply_numbering(p, active_num_id)
    previous_was_numbered = is_numbered

doc.core_properties.title = "ROS2 C++专项学习方案（6周）"
doc.core_properties.subject = "面向机器人系统开发实习的ROS2学习路线"
doc.core_properties.author = "Codex"
doc.core_properties.keywords = "ROS2, C++, rclcpp, TF2, 机器人系统开发, 学习计划"
doc.save(OUTPUT)
print(OUTPUT)
