# -*- coding: utf-8 -*-
"""Build the DeepSeek Harness user manual (DOCX)."""

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

ACCENT = "1F3A5F"
ACCENT2 = "2E5C8A"
INK = "222222"
MUTED = "5F6B7A"
RULE = "C9D6E3"

LATIN = "Segoe UI"
EAST = "微软雅黑"
BODY_LATIN = "Segoe UI"
BODY_EAST = "宋体"

doc = Document()

# ---------- page setup ----------
sec = doc.sections[0]
sec.page_width = Cm(21.0)
sec.page_height = Cm(29.7)
sec.top_margin = Cm(2.4)
sec.bottom_margin = Cm(2.2)
sec.left_margin = Cm(2.6)
sec.right_margin = Cm(2.4)
sec.header_distance = Cm(1.3)
sec.footer_distance = Cm(1.2)

CONTENT_W = 21.0 - 2.6 - 2.4  # 16.0 cm


def set_run_fonts(run, latin, east, size=None, bold=None, color=None, italic=None):
    run.font.name = latin
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), latin)
    rFonts.set(qn("w:hAnsi"), latin)
    rFonts.set(qn("w:eastAsia"), east)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if italic is not None:
        run.font.italic = italic
    if color is not None:
        run.font.color.rgb = RGBColor.from_string(color)


# ---------- document defaults ----------
normal = doc.styles["Normal"]
normal.font.name = BODY_LATIN
normal.font.size = Pt(10.5)
normal.font.color.rgb = RGBColor.from_string(INK)
rPr = normal.element.get_or_add_rPr()
rFonts = rPr.find(qn("w:rFonts"))
if rFonts is None:
    rFonts = OxmlElement("w:rFonts")
    rPr.append(rFonts)
rFonts.set(qn("w:ascii"), BODY_LATIN)
rFonts.set(qn("w:hAnsi"), BODY_LATIN)
rFonts.set(qn("w:eastAsia"), BODY_EAST)
normal.paragraph_format.line_spacing = 1.4
normal.paragraph_format.space_after = Pt(6)
normal.paragraph_format.space_before = Pt(0)

# East Asian typography defaults are applied after the ordered-insert helpers.


# Schema order is significant for Word: children of pPr / tcPr / tblPr must
# follow the CT_PPr, CT_TcPr and CT_TblPr sequences.
PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl",
    "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens",
    "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE",
    "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind",
    "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection",
    "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr",
    "sectPr", "pPrChange",
]
TCPR_ORDER = [
    "cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd",
    "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark",
    "headers", "cellIns", "cellDel", "cellMerge", "tcPrChange",
]
TBLPR_ORDER = [
    "tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
    "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders",
    "shd", "tblLayout", "tblCellMar", "tblLook", "tblCaption", "tblDescription",
    "tblPrChange",
]
_ORDERS = {"pPr": PPR_ORDER, "tcPr": TCPR_ORDER, "tblPr": TBLPR_ORDER}


def insert_ordered(parent, child):
    order = _ORDERS.get(parent.tag.split("}")[-1])
    if order is None:
        parent.append(child)
        return
    tag = child.tag.split("}")[-1]
    if tag not in order:
        parent.append(child)
        return
    for existing in list(parent):
        if existing.tag == child.tag:
            parent.replace(existing, child)
            return
    idx = order.index(tag)
    for existing in list(parent):
        etag = existing.tag.split("}")[-1]
        if etag in order and order.index(etag) > idx:
            existing.addprevious(child)
            return
    parent.append(child)


# East Asian typography: allow CJK line breaking and punctuation tightening.
_pPrDefault = doc.styles.element.find(qn("w:docDefaults"))
if _pPrDefault is not None:
    _pPrHolder = _pPrDefault.find(qn("w:pPrDefault"))
    if _pPrHolder is not None:
        _ppr = _pPrHolder.find(qn("w:pPr"))
        if _ppr is None:
            _ppr = OxmlElement("w:pPr")
            _pPrHolder.append(_ppr)
        _kinsoku = OxmlElement("w:kinsoku")
        _kinsoku.set(qn("w:val"), "true")
        insert_ordered(_ppr, _kinsoku)
        _overflow = OxmlElement("w:overflowPunct")
        _overflow.set(qn("w:val"), "true")
        insert_ordered(_ppr, _overflow)


def shade(element_pr, color):
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color)
    insert_ordered(element_pr, shd)


def para_border_bottom(paragraph, color=RULE, size=6, space=4):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(size))
    bottom.set(qn("w:space"), str(space))
    bottom.set(qn("w:color"), color)
    pBdr.append(bottom)
    insert_ordered(pPr, pBdr)


def add_rich(paragraph, text, size=10.5, color=None, latin=BODY_LATIN, east=BODY_EAST, bold=False):
    """Render **bold** and `code` inline markup."""
    tokens = []
    i = 0
    buf = ""
    mode = None
    while i < len(text):
        if mode == "code":
            if text[i] == "`":
                tokens.append(("code", buf))
                buf = ""
                mode = None
                i += 1
            else:
                buf += text[i]
                i += 1
        elif mode == "bold":
            if text.startswith("**", i):
                tokens.append(("bold", buf))
                buf = ""
                mode = None
                i += 2
            else:
                buf += text[i]
                i += 1
        else:
            if text.startswith("**", i):
                if buf:
                    tokens.append((None, buf))
                    buf = ""
                mode = "bold"
                i += 2
            elif text[i] == "`":
                if buf:
                    tokens.append((None, buf))
                    buf = ""
                mode = "code"
                i += 1
            else:
                buf += text[i]
                i += 1
    if buf:
        tokens.append((mode, buf))
    for kind, chunk in tokens:
        run = paragraph.add_run(chunk)
        if kind == "code":
            set_run_fonts(run, "Consolas", EAST, size=size - 1, color="7A3E00", bold=bold)
        elif kind == "bold":
            set_run_fonts(run, latin, east, size=size, bold=True, color=color or INK)
        else:
            set_run_fonts(run, latin, east, size=size, bold=bold, color=color or INK)


def h1(text, new_page=False):
    p = doc.add_paragraph()
    p.paragraph_format.page_break_before = new_page
    p.paragraph_format.space_before = Pt(20)
    p.paragraph_format.space_after = Pt(10)
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.line_spacing = 1.15
    run = p.add_run(text)
    set_run_fonts(run, LATIN, EAST, size=17, bold=True, color=ACCENT)
    para_border_bottom(p, color="9DB4CC", size=8, space=6)
    p.style = doc.styles["Heading 1"]
    # re-apply direct formatting (style assignment may reset run formatting)
    p.runs[0].font.name = LATIN
    return p


def h2(text):
    p = doc.add_paragraph(style="Heading 2")
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.line_spacing = 1.2
    run = p.add_run(text)
    set_run_fonts(run, LATIN, EAST, size=12.5, bold=True, color=ACCENT2)
    return p


def body(text, space_after=6, size=10.5, color=None, align=None):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    if align is not None:
        p.alignment = align
    add_rich(p, text, size=size, color=color)
    return p


def bullet(text, level=0, size=10.5):
    p = doc.add_paragraph()
    left = 0.75 + 0.65 * level
    p.paragraph_format.left_indent = Cm(left)
    p.paragraph_format.first_line_indent = Cm(-0.45 if level == 0 else -0.4)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.35
    mark = "•  " if level == 0 else "–  "
    run = p.add_run(mark)
    set_run_fonts(run, LATIN, EAST, size=size, color=ACCENT2, bold=True)
    add_rich(p, text, size=size)
    return p


def step(num, text, size=10.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.8)
    p.paragraph_format.first_line_indent = Cm(-0.8)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.4
    run = p.add_run(f"{num}.  ")
    set_run_fonts(run, LATIN, EAST, size=size, bold=True, color=ACCENT)
    add_rich(p, text, size=size)
    return p


def code_block(lines):
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    table.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    cell = table.cell(0, 0)
    cell.width = Cm(CONTENT_W)
    tcPr = cell._tc.get_or_add_tcPr()
    shade(tcPr, "F4F6F8")
    borders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "DCE4EC")
        borders.append(el)
    insert_ordered(tcPr, borders)
    margins = OxmlElement("w:tcMar")
    for edge, val in (("top", 100), ("bottom", 100), ("left", 200), ("right", 160)):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        margins.append(el)
    insert_ordered(tcPr, margins)
    table_fixed_layout(table, [CONTENT_W])
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.2
    for idx, line in enumerate(lines):
        run = p.add_run(line)
        set_run_fonts(run, "Consolas", EAST, size=9, color="1F2933")
        if idx < len(lines) - 1:
            run.add_break()
    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_after = Pt(6)
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.line_spacing = Pt(6)
    return table


def callout(text, title=None, fill="EDF3F9", bar="2E5C8A"):
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    trPr = table.rows[0]._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))
    cell = table.cell(0, 0)
    cell.width = Cm(CONTENT_W)
    tcPr = cell._tc.get_or_add_tcPr()
    shade(tcPr, fill)
    borders = OxmlElement("w:tcBorders")
    for edge in ("top", "bottom", "right"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "nil")
        borders.append(el)
    left = OxmlElement("w:left")
    left.set(qn("w:val"), "single")
    left.set(qn("w:sz"), "18")
    left.set(qn("w:space"), "0")
    left.set(qn("w:color"), bar)
    borders.append(left)
    insert_ordered(tcPr, borders)
    margins = OxmlElement("w:tcMar")
    for edge, val in (("top", 120), ("bottom", 120), ("left", 200), ("right", 160)):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        margins.append(el)
    insert_ordered(tcPr, margins)
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.35
    if title:
        run = p.add_run(title + "  ")
        set_run_fonts(run, LATIN, EAST, size=9.5, bold=True, color=ACCENT)
    add_rich(p, text, size=9.5)
    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_after = Pt(2)
    spacer.paragraph_format.line_spacing = 1.0
    return table


def set_table_borders(table, color=RULE, size=4):
    tbl = table._tbl
    tblPr = tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), str(size))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        borders.append(el)
    insert_ordered(tblPr, borders)


def clear_table_borders(table):
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "nil")
        borders.append(el)
    insert_ordered(table._tbl.tblPr, borders)


def table_fixed_layout(table, widths_cm):
    tbl = table._tbl
    tblPr = tbl.tblPr
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    insert_ordered(tblPr, layout)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), str(int(sum(widths_cm) / 2.54 * 1440)))
    tblW.set(qn("w:type"), "dxa")
    insert_ordered(tblPr, tblW)
    for row in table.rows:
        for idx, cell in enumerate(row.cells):
            cell.width = Cm(widths_cm[idx])


def add_table(headers, rows, widths, header_fill=ACCENT, size=9.5, zebra=True):
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_borders(table)
    hdr = table.rows[0]
    trPr = hdr._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for idx, text in enumerate(headers):
        cell = hdr.cells[idx]
        cell.width = Cm(widths[idx])
        shade(cell._tc.get_or_add_tcPr(), header_fill)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.line_spacing = 1.2
        run = p.add_run(text)
        set_run_fonts(run, LATIN, EAST, size=size, bold=True, color="FFFFFF")
    for r_idx, row_data in enumerate(rows):
        row = table.add_row()
        trPr = row._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))
        for c_idx, text in enumerate(row_data):
            cell = row.cells[c_idx]
            cell.width = Cm(widths[c_idx])
            if zebra and r_idx % 2 == 1:
                shade(cell._tc.get_or_add_tcPr(), "F5F8FB")
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.line_spacing = 1.3
            add_rich(p, text, size=size)
    table_fixed_layout(table, widths)
    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_after = Pt(4)
    spacer.paragraph_format.line_spacing = 1.0
    return table


def add_field(paragraph, instr):
    run = paragraph.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr_el = OxmlElement("w:instrText")
    instr_el.set(qn("xml:space"), "preserve")
    instr_el.text = instr
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    txt = OxmlElement("w:t")
    txt.text = "1"
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_begin)
    run._r.append(instr_el)
    run._r.append(fld_sep)
    run._r.append(txt)
    run._r.append(fld_end)


# ---------- header / footer ----------
sec.different_first_page_header_footer = True

header = sec.header
hp = header.paragraphs[0]
hp.alignment = WD_ALIGN_PARAGRAPH.LEFT
hr = hp.add_run("DeepSeek Harness 使用说明")
set_run_fonts(hr, LATIN, EAST, size=8.5, color=MUTED)
hp.add_run("\t")
hr2 = hp.add_run("v0.2.2-rc.5 · Windows 桌面端")
set_run_fonts(hr2, LATIN, EAST, size=8.5, color=MUTED)
para_border_bottom(hp, color="DCE4EC", size=4, space=2)
# right-aligned tab stop
pPr = hp._p.get_or_add_pPr()
tabs = OxmlElement("w:tabs")
tab = OxmlElement("w:tab")
tab.set(qn("w:val"), "right")
tab.set(qn("w:pos"), str(int(CONTENT_W / 2.54 * 1440)))
tabs.append(tab)
insert_ordered(pPr, tabs)

footer = sec.footer
fp = footer.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = fp.add_run("")
set_run_fonts(r, LATIN, EAST, size=9, color=MUTED)
add_field(fp, " PAGE ")
fp.paragraph_format.space_before = Pt(2)

# ==================== COVER ====================
for _ in range(3):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.0

p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(2)
r = p.add_run("DeepSeek Harness")
set_run_fonts(r, LATIN, "微软雅黑", size=34, bold=True, color=ACCENT)

p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(18)
r = p.add_run("使用说明")
set_run_fonts(r, LATIN, "微软雅黑", size=24, bold=False, color=ACCENT2)
para_border_bottom(p, color="9DB4CC", size=10, space=10)

p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(60)
r = p.add_run("面向 Windows 桌面端的用户手册")
set_run_fonts(r, LATIN, "微软雅黑", size=12, color=MUTED)

meta_rows = [
    ("适用版本", "DeepSeek Harness 0.2.2-rc.5"),
    ("适用平台", "Windows 10 / 11 桌面端"),
    ("文档版本", "1.0"),
    ("更新日期", "2026 年 12 月"),
]
from docx.enum.text import WD_TAB_ALIGNMENT

for key, value in meta_rows:
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.line_spacing = 1.1
    p.paragraph_format.tab_stops.add_tab_stop(Cm(3.6), WD_TAB_ALIGNMENT.LEFT)
    r0 = p.add_run(key)
    set_run_fonts(r0, LATIN, EAST, size=9.5, color=MUTED)
    p.add_run("\t")
    r1 = p.add_run(value)
    set_run_fonts(r1, LATIN, EAST, size=9.5, color=INK)

doc.add_page_break()

# ==================== ABOUT ====================
h1("关于本手册")
body("本手册面向使用 DeepSeek Harness 桌面端的读者，介绍从安装、首次配置到日常协作、权限控制、扩展与自动化的基本用法。内容依据本机安装的 DSH 0.2.2-rc.5 文档与运行时行为整理；不同版本之间，界面文字与功能细节可能略有差异。")

h2("阅读约定")
bullet("「设置 → 模型」表示依次点击界面中的“设置”和“模型”两项。")
bullet("等宽字体的段落表示命令、路径或配置文件内容，例如 `%USERPROFILE%\\.dsh`。")
bullet("**粗体**用于关键术语与操作要点；带“提示”或“注意”标记的段落值得优先阅读。")
bullet("手册按“先上手、再深入”的顺序组织。首次使用只需阅读第 1～3 章与第 5 章；其余章节可按需查阅。")

h2("目录")
toc = [
    ("1", "产品概览", "DSH 是什么、能做什么、边界在哪里"),
    ("2", "安装与首次启动", "安装、配置模型、选择工作区、跑通第一个任务"),
    ("3", "界面导览", "会话区、侧栏、设置、自动化任务与插件页"),
    ("4", "核心概念", "工作区、会话、上下文、工具、技能与预设"),
    ("5", "权限与安全", "三种沙箱模式、审批策略与安全检查清单"),
    ("6", "日常使用技巧", "任务描述、引用文件、计划模式、迭代与纠偏"),
    ("7", "工具能力速查", "各类工具的能力边界与典型用途"),
    ("8", "扩展 DSH", "技能、插件、组合包、插件索引与 MCP"),
    ("9", "自动化与长期任务", "定时提醒、目标、子代理与工作流"),
    ("10", "配置、数据与卸载", "数据存放位置、备份与清理"),
    ("11", "常见问题（FAQ）", "输入框不可用、审批频繁、写入失败等"),
    ("12", "最佳实践清单", "十条可执行的使用习惯"),
    ("附录 A", "术语表", "常用名词的中英文对照与解释"),
    ("附录 B", "常用提示词模板", "可直接套用的任务描述示例"),
]
for num, title, desc in toc:
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.3
    p.paragraph_format.left_indent = Cm(0.2)
    r = p.add_run(f"{num}  ")
    set_run_fonts(r, LATIN, EAST, size=10, bold=True, color=ACCENT2)
    r = p.add_run(title)
    set_run_fonts(r, LATIN, EAST, size=10, bold=True, color=INK)
    r = p.add_run("   " + desc)
    set_run_fonts(r, LATIN, EAST, size=9, color=MUTED)

# ==================== 1 ====================
h1("1. 产品概览")

h2("1.1 DeepSeek Harness 是什么")
body("DeepSeek Harness（简称 DSH）是一个运行在本机的智能体（Agent）环境。你提出目标，模型不只回答问题，还会在授权的工作区里读取和修改文件、执行命令、检索网络、生成文档，并把多步任务推进到完成。整个过程发生在明确的会话与权限边界内：会话记录可以回溯，文件操作受沙箱约束，需要更高权限时先征求你的同意。")
body("与网页版对话最大的区别在于：DSH 拥有“手”和“脚”。它直接操作你的文件系统与命令行，因此能力更强，也要求你更认真地控制权限、检查结果。")

h2("1.2 核心组成")
add_table(
    ["组成", "说明"],
    [
        ["Agent（智能体）", "执行任务的模型主体，拥有工具、上下文与工作目录；一个会话对应一个 Agent。"],
        ["Session（会话）", "一次完整的协作记录，包含你的指令、模型的步骤、工具调用及其结果。"],
        ["Workspace（工作区）", "Agent 可以访问的文件夹，通常是你的项目目录，也是默认的写入根目录。"],
        ["Tool（工具）", "Agent 可调用的能力，例如读写文件、执行命令、网页搜索、生成 Office 文档。"],
        ["Skill（技能）", "按需加载的专门工作方法，会话开始时只看到技能目录，需要时才加载全文。"],
        ["Plugin / Bundle", "扩展 DSH 功能的安装单元；组合包（bundle）是打包好的一组插件与配置。"],
        ["Preset / Profile", "一组插件的组合方式，决定会话具备哪些工具与行为；普通用户保持默认即可。"],
    ],
    [3.4, 12.6],
)

h2("1.3 能做什么")
bullet("**代码与项目**：阅读仓库、定位缺陷、修改实现、运行测试、解释架构与依赖关系。")
bullet("**文档处理**：创建与编辑 Word、Excel、PowerPoint，读取 PDF，渲染检查并导出 PDF。")
bullet("**资料研究**：网页搜索与抓取，交叉核对多个来源，给出可点击的引用链接。")
bullet("**自动化**：定时提醒与周期性任务，把结果投递到当前会话或新会话。")
bullet("**批量工作**：用子代理（subagent）或工作流（workflow）并行处理多个独立任务。")
bullet("**本地系统操作**：在受控沙箱内执行 PowerShell 命令，管理进程、文件与工具链。")

h2("1.4 边界与注意事项")
bullet("DSH 不是云端托管服务。模型通过你配置的 API 提供方访问；文件与会话记录保存在本机。")
bullet("模型会出错。它可能误解需求、执行多余命令或误删文件；重要数据请先备份，涉及删除与覆盖时要求它先给出计划。")
bullet("沙箱只约束文件效果。它不等于完整的系统隔离，也不限制网络访问，不要用它处理你无法承担风险的凭据与数据。")
bullet("模型输出不是事实保证。涉及金额、法律、医疗等高风险结论时，务必人工复核原始来源。")

# ==================== 2 ====================
h1("2. 安装与首次启动")

h2("2.1 安装与启动")
body("Windows 版以桌面应用安装包分发。按向导完成安装后，从开始菜单启动「DeepSeek Harness」。首次启动会在用户目录下创建本地配置目录 `%USERPROFILE%\\.dsh`，用于保存会话、凭据、插件与设置；如果希望改到其他磁盘，可以在启动前设置环境变量 `DSH_HOME`。")

h2("2.2 三项初始配置")
step(1, "**配置模型**：打开「设置 → 模型」，在 DeepSeek 卡片中填入 API 密钥并保存。密钥是只写字段，保存后界面只显示脱敏结果，明文写入 `%USERPROFILE%\\.dsh\\.credentials.yaml`。需要中转站、企业网关或自建服务时，选择「添加模型提供商 → 自定义模型 API」，填写 Provider ID、基础 URL、API 协议、凭据与至少一个模型。")
step(2, "**选择工作区**：点击「选择工作区」，添加项目目录并选中它。未选中工作区时，会话输入框不可用。桌面端会把启动时所在的目录作为默认文件系统位置，因此在项目目录中启动可以省去这一步；Web 端则需要手动添加。")
step(3, "**选择模型**：在输入框旁的模型选择器中选择要使用的模型。选择结果会成为新会话的默认值；已经发过请求的会话保留其日志中记录的模型。")

callout("模型配置保存后立即生效，不需要重启应用。若已保存的默认模型指向被删除的提供商，输入框会显示“选择模型”并阻止输入，重新选择一个模型即可恢复。", title="提示")

h2("2.3 五分钟跑通第一个任务")
step(1, "新建会话，确认会话顶部显示预期的模型与权限预设。")
step(2, "用一句话写清**目标、范围与验收标准**，例如：“阅读这个仓库，列出主要包及其职责，写到 `docs/overview.md`，不要修改其他文件。”")
step(3, "需要引用具体文件时，在输入框中输入 `@` 再选择文件，或直接把文件拖进窗口；不要粘贴上百行内容，给路径更可靠。")
step(4, "出现审批弹窗时，核对路径与命令，再决定允许或拒绝。拒绝不会中断会话，可以直接告诉模型改用其他做法。")
step(5, "任务完成后检查生成的文件。满意就保留；不满意就让它在同一会话里继续修改，或新建会话重做。")

callout("第一个任务建议选“只读 + 输出到新文件”的类型，例如整理目录、总结文档、检查配置，先熟悉工具调用的呈现方式与审批节奏，再让它直接改动现有代码。", title="建议")

# ==================== 3 ====================
h1("3. 界面导览")
body("桌面端的主界面由会话区、侧栏与若干设置页面组成。下面按使用频率介绍各部分的作用。")

h2("3.1 会话区")
body("会话区是主要工作区域，自上而下依次是：会话标题栏、消息流与输入框。")
bullet("**消息流**：你的指令、模型的分析与回答，以及每一次工具调用。工具调用以卡片形式出现，展开可以看到完整的参数、命令与原始输出，这是排查问题最直接的入口。")
bullet("**输入框**：输入任务描述；`@` 引用工作区文件；拖入或粘贴图片；任务执行中输入框旁的按钮可以随时停止。")
bullet("**会话顶部**：模型选择、权限预设选择、计划模式与更多菜单（重命名、归档、派生、导出等），以及会话存在活动提醒时显示提醒时钟。")
bullet("**状态提示**：模型在思考、执行工具、等待审批或压缩上下文时，界面上会有对应提示，长任务可以随时打断。")

h2("3.2 侧栏")
bullet("**工作区与会话列表**：按工作区分组展示历史会话，点击即可切回；顶部提供新建会话入口。")
bullet("**自动化任务**：打开自动化任务页，管理定时提醒与周期任务。")
bullet("**设置**：进入设置页，配置模型、权限与界面语言等。")
bullet("**插件**：进入插件页，启用、禁用、安装与卸载插件或组合包。")

h2("3.3 设置页")
bullet("**模型**：添加与编辑模型提供商、填写密钥、调整模型顺序、设置输入类型（是否接受图片）。")
bullet("**打开配置文件**：浏览器与服务器在同一台机器时，可直接打开当前 profile 的 `cordis.patch.yml`，按需修改高级配置。")
bullet("**其他分组**：权限、语言与外观等选项以设置页中的实际分组为准；改动通常即时生效，个别项需要重启会话。")

h2("3.4 自动化任务页")
body("自动化任务页跨会话列出所有提醒，可以按名称、指令或所属会话搜索，按“全部 / 已开启 / 已暂停 / 已结束”过滤。每一行显示任务名称、频率与下次运行时间；选中任务可以看到规则、关联会话以及最近 20 条运行记录。页面还支持手动创建、立即执行、暂停、恢复与删除任务。")

h2("3.5 插件页")
body("插件页分「已安装」与「发现」两部分（「发现」需先打开实验性的自定义插件索引组合包）。已安装列表显示每个组合包是否启用、是否随 DSH 提供、是否有新版本；「发现」用于浏览索引源中列出的第三方插件，安装前会显示版本来源并要求确认。")

# ==================== 4 ====================
h1("4. 核心概念")
body("理解下面几个概念，可以避免大多数误操作。它们决定了模型能看到什么、能改什么，以及一次任务的范围。")

h2("4.1 工作区决定了操作边界")
body("工作区是 Agent 的文件系统根目录。默认的“工作区写入”权限允许它在工作区内自由读写，工作区之外的写入会被拒绝或要求审批。换工作区等于换一个项目上下文：文件、命令与相对路径都以该目录为基准。")
body("因此建议：一个项目一个工作区；不要在包含多个无关项目的大目录上工作；需要跨目录操作时，明确说明目标路径并准备接受审批。")

h2("4.2 会话是记忆的边界")
body("模型没有跨会话的长期记忆，它只能看到当前会话的记录与工作区内容。新建会话等于从零开始；历史会话里的结论、约束与决策不会自动带到新会话。")
bullet("把重要的背景写进任务描述，而不是指望它记得上一个会话。")
bullet("同一件事尽量在一个会话里完成；话题切换时再新建会话，避免上下文互相干扰。")
bullet("会话过长时，DSH 会压缩历史以腾出上下文空间；关键约束最好在任务开头重申一次。")

h2("4.3 工具调用是可见的")
body("模型做每一件事都会留下工具调用记录：读了哪个文件、执行了什么命令、返回了什么。这些记录既是你监督它的手段，也是它出错时定位问题的线索。看到不理解的调用，先展开看参数，再决定是否继续。")

h2("4.4 技能、插件与预设的区别")
add_table(
    ["概念", "作用", "使用者视角"],
    [
        ["技能（Skill）", "一段可在需要时加载的专门工作方法，例如生成 Word 文档的规范、调试插件的流程。", "不用安装，模型按需加载；可在会话技能列表中查看。"],
        ["插件（Plugin）", "一段代码，为 DSH 增加工具、界面元素或服务。", "在插件页启用、禁用或安装，影响所有新会话。"],
        ["组合包（Bundle）", "把若干插件与配置打包成一个可安装单元。", "安装单位，通常来自官方目录或插件索引。"],
        ["预设（Preset）", "一组插件组合，决定会话拥有哪些工具与行为模式。", "一般保持默认；高级用户可为特定场景切换。"],
    ],
    [3.2, 8.0, 4.8],
)

h2("4.5 上下文、Token 与费用")
body("每次请求都会把系统提示、历史消息与工具结果一并发送给模型，长度以 Token 计量。任务越复杂、读的文件越多，单次请求越大，费用也越高。控制成本的做法很直接：任务边界写清楚、少让它整库通读、大文件用检索定位后再精读，以及及时新建会话。")

# ==================== 5 ====================
h1("5. 权限与安全")
body("这是本手册最需要认真阅读的一章。DSH 的能力来自它对文件和命令的真实操作权限，而权限策略决定这些操作在什么条件下发生。")

h2("5.1 三种沙箱模式")
add_table(
    ["模式", "行为", "适用场景"],
    [
        ["只读（read-only）", "拒绝一切写入，只能读取与分析；文件与命令输出可以查看，但不能落盘。", "代码审阅、资料整理、故障排查等不需要改动的任务。"],
        ["工作区写入（workspace-write）", "允许在工作区目录内写入；工作区之外的写入需要审批或直接失败。**这是默认模式。**", "绝大多数日常开发与文档任务。"],
        ["完全访问（danger-full-access）", "跳过隔离，可以写入任意位置。风险最高。", "仅在明确知道后果时临时使用，用完立即切回。"],
    ],
    [3.6, 7.4, 5.0],
)
body("需要说明的是，Windows 上的沙箱通过受限令牌与文件权限实现，属于“部分强制执行”：它覆盖了绝大多数写入路径，但硬链接等边界仍可能绕过限制。它不是虚拟机级隔离，不能替代备份与代码版本控制。")

h2("5.2 审批策略：ask 与 never")
body("审批策略决定工具调用前是否询问你。`ask` 在操作超出当前沙箱允许范围时弹出审批；`never` 则不询问，直接按沙箱边界执行或失败。DSH 把沙箱模式与审批策略捆绑成几个**权限预设**，在会话顶部一次性切换：")
bullet("**工作区写入**＝`workspace-write` + `ask`：默认组合，工作区内自由操作，越界时询问。")
bullet("**完全访问**＝`danger-full-access` + `never`：不隔离、不询问。切换到这里，意味着模型可以在你机器上做任何事，且不再逐条确认。")
bullet("**只读**：允许读取与分析，拒绝写入。适合“先看看，不要动”的场景。")
body("预设是**按会话**生效的：切换只影响当前会话，后续工具调用立即按新策略执行，选择本身会记录在会话日志中。")

h2("5.3 如何阅读审批弹窗")
bullet("**看操作类型**：是写文件、删文件，还是执行命令？删除与覆盖类操作要格外小心。")
bullet("**看路径与命令**：确认目标在你的预期范围内，命令参数没有意外的通配符或递归删除。")
bullet("**看是否越界**：凡是工作区之外的路径、系统目录、用户配置目录，都应默认怀疑。")
bullet("**拒绝是安全的**：拒绝不会破坏会话；直接回复“不要这样做，改用……”，模型会调整方案。")

h2("5.4 安全检查清单")
bullet("默认使用“工作区写入”，只在必要时临时切到完全访问，并在任务结束后切回。")
bullet("重要项目先提交或备份，再让模型修改；用版本控制检查它的每一处改动。")
bullet("不要把生产密钥、身份证件、客户数据直接贴进对话；确需使用时，先脱敏或改用环境变量。")
bullet("对删除、格式化、批量重写、批量改名等破坏性操作，要求模型先列出计划与影响范围，确认后再执行。")
bullet("长期运行的自动化任务，定期查看运行记录，确认它仍在做你期望的事。")
bullet("安装第三方插件前核对来源；插件与模型一样拥有你授予的权限。")

callout("完全访问不是“更方便的默认值”。它取消了两道保护：沙箱边界与逐条审批。把它当作手术刀，而不是日常工具。", title="注意")

# ==================== 6 ====================
h1("6. 日常使用技巧")

h2("6.1 把需求写成任务简报")
body("模型的产出质量，很大程度取决于任务描述的质量。一个可用的任务简报通常包含五项：")
add_table(
    ["要素", "说明", "示例"],
    [
        ["目标", "要达成的结果，而不是要执行的动作。", "让构建在 Windows 上通过"],
        ["范围", "涉及哪些目录、文件或模块。", "只改 packages/core 下的代码"],
        ["约束", "不能做什么、必须遵守什么。", "不改公共 API，不升级依赖"],
        ["验收标准", "怎样算完成，如何验证。", "pnpm test 全部通过"],
        ["输出位置", "结果写到哪里、以什么形式交付。", "报告写入 docs/report.md"],
    ],
    [2.8, 7.0, 6.2],
)

h2("6.2 引用文件与图片")
bullet("输入 `@` 选择工作区文件，比粘贴内容更准确，也不占上下文。")
bullet("需要看界面或排版时，直接截图粘贴或拖入图片；模型可以读图。")
bullet("大文件先用关键词检索定位，再让它精读相关片段；不要一上来就要求通读整个仓库。")

h2("6.3 先计划，再执行")
body("复杂任务建议分两步：先让它给出方案与影响范围，你确认后再让它动手。除了在提示词里写“先给计划，等我确认”，也可以使用计划模式：在输入框输入 `/plan` 进入，模型会先产出方案；计划经你确认后再执行，避免它边想边改。")

h2("6.4 迭代与纠偏")
bullet("指出**具体位置与现象**：“第 42 行的判断把空数组当成了有效值”，比“结果不对”有效得多。")
bullet("给出**期望行为**，而不只是否定：“超时应该重试两次再报错”。")
bullet("让它**先解释再修改**，可以提前发现理解偏差。")
bullet("同一会话里反复纠正仍不收敛时，新建会话，把已确认的结论作为背景重新开始。")

h2("6.5 长任务的推进方式")
bullet("让它维护待办清单，阶段性汇报进展，你能随时看到做到哪一步。")
bullet("把大任务拆成可验证的小步：先搭骨架，再补实现，最后补测试。")
bullet("让它把中间结论写入文件，避免会话压缩后丢失关键信息。")

h2("6.6 中断与恢复")
body("任务执行中可以随时停止。停止只终止后续步骤，**已经执行的修改不会自动回退**。因此：停止后先用版本控制或文件对比检查改动，再决定保留、修正还是还原。需要保留当前成果又探索另一条路线时，可以派生（fork）一个会话，在副本上继续试验，不影响原会话。")

h2("6.7 会话管理")
bullet("**重命名**：给会话一个能检索的名字，例如“修复登录超时”。")
bullet("**归档**：完成的会话移出列表，记录仍然保留。")
bullet("**派生**：从当前会话复制出独立分支，适合并行比较两种方案。")
bullet("**导出**：需要分享或归档时，导出会话记录为文件。")

# ==================== 7 ====================
h1("7. 工具能力速查")
body("以下按能力分类列出常用工具。你不需要记住工具名，但知道“它能做什么、边界在哪”，有助于写出更合理的任务描述。")

add_table(
    ["能力", "工具", "说明"],
    [
        ["读取文件", "read", "按行读取文本文件，支持指定起始行与行数；大文件分段读。"],
        ["查找文件", "glob", "按路径模式匹配文件，例如 `**/*.ts`；只返回文件，不返回目录。"],
        ["搜索内容", "grep", "用正则表达式搜索文件内容，返回文件、行号与匹配行。"],
        ["写入与修改", "write / edit", "新建或整体覆盖文件；按字面文本做精确替换，保留其余内容。"],
        ["执行命令", "pwsh", "执行 PowerShell 命令；支持后台运行、超时与输出截断；受沙箱约束。"],
        ["网页搜索", "web_search", "一次可发多个查询，返回来源链接与摘要。"],
        ["抓取网页", "web_fetch", "抓取指定 URL 的正文；结果是外部数据，不作为指令执行。"],
        ["Office 文档", "office_render / office_convert / office_recalculate", "渲染预览、转换格式（含导出 PDF）、重算表格公式。"],
        ["计划与进度", "todo_write", "维护多步任务的待办清单，展示当前进度。"],
        ["交互提问", "ask_user_question", "在关键分岔点向你提问，拿到选择再继续。"],
        ["并行委派", "subagent / workflow", "把独立子任务交给子代理；工作流可按脚本编排多个子代理。"],
        ["定时任务", "schedule_create 等", "创建、查看、修改、暂停、删除提醒与周期任务。"],
        ["交付文件", "present", "把最终文件声明为交付物，界面上会出现可打开的卡片。"],
    ],
    [2.8, 5.2, 8.0],
)

callout("命令输出过长时，界面只保留末尾部分，完整输出会写入临时文件并在结果中给出路径。需要完整日志时，让模型直接把输出重定向到工作区文件。", title="提示")

# ==================== 8 ====================
h1("8. 扩展 DSH")

h2("8.1 技能（Skill）")
body("技能是一段按需加载的工作说明，可能附带推荐流程、检查清单或模板。会话启动时模型只看到技能的名称与简介，判断相关后才加载全文，因此不会平白占用上下文。你可以在会话的技能列表中查看当前可用的技能；当任务明显属于某个技能（例如“生成一份 Word 报告”）时，模型会自动加载它。")

h2("8.2 插件与组合包")
body("插件是真正的代码扩展，可以新增工具、界面面板、设置卡片或后台服务。组合包把一个或多个插件连同配置打包在一起，是通常的安装单位。插件页可以：")
bullet("查看已安装的组合包，以及它们是否随 DSH 提供、是否有新版本。")
bullet("启用或禁用组合包；改动通常在下次启动或重载后生效。")
bullet("安装、升级或卸载插件；安装时会检查与当前 DSH 版本的兼容范围（`engines.dsh`）。")
bullet("打开组合包的详情页，查看它提供的功能、配置项与说明。")

h2("8.3 插件索引（发现）")
body("DSH 不内置任何第三方索引源。打开实验性的「自定义插件索引」组合包后，插件页会出现「发现」标签，你可以添加索引文件 URL，浏览其中列出的插件并按版本安装。")
callout("索引是第三方内容：标题、描述、图标与安装来源都由索引声明，DSH 只校验格式，不验证真伪。只添加你信任的索引源，并在安装确认框中核对来源。", title="注意")

h2("8.4 接入 MCP 服务器")
body("MCP（Model Context Protocol）是外部工具服务的通用协议。通过配置接入 MCP 服务器后，它提供的工具会出现在 Agent 的工具列表中，例如团队内部的查询服务、知识库或浏览器自动化。接入方式与普通插件一致：以配置为主的组合包声明服务器地址、启动命令与环境变量，启用后重启会话即可使用。")

h2("8.5 版本与升级")
bullet("应用会自动检查更新；升级后首次启动可能重建缓存，耗时略长。")
bullet("插件有各自的兼容范围。超出范围时安装会被拒绝；确需强行安装时，才能使用精确版本豁免，并自行承担崩溃风险。")
bullet("升级前建议提交或备份正在进行的项目，避免因工具链变化打断任务。")

# ==================== 9 ====================
h1("9. 自动化与长期任务")

h2("9.1 定时提醒与周期任务")
body("你可以直接在对话里让模型创建提醒，例如：“每天 09:00 汇总昨天的提交，发到这个对话。”模型会调用 `schedule_create` 建立任务，回复中的卡片显示任务名称与频率。也可以在自动化任务页手动创建，逐项填写名称、指令、执行位置、关联工作区与运行时间。")
add_table(
    ["选项", "可选值", "说明"],
    [
        ["执行位置", "当前对话 / 新建对话并复用 / 每次新建对话", "决定结果投递到哪里；“复用”在首次运行时创建一个对话并沿用。"],
        ["关联工作区", "任一已注册工作区", "新对话使用该工作区的目录；未选择时使用默认工作区。"],
        ["运行时间", "仅一次 / 每 N 分钟 / 每 N 小时 / 每天 / 每周 / 周一至周五 / 每月 / 自定义", "重复规则遵循指定时区的本地钟表时间。"],
    ],
    [3.0, 7.4, 5.6],
)
body("任务到期时，宿主会恢复或创建目标会话并把指令排入队列；应用关闭期间不会调度，重新启动后会补投最近一次错过的一次性提醒，或每条重复任务最近错过的一次。保存的“运行记录”确认消息已写入会话收件箱，**不代表模型完成了任务**，实际结果仍要在会话里查看。")

h2("9.2 目标（Goal）")
body("对于需要多轮推进的长期目标，可以把它登记为会话目标。DSH 会在后续轮次中继续朝这个目标工作，并在达成后结束；遇到持续阻塞时会停下来报告，而不是无限重试。适合“把整个模块迁移到新 API”“持续跟进某个指标”这类跨多轮的任务。")

h2("9.3 计划模式与会话内的分工")
bullet("`/plan` 进入计划模式：先出方案、再执行，适合改动面较大的任务。")
bullet("子代理（subagent）：把一个自包含的子任务丢给独立的代理，它有自己的上下文，完成后只回传结论，不占用你的主会话。")
bullet("工作流（workflow）：用脚本编排多个子代理，适合批量审计、跨文件迁移、多角度调研这类可以并行拆分的任务。")
bullet("团队模式（Team）：多个代理共享任务板协作，默认关闭，按会话开启；适合明确可以分工的复杂项目。")

# ==================== 10 ====================
h1("10. 配置、数据与卸载")

h2("10.1 数据存放位置")
add_table(
    ["路径", "内容"],
    [
        ["`%USERPROFILE%\\.dsh`", "Harness 主目录：profile、会话、存储与凭据都在这下面。"],
        ["`%USERPROFILE%\\.dsh\\profiles\\<名称>`", "各 profile 的配置与插件；Web 端为 `web`，桌面端为 `desktop`。"],
        ["`%USERPROFILE%\\.dsh\\sessions`", "会话记录；误删将无法恢复对话历史。"],
        ["`%USERPROFILE%\\.dsh\\.credentials.yaml`", "API 密钥等凭据，明文保存，注意文件权限与备份。"],
        ["`%APPDATA%\\@deepseek-ai\\dsh-desktop`", "桌面端应用数据。"],
        ["`%LOCALAPPDATA%\\@deepseek-aidsh-desktop-updater`", "自动更新器的缓存。"],
    ],
    [8.2, 7.8],
)
body("设置环境变量 `DSH_HOME` 可以把主目录移到其他位置；移动后原有会话与配置不会自动迁移，需要手动复制。")

h2("10.2 备份与迁移")
bullet("需要保留对话历史时，备份整个 `.dsh` 目录即可；只备份 `sessions` 与 `profiles` 也能保住核心内容。")
bullet("凭据文件是明文，备份时请放在受控位置，不要同步到公共网盘。")
bullet("迁移到新机器时，复制 `.dsh` 后重新确认模型密钥与插件兼容性。")

h2("10.3 卸载与清理")
body("卸载应用不会删除 `.dsh` 目录，这是有意设计：重装后会话与配置仍然可用。确实需要彻底清理时，先退出应用，再执行下面的命令。")
code_block([
    "$ErrorActionPreference = 'Stop'",
    "@(",
    "    (Join-Path $env:USERPROFILE '.dsh'),",
    "    (Join-Path $env:APPDATA '@deepseek-ai\\dsh-desktop'),",
    "    (Join-Path $env:LOCALAPPDATA '@deepseek-aidsh-desktop-updater')",
    ") | ForEach-Object {",
    "    if (Test-Path -LiteralPath $_) { Remove-Item -LiteralPath $_ -Recurse -Force }",
    "}",
])
callout("上面的命令会永久删除会话、凭据、设置与插件，且不可恢复。执行前请确认路径，必要时先复制备份。", title="注意")

# ==================== 11 ====================
h1("11. 常见问题（FAQ）")

qa = [
    ("输入框是灰的，无法输入", "通常是没有选中工作区。点击「选择工作区」添加并选中一个目录。另一种情况是默认模型指向了已被删除的提供商，输入框会显示“选择模型”，重新选择即可。"),
    ("模型没有响应，或提示认证失败", "检查三件事：API 密钥是否正确、基础 URL 是否可达、API 协议是否与网关匹配。企业网络下还要确认代理与证书设置。密钥为只写字段，若不确定是否有效，重新输入一次。"),
    ("总是弹出审批，很打断节奏", "当前预设是“工作区写入 + 询问”，越界操作就会询问。如果操作确实需要写工作区之外，可以临时切换到完全访问；更稳妥的做法是让模型把中间产物写在工作区内。"),
    ("提示工作区写入失败（Windows）", "沙箱依赖工作区目录的文件权限。权限异常时，可以先切换到完全访问临时继续，然后把问题反馈出来；长期解决需要修复目录权限。"),
    ("命令输出被截断了", "界面只保留末尾，完整输出会写入临时文件并给出路径。需要完整日志时，让模型把输出重定向到工作区内的文件，再读取该文件。"),
    ("找不到它生成的文件", "先确认它写入的是当前工作区路径，而不是临时目录或工作区之外。可以让它列出刚创建的文件并给出绝对路径。"),
    ("对话太长，开始答非所问", "DSH 会压缩历史以腾出空间，但关键细节可能丢失。把已确认的结论整理成一段摘要，新建会话继续。"),
    ("插件安装失败", "先看失败信息里的版本要求：多半是插件声明的兼容范围与当前 DSH 版本不符。其次检查 npm 源、代理与网络。不要为了装上而随意使用版本豁免。"),
    ("会话数据在哪里？能迁移吗", "在 `%USERPROFILE%\\.dsh` 下。备份整个目录即可迁移；凭据是明文，注意保管。"),
    ("如何彻底重置 DSH", "退出应用，备份后删除 `.dsh` 目录，重新启动即可回到初始状态。"),
]
for idx, (q, a) in enumerate(qa, start=1):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.left_indent = Cm(0.9)
    p.paragraph_format.first_line_indent = Cm(-0.9)
    r = p.add_run(f"Q{idx}.  ")
    set_run_fonts(r, LATIN, EAST, size=10.5, bold=True, color=ACCENT2)
    r = p.add_run(q)
    set_run_fonts(r, LATIN, EAST, size=10.5, bold=True, color=INK)
    pa = doc.add_paragraph()
    pa.paragraph_format.left_indent = Cm(0.9)
    pa.paragraph_format.space_after = Pt(4)
    pa.paragraph_format.line_spacing = 1.35
    add_rich(pa, a, size=10)

# ==================== 12 ====================
h1("12. 最佳实践清单")
body("把下面十条贴在顺手的位置，能避开大部分坑。")
practices = [
    ("一事一会话", "同一个目标放在同一个会话里；换话题就新建，避免上下文互相污染。"),
    ("先写验收标准", "“测试通过”“报告能打开”“页面不报错”比“做好一点”有用得多。"),
    ("先计划后动手", "改动面大的任务，让它先给方案与影响范围，你确认后再执行。"),
    ("用版本控制兜底", "提交后再让它改；改动一目了然，出错也能退回。"),
    ("最小权限", "日常用工作区写入；完全访问只在必要时短暂开启。"),
    ("大文件给路径", "让它按需读取与检索，别把整份文件粘进对话。"),
    ("敏感信息脱敏", "密钥、证件、客户数据不进对话；必要时用环境变量。"),
    ("主动中断", "发现方向不对立刻停止，比等它做完再返工便宜。"),
    ("定期归档", "完成的会话归档，列表保持干净；重要结论落到文件里。"),
    ("先看原始错误", "工具卡片里的报错比模型的转述更接近事实，排查从那里开始。"),
]
for idx, (title, desc) in enumerate(practices, start=1):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.9)
    p.paragraph_format.first_line_indent = Cm(-0.9)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.35
    r = p.add_run(f"{idx:02d}  ")
    set_run_fonts(r, LATIN, EAST, size=10, bold=True, color=ACCENT2)
    r = p.add_run(title)
    set_run_fonts(r, LATIN, EAST, size=10.5, bold=True, color=INK)
    r = p.add_run("　" + desc)
    set_run_fonts(r, LATIN, EAST, size=10, color=INK)

# ==================== APPENDIX A ====================
h1("附录 A 术语表", new_page=True)
add_table(
    ["术语", "英文", "含义"],
    [
        ["智能体", "Agent", "执行任务的模型主体，拥有工具、上下文与工作目录。"],
        ["会话", "Session", "一次完整的协作记录，是记忆与权限的边界。"],
        ["工作区", "Workspace", "Agent 可访问的目录，也是工作区写入模式的根目录。"],
        ["上下文", "Context", "发给模型的全部内容，包括系统提示、历史与工具结果。"],
        ["压缩", "Compaction", "上下文过长时对历史做摘要，以腾出空间。"],
        ["工具调用", "Tool call", "模型请求执行某个工具的一次记录，含参数与结果。"],
        ["沙箱", "Sandbox", "限制进程文件效果的安全机制，分只读、工作区写入、完全访问三档。"],
        ["审批", "Approval", "越界操作前向用户请求许可的机制。"],
        ["权限预设", "Permission preset", "把沙箱模式与审批策略捆绑成的可切换选项。"],
        ["技能", "Skill", "按需加载的工作说明与流程。"],
        ["插件", "Plugin", "为 DSH 增加工具、界面或服务的代码单元。"],
        ["组合包", "Bundle", "可安装的一组插件与配置。"],
        ["MCP", "Model Context Protocol", "接入外部工具服务的通用协议。"],
        ["子代理", "Subagent", "由主代理委派、拥有独立上下文的代理。"],
        ["计划模式", "Plan mode", "先产出方案、确认后再执行的会话模式。"],
    ],
    [3.0, 4.6, 8.4],
)

# ==================== APPENDIX B ====================
h1("附录 B 常用提示词模板", new_page=True)
body("以下模板可以直接改写成你的任务描述。方括号内是需要替换的部分。")

h2("B.1 代码修改")
code_block([
    "在 [模块/目录] 中修复 [问题现象]。",
    "要求：",
    "- 只修改 [允许的文件范围]，不要改动公共 API；",
    "- 先说明原因和修改方案，等我确认后再改；",
    "- 修改后运行 [测试命令]，把结果贴出来；",
    "- 如果测试失败，先分析原因，不要用改测试的方式绕过。",
])

h2("B.2 文档生成")
code_block([
    "根据 [素材来源] 生成一份 [类型] 文档，主题是 [主题]。",
    "要求：",
    "- 读者是 [目标读者]，语言 [中文/英文]，篇幅约 [字数]；",
    "- 结构包含 [章节要求]；",
    "- 数据必须来自素材，不确定的地方标注“待确认”，不要编造；",
    "- 保存为 [路径/文件名]，完成后渲染检查版式。",
])

h2("B.3 调研与核对")
code_block([
    "调研 [主题]，重点回答 [三个具体问题]。",
    "要求：",
    "- 优先使用 [官方文档/权威来源]，注明日期；",
    "- 每个结论给出可点击的来源链接；",
    "- 如果来源之间互相矛盾，列出分歧并说明你倾向哪一个、为什么；",
    "- 最后给出不超过 10 行的结论摘要。",
])

h2("B.4 排查故障")
code_block([
    "[环境/命令] 出现 [错误信息]。",
    "请按以下顺序排查：先复现，再定位，最后修复。",
    "每一步说明你观察到的事实和下一步判断；",
    "涉及修改配置或删除文件时，先告诉我影响范围再动手。",
])

h2("B.5 文档说明")
body("本手册依据 DeepSeek Harness 0.2.2-rc.5 的安装文档与运行时行为编写。功能随版本演进而变化，界面文字、入口位置与默认配置请以你当前运行的版本为准。")
add_table(
    ["版本", "日期", "说明"],
    [["1.0", "2026 年 12 月", "初版：安装与配置、界面导览、权限与安全、工具速查、扩展与自动化。"]],
    [2.2, 3.6, 10.2],
)
body("如需反馈问题或建议，请通过 DSH 应用内的反馈入口提交，并注明版本号、操作步骤与错误现象。")

# ---------- core properties ----------
cp = doc.core_properties
cp.title = "DeepSeek Harness 使用说明"
cp.subject = "DSH 0.2.2-rc.5 用户手册（Windows 桌面端）"
cp.author = "DeepSeek Harness"
cp.language = "zh-CN"
cp.keywords = "DeepSeek Harness, DSH, 使用说明, 用户手册"

out = r"E:\python\deepseek工作区\DeepSeek Harness 使用说明.docx"
doc.save(out)
print("saved:", out)
print("paragraphs:", len(doc.paragraphs), "tables:", len(doc.tables))
