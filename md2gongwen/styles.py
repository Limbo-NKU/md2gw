"""公文样式应用工具。

集中封装 "把字体/字号/缩进/行距应用到一个 Paragraph 或 Run 上" 的细节，
让 renderer 只需要关心 markdown-it token 的分发。
"""

from __future__ import annotations

from docx.document import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt
from docx.text.run import Run

from . import config as C


def _available_font(*choices: str) -> str:
    """从字体优先级元组中选第一个，由调用方负责。

    python-docx 没有内置检测系统字体的能力，
    这里直接返回首个候选；如果系统中不存在 Word 会自动替换。
    策略：始终设置第一个候选作为首选字体名，最大限度保留视觉一致。
    """
    return choices[0]


# ---- 文档级 ----

def setup_document(doc: Document) -> None:
    """配置 A4 纸张 + 国标页边距。"""
    section = doc.sections[0]
    section.page_width = Mm(C.PAGE_WIDTH_MM)
    section.page_height = Mm(C.PAGE_HEIGHT_MM)
    section.top_margin = Mm(C.MARGIN_TOP_MM)
    section.bottom_margin = Mm(C.MARGIN_BOTTOM_MM)
    section.left_margin = Mm(C.MARGIN_LEFT_MM)
    section.right_margin = Mm(C.MARGIN_RIGHT_MM)


def configure_default_style(doc: Document) -> None:
    """让「正文」成为文档默认 Normal 样式，避免空白段落字体不一致。"""
    normal = doc.styles["Normal"]
    normal.font.name = _available_font(*C.FONT_FANGSONG)
    # 中文字体（eastAsia）+ 西文字体（ascii）分别设置
    rPr = normal.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        from docx.oxml import OxmlElement
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), _available_font(*C.FONT_FANGSONG))
    rFonts.set(qn("w:hAnsi"), _available_font(*C.FONT_FANGSONG))
    rFonts.set(qn("w:eastAsia"), _available_font(*C.FONT_FANGSONG))
    normal.font.size = Pt(C.SIZE_SAN_HAO)


# ---- Run 级 ----

def style_run(
    run: Run,
    *,
    font_choices: tuple[str, ...] = C.FONT_FANGSONG,
    size_pt: float = C.SIZE_SAN_HAO,
    bold: bool = False,
    italic: bool = False,
) -> None:
    """为单个 Run 应用：字体（中西分别）+ 字号 + 粗斜。"""
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = italic
    # 拉丁字符字体（按 OOXML rFonts 拆 ascii/hAnsi/eastAsia 三段）
    # 用户要求：数字和英文不切换字体，仍使用与中文相同的字体
    ea = _available_font(*font_choices)
    latin = _available_font(*font_choices)
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        from docx.oxml import OxmlElement
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), latin)
    rFonts.set(qn("w:hAnsi"), latin)
    rFonts.set(qn("w:eastAsia"), ea)
    rFonts.set(qn("w:cs"), latin)


# ---- Paragraph 级 ----

def _zero_paragraph_spacing(pf) -> None:
    """段前段后间距强制 0。"""
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)


def style_body_paragraph(paragraph) -> None:
    """正文段落：仿宋 3号 + 首行缩进 2 字符 + 固定行距 28pt + 两端对齐 + 段前段后 0。"""
    pf = paragraph.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(C.BODY_LINE_SPACING_PT)
    # 首行缩进 2 字符：3号(16pt) × 2 = 32pt
    pf.first_line_indent = Pt(C.SIZE_SAN_HAO * C.BODY_FIRST_LINE_INDENT_CHARS)
    _zero_paragraph_spacing(pf)


def style_heading_paragraph(paragraph, level: int) -> None:
    """标题段落样式（按 GB/T 9704-2012 + 用户后续要求）。

    level=1 → 方正小标宋简体 2号 居中，无首行缩进，标题后追加空段
    level>=2 → 黑体/楷体/仿宋 3号 左对齐，**首行缩进 2 字符（32pt）**
    所有标题段前段后间距 = 0
    """
    pf = paragraph.paragraph_format
    _zero_paragraph_spacing(pf)
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(C.BODY_LINE_SPACING_PT)
    if level == 1:
        pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf.first_line_indent = Pt(0)
    else:
        pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
        # 二级及以下标题也要首行缩进 2 字符
        pf.first_line_indent = Pt(C.SIZE_SAN_HAO * C.BODY_FIRST_LINE_INDENT_CHARS)


def style_list_paragraph(paragraph, level: int) -> None:
    """列表段落：与正文一致的首行缩进 2 字符、左对齐、固定行距、段前段后 0。

    用户要求（2026-07-21 16:52）：有序列表也跟正文段落一样首行缩进 2 字符。
    嵌套层级不再额外缩进；编号前缀 "1." "2." 写入首 run，会跟随首行缩进一起显示。
    """
    pf = paragraph.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(C.BODY_LINE_SPACING_PT)
    pf.first_line_indent = Pt(C.SIZE_SAN_HAO * C.BODY_FIRST_LINE_INDENT_CHARS)
    _zero_paragraph_spacing(pf)


def style_quote_paragraph(paragraph) -> None:
    """引用块：楷体_GB2312 3号，左缩进 2 字符，无首行缩进，段前段后 0。"""
    pf = paragraph.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(C.BODY_LINE_SPACING_PT)
    # 2 个 3号字 ≈ 32pt
    pf.left_indent = Pt(C.SIZE_SAN_HAO * C.BODY_FIRST_LINE_INDENT_CHARS)
    pf.first_line_indent = Pt(0)
    _zero_paragraph_spacing(pf)


def style_code_paragraph(paragraph) -> None:
    """代码段：仿宋 小四号，左对齐，无首行缩进，段前段后 0。"""
    pf = paragraph.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(20)
    pf.left_indent = Cm(0.5)
    pf.first_line_indent = Pt(0)
    _zero_paragraph_spacing(pf)


def style_blank_paragraph(paragraph) -> None:
    """一级标题后插入的空段：字体继承 Normal，固定行距，不缩进、段前段后 0。"""
    pf = paragraph.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(C.BODY_LINE_SPACING_PT)
    pf.first_line_indent = Pt(0)
    _zero_paragraph_spacing(pf)


def style_table_cell_paragraph(paragraph) -> None:
    """表格 cell 段落。

    用户要求（2026-07-21 16:56）：
    - 单倍行距（仅表格内）
    - 默认水平居中
    - 段前段后 0
    - 不首行缩进
    字号、字体、粗细均由调用方通过 style_run 显式控制（默认调用为：小四 + 表头黑体/内容仿宋 + 全部不加粗）。
    """
    pf = paragraph.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
    pf.first_line_indent = Pt(0)
    pf.left_indent = Pt(0)
    _zero_paragraph_spacing(pf)
