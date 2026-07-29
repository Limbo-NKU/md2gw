"""markdown-it token 流 → python-docx Document 的核心渲染器。"""

from __future__ import annotations

import io
from pathlib import Path
from typing import Iterable

import requests
from docx import Document
from docx.document import Document as DocumentT
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Emu, Mm, Pt
from docx.table import Table, _Cell
from docx.text.paragraph import Paragraph

from . import config as C
from . import styles as S


# ============================== 顶层入口 ==============================

def render(tokens: list, *, title: str | None = None) -> DocumentT:
    """将 markdown-it tokens 渲染成新的 docx Document 并返回。"""
    doc = Document()
    S.setup_document(doc)
    S.configure_default_style(doc)
    if title:
        doc.core_properties.title = title

    renderer = _Renderer(doc)
    renderer.walk(tokens)
    return doc


def render_markdown_to_docx(
    md_text: str, output_path: str | Path, *, title: str | None = None
) -> Path:
    """便捷入口：解析 → 渲染 → 写盘。"""
    from .parser import parse

    tokens = parse(md_text)
    doc = render(tokens, title=title)
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    return output_path


# ============================== 渲染器 ==============================

class _Renderer:
    def __init__(self, doc: DocumentT) -> None:
        self.doc = doc
        # 列表栈：(kind, ordered_counter)，kind ∈ {"bullet", "ordered"}
        self.list_stack: list[tuple[str, int]] = []
        # 引用块嵌套深度 > 0 表示当前 paragraph 应走引用样式
        self.quote_depth: int = 0
        self.table_ctx: _TableCtx | None = None
        self._paragraph: Paragraph | None = None

    # ----- token 遍历 -----

    def walk(self, tokens: Iterable) -> None:
        for tok in tokens:
            self._dispatch(tok)

    def _dispatch(self, tok) -> None:
        t = tok.type
        if t == "heading_open":
            self._flush_inline()
            tag = tok.tag  # h1..h6
            level = int(tag[1])
            self._paragraph = self.doc.add_paragraph()
            S.style_heading_paragraph(self._paragraph, level)
            self._heading_level = level
            self._heading_font = self._pick_heading_font(level)
            self._heading_size = self._pick_heading_size(level)
            # 仅四级及以下加粗（用户要求：三级楷体不加粗、四级仿宋加粗）
            self._heading_bold = level >= 4

        elif t == "heading_close":
            self._flush_inline()
            # 仅一级标题后追加一个空段（公文标题与正文之间留出视觉空白）
            if self._heading_level == 1:
                blank = self.doc.add_paragraph()
                S.style_blank_paragraph(blank)
                self._heading_level = None  # 防 heading_close 二次触发

        elif t == "paragraph_open":
            in_list = bool(self.list_stack) and getattr(self, "_list_pending_prefix", False)
            self._flush_inline()
            self._paragraph = self.doc.add_paragraph()
            if self.quote_depth > 0:
                S.style_quote_paragraph(self._paragraph)
                self._heading_font = C.FONT_KAITI
                self._heading_size = C.SIZE_SAN_HAO
                self._heading_level = None
                self._heading_bold = False
            elif in_list:
                S.style_list_paragraph(self._paragraph, getattr(self, "_list_depth", 0))
                self._heading_font = None
                self._heading_size = None
                self._heading_level = None
                self._heading_bold = False
            else:
                S.style_body_paragraph(self._paragraph)
                self._heading_font = None
                self._heading_size = None
                self._heading_level = None
                self._heading_bold = False

        elif t == "paragraph_close":
            self._flush_inline()

        elif t == "blockquote_open":
            self._flush_inline()
            self.quote_depth += 1
            # 真正的 paragraph 在 paragraph_open 时创建；这里只设标志

        elif t == "blockquote_close":
            self._flush_inline()
            self.quote_depth = max(0, self.quote_depth - 1)

        elif t == "bullet_list_open":
            # 用户要求：Markdown 的 `-` 无序列表也转换为 1. 2. 3. 有序编号。
            # 复用 ordered 处理路径，只是来源不同。
            self.list_stack.append(("ordered", 0))
        elif t == "bullet_list_close":
            self.list_stack.pop()
        elif t == "ordered_list_open":
            self.list_stack.append(("ordered", 0))
        elif t == "ordered_list_close":
            self.list_stack.pop()

        elif t == "list_item_open":
            # 列表项由紧随其后的 paragraph_open 真正创建段落；
            # 这里只标记：接下来的 paragraph / text 走列表样式、并补上编号前缀。
            self._flush_inline()
            kind, _ = self.list_stack[-1]
            depth = len(self.list_stack) - 1
            if kind == "ordered":
                self.list_stack[-1] = ("ordered", self.list_stack[-1][1] + 1)
                self._list_prefix = f"{self.list_stack[-1][1]}."
            else:
                self._list_prefix = f"{C.BULLET_CHAR}  "
            self._list_pending_prefix = True
            self._list_depth = depth

        elif t == "list_item_close":
            self._flush_inline()
            self._list_pending_prefix = False

        elif t == "code_block_open":
            self._flush_inline()
            self._in_code_block = True
            self._paragraph = self.doc.add_paragraph()
            S.style_code_paragraph(self._paragraph)
            # 给代码块加浅灰底纹便于阅读
            self._shade_paragraph(self._paragraph, "F2F2F2")
            self._heading_level = None
            self._heading_font = C.FONT_FANGSONG
            self._heading_size = C.SIZE_XIAO_SI
            self._heading_bold = False

        elif t == "code_block_close":
            self._flush_inline()
            self._in_code_block = False

        elif t == "fence" or (t == "code_inline" and getattr(self, "_in_code_block", False)):
            # fence 携带代码内容；code_inline 在 inline 流里单独处理
            self._flush_inline()
            text = tok.content.rstrip("\n")
            run = self._paragraph.add_run(text)
            S.style_run(
                run,
                font_choices=C.FONT_FANGSONG,
                size_pt=C.SIZE_XIAO_SI,
            )

        elif t == "hr":
            self._flush_inline()
            p = self.doc.add_paragraph()
            self._add_horizontal_rule(p)

        elif t == "table_open":
            self._flush_inline()
            self._open_table()

        elif t == "table_close":
            self._flush_inline()
            self._close_table()

        elif t == "tr_open":
            self._open_table_row()
        elif t == "tr_close":
            self._close_table_row()
        elif t == "th_open" or t == "td_open":
            self._open_table_cell(is_header=(t == "th_open"))
        elif t == "th_close" or t == "td_close":
            self._close_table_cell()

        elif t == "inline":
            self._push_inline(tok.children or [])
        elif t == "text":
            self._push_text(tok.content)
        elif t == "code_inline":
            self._push_code(tok.content)
        elif t == "softbreak":
            self._push_text("\n")
        elif t == "hardbreak":
            self._push_text("\n")
            if self._paragraph is not None:
                self._paragraph.add_run().add_break()

        elif t == "image":
            self._flush_inline()
            src = ""
            alt = ""
            if tok.attrs:
                src = tok.attrs.get("src", "")
                alt = tok.attrs.get("title", "") or tok.attrs.get("alt", "")
            self._insert_image(src, alt)

        # 兜底：忽略 html_block、html_inline 等非目标元素

    # ----- inline 处理 -----

    def _push_inline(self, children) -> None:
        for child in children:
            ct = child.type
            if ct == "text":
                self._push_text(child.content)
            elif ct == "code_inline":
                self._push_code(child.content)
            elif ct == "softbreak":
                self._push_text(" ")
            elif ct == "hardbreak":
                if self._paragraph is not None:
                    self._paragraph.add_run().add_break()
            elif ct == "strong_open":
                self._inline_state = getattr(self, "_inline_state", _InlineState())
                self._inline_state.bold = True
            elif ct == "strong_close":
                if getattr(self, "_inline_state", None):
                    self._inline_state.bold = False
            elif ct == "em_open":
                self._inline_state = getattr(self, "_inline_state", _InlineState())
                self._inline_state.italic = True
            elif ct == "em_close":
                if getattr(self, "_inline_state", None):
                    self._inline_state.italic = False
            elif ct == "link_open":
                self._inline_state = getattr(self, "_inline_state", _InlineState())
                self._inline_state.link_href = child.attrs.get("href", "")
            elif ct == "link_close":
                if getattr(self, "_inline_state", None):
                    self._inline_state.link_href = None
            elif ct == "image":
                self._flush_inline()
                src = (child.attrs or {}).get("src", "")
                alt = (child.attrs or {}).get("title", "") or (child.attrs or {}).get("alt", "")
                self._insert_image(src, alt)
            else:
                # 其他 inline 节点，递归其 children
                if child.children:
                    self._push_inline(child.children)

    def _in_table_cell(self) -> bool:
        ctx = self.table_ctx
        return ctx is not None and ctx.current_cell is not None

    def _push_text(self, text: str) -> None:
        if text == "":
            return

        # 表格单元格：把纯文本累加到 cell.text_parts，
        # 粗/斜等样式在 _close_table 时再做一次近似处理（粗体用 ** 包裹判断）
        if self._in_table_cell():
            ctx = self.table_ctx
            if ctx.current_cell is not None:
                ctx.current_cell.text_parts.append(text)
            return

        if self._paragraph is None:
            return

        state = getattr(self, "_inline_state", None) or _InlineState()
        # 如果是列表项首段，先插入前缀（数字或点）
        if getattr(self, "_list_pending_prefix", False):
            prefix_run = self._paragraph.add_run(self._list_prefix)
            S.style_run(
                prefix_run,
                font_choices=C.FONT_FANGSONG,
                size_pt=C.SIZE_SAN_HAO,
            )
            self._list_pending_prefix = False

        run = self._paragraph.add_run(text)
        S.style_run(
            run,
            font_choices=self._heading_font or C.FONT_FANGSONG,
            size_pt=self._heading_size or C.SIZE_SAN_HAO,
            bold=bool(self._heading_bold or state.bold),
            italic=bool(state.italic),
        )
        if state.link_href:
            _add_hyperlink(self._paragraph, run, state.link_href)

    def _push_code(self, code: str) -> None:
        if self._in_table_cell():
            ctx = self.table_ctx
            if ctx.current_cell is not None:
                ctx.current_cell.text_parts.append(code)
            return
        if self._paragraph is None:
            return
        run = self._paragraph.add_run(code)
        S.style_run(
            run,
            font_choices=("Consolas", "Courier New"),
            size_pt=C.SIZE_XIAO_SI,
            bold=True,
        )

    def _flush_inline(self) -> None:
        # 当前实现 inline 是即时写入，这里仅用于清理状态
        self._inline_state = _InlineState()

    # ----- 工具 -----

    def _pick_heading_font(self, level: int):
        # 依据 GB/T 9704-2012：
        #   一级标题：方正小标宋简体  二号 居中
        #   二级标题：黑体            三号 左对齐
        #   三级标题：楷体_GB2312     三号 左对齐（不加粗）
        #   四级及以下：仿宋_GB2312   三号 左对齐 + 加粗
        if level == 1:
            return C.FONT_XIAOBIAOSONG
        if level == 2:
            return C.FONT_HEITI
        if level == 3:
            return C.FONT_KAITI
        return C.FONT_FANGSONG

    def _pick_heading_size(self, level: int) -> float:
        if level == 1:
            return C.SIZE_ER_HAO
        return C.SIZE_SAN_HAO

    def _shade_paragraph(self, paragraph: Paragraph, color_hex: str) -> None:
        pPr = paragraph._p.get_or_add_pPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), color_hex)
        pPr.append(shd)

    def _add_horizontal_rule(self, paragraph: Paragraph) -> None:
        pPr = paragraph._p.get_or_add_pPr()
        pBdr = OxmlElement("w:pBdr")
        bottom = OxmlElement("w:bottom")
        bottom.set(qn("w:val"), "single")
        bottom.set(qn("w:sz"), "6")
        bottom.set(qn("w:space"), "1")
        bottom.set(qn("w:color"), "auto")
        pBdr.append(bottom)
        pPr.append(pBdr)

    # ----- 表格 -----

    def _open_table(self) -> None:
        self._flush_inline()
        self.table_ctx = _TableCtx(rows=[], current_row=None, current_cell=None)

    def _close_table(self) -> None:
        ctx = self.table_ctx
        if ctx is None or not ctx.rows:
            self.table_ctx = None
            return
        cols = max(len(r) for r in ctx.rows)
        # 默认宽度：版心宽度 156mm 均分
        usable_mm = C.PAGE_WIDTH_MM - C.MARGIN_LEFT_MM - C.MARGIN_RIGHT_MM
        col_width_emu = int(Emu(Mm(usable_mm / cols).emu))
        table = self.doc.add_table(rows=len(ctx.rows), cols=cols)
        table.style = "Table Grid"
        table.alignment = WD_ALIGN_PARAGRAPH.CENTER
        table.autofit = False
        for ri, row in enumerate(ctx.rows):
            for ci, content in enumerate(row):
                cell = table.rows[ri].cells[ci]
                cell.width = col_width_emu
                # 清空默认段落
                for p in list(cell.paragraphs):
                    p._element.getparent().remove(p._element)
                p = cell.add_paragraph()
                # 表格 cell 样式：小四、单倍行距、水平+垂直居中、段前段后 0、不首行缩进；
                # 默认全部不加粗（用户 2026-07-21 16:56 要求"均不加粗"）
                S.style_table_cell_paragraph(p)
                run = p.add_run(content.text)
                S.style_run(
                    run,
                    font_choices=C.FONT_HEITI if (content.header or ri == 0) else C.FONT_FANGSONG,
                    size_pt=C.SIZE_XIAO_SI,  # 小四 12pt
                    bold=False,
                )
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        self.table_ctx = None

    def _open_table_row(self) -> None:
        if self.table_ctx is not None:
            self.table_ctx.current_row = []

    def _close_table_row(self) -> None:
        ctx = self.table_ctx
        if ctx is not None and ctx.current_row is not None:
            ctx.rows.append(ctx.current_row)
            ctx.current_row = None

    def _open_table_cell(self, *, is_header: bool) -> None:
        if self.table_ctx is None or self.table_ctx.current_row is None:
            return
        self._flush_inline()
        self.table_ctx.current_cell = _TableCell(header=is_header)

    def _close_table_cell(self) -> None:
        ctx = self.table_ctx
        if ctx is None or ctx.current_row is None or ctx.current_cell is None:
            return
        ctx.current_row.append(ctx.current_cell)
        ctx.current_cell = None
        # 进入下一个 inline 流（markdown-it 会接着发 children）

    # ----- 图片 -----

    def _insert_image(self, src: str, alt: str = "") -> None:
        if not src:
            return
        if self._paragraph is None:
            return

        img_bytes, _ext = _fetch_image(src)
        if img_bytes is None:
            run = self._paragraph.add_run(f"[图片加载失败: {src}]")
            S.style_run(run, font_choices=C.FONT_FANGSONG, size_pt=C.SIZE_SAN_HAO, italic=True)
            return

        run = self._paragraph.add_run()
        try:
            image = run.add_picture(io.BytesIO(img_bytes))
            max_emu = int(Emu(Cm(14).emu))
            if image.width.emu > max_emu:
                ratio = max_emu / image.width.emu
                image.width = Emu(int(image.width.emu * ratio))
                image.height = Emu(int(image.height.emu * ratio))
            self._paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        except Exception as e:
            run = self._paragraph.add_run(f"[图片解析失败: {src} ({e})]")
            S.style_run(run, font_choices=C.FONT_FANGSONG, size_pt=C.SIZE_SAN_HAO, italic=True)


# ============================== 内部数据结构 ==============================

class _InlineState:
    def __init__(self) -> None:
        self.bold = False
        self.italic = False
        self.link_href: str | None = None


class _TableCell:
    def __init__(self, *, header: bool) -> None:
        self.header = header
        self.text_parts: list[str] = []
        self.align = WD_ALIGN_PARAGRAPH.CENTER if header else WD_ALIGN_PARAGRAPH.LEFT
        self.is_first_row_strong = False

    @property
    def text(self) -> str:
        return "".join(self.text_parts)


class _TableCtx:
    def __init__(self, rows: list, current_row: list | None, current_cell: _TableCell | None) -> None:
        self.rows = rows
        self.current_row = current_row
        self.current_cell = current_cell


# ============================== 工具：图片下载 + 超链接 ==============================

def _fetch_image(src: str) -> tuple[bytes | None, str | None]:
    if src.startswith(("http://", "https://")):
        try:
            r = requests.get(src, timeout=10)
            r.raise_for_status()
            ext = src.rsplit(".", 1)[-1].split("?", 1)[0].lower()
            return r.content, ext
        except Exception:
            return None, None
    p = Path(src)
    if p.is_file():
        return p.read_bytes(), p.suffix.lstrip(".").lower()
    return None, None


def _add_hyperlink(paragraph: Paragraph, run: Run, url: str) -> None:
    """把 Run 替换为超链接（保留原有文本）。"""
    part = paragraph.part
    r_id = part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    # 给文本加下划线 + 蓝色
    run.font.color.rgb = None  # 保持默认
    r_element = run._element
    rPr = r_element.get_or_add_rPr()
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    rPr.append(color)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)
    # 把 run 移进 hyperlink
    r_element.getparent().remove(r_element)
    hyperlink.append(r_element)
    paragraph._p.append(hyperlink)
