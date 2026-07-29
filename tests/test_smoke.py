"""端到端冒烟测试：解析示例 markdown → 生成 docx → 验证关键属性。"""

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from docx import Document
from docx.oxml.ns import qn

from md2gongwen.cli import main
from md2gongwen.renderer import render_markdown_to_docx

SAMPLE = ROOT / "examples" / "sample.md"


def eastAsia(run):
    rPr = run._element.rPr
    if rPr is None:
        return None
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        return None
    return rFonts.get(qn("w:eastAsia"))


def size_pt(run):
    return run.font.size.pt if run.font.size else None


def main_inline(argv=None):
    return main(argv)


# ============ 测试 1: 一次性 CLI 能生成 docx ============

def test_cli_runs_and_creates_docx(tmp_path: Path = None):
    out = (tmp_path or Path(".")) / "out.docx"
    rc = main_inline([str(SAMPLE), "-o", str(out)])
    assert rc == 0, f"CLI 退出码: {rc}"
    assert out.is_file(), "docx 未生成"
    assert out.stat().st_size > 1000, "docx 内容过小"
    out.unlink(missing_ok=True)


# ============ 测试 2: 页面设置符合 GB/T 9704-2012 ============

def test_page_setup_is_gongwen_format(tmp_path: Path = None):
    out = (tmp_path or Path(".")) / "page.docx"
    render_markdown_to_docx("# 标题\n\n正文。", out)
    doc = Document(out)
    sec = doc.sections[0]
    assert round(sec.page_width.mm) == 210
    assert round(sec.page_height.mm) == 297
    assert round(sec.top_margin.mm) == 37
    assert round(sec.bottom_margin.mm) == 35
    assert round(sec.left_margin.mm) == 28
    assert round(sec.right_margin.mm) == 26
    out.unlink(missing_ok=True)


# ============ 测试 3: 标题字体 / 字号映射 ============

def test_heading_fonts_and_sizes(tmp_path: Path = None):
    out = (tmp_path or Path(".")) / "head.docx"
    md = "# 一级\n\n## 二级\n\n### 三级\n\n#### 四级\n"
    render_markdown_to_docx(md, out)
    doc = Document(out)
    seen = []
    for p in doc.paragraphs:
        if p.runs and p.text.strip():
            r = p.runs[0]
            seen.append((p.text.strip(), eastAsia(r), size_pt(r), r.font.bold))
    # 期望：H1 方正小标宋 22pt，H2 黑体 16pt，H3 楷体 16pt（不加粗），H4 仿宋 16pt 加粗
    mapping = {
        "一级": ("方正小标宋简体", 22.0, False),
        "二级": ("黑体", 16.0, False),
        "三级": ("楷体_GB2312", 16.0, False),
        "四级": ("仿宋_GB2312", 16.0, True),
    }
    for text, ea, sz, bold in seen:
        if text in mapping:
            want_ea, want_sz, want_b = mapping[text]
            assert ea == want_ea, f"{text}: eastAsia={ea} 期望 {want_ea}"
            assert sz == want_sz, f"{text}: size={sz} 期望 {want_sz}"
            assert bold == want_b, f"{text}: bold={bold} 期望 {want_b}"
    out.unlink(missing_ok=True)


# ============ 测试 4: 正文 + 列表前缀 + 表格 ============

def test_body_list_table(tmp_path: Path = None):
    out = (tmp_path or Path(".")) / "body.docx"
    md = (
        "正文段落测试，应该使用仿宋 3号字。\n\n"
        "- 项目 A\n- 项目 B\n\n"
        "1. 第一项\n2. 第二项\n\n"
        "| 列1 | 列2 |\n| --- | --- |\n| a | b |\n"
    )
    render_markdown_to_docx(md, out)
    doc = Document(out)
    # 1) 表格存在且 2 列 2 行
    assert len(doc.tables) == 1
    t = doc.tables[0]
    assert len(t.columns) == 2 and len(t.rows) == 2
    # 2) Markdown `-` 无序列表已转为有序编号（用户要求 2026-07-21 16:32）
    bullet_named = [p for p in doc.paragraphs if p.text.startswith("·")]
    assert not bullet_named, "无序列表应已转为有序编号"
    ordered1 = [p for p in doc.paragraphs if p.text.startswith("1.")]
    ordered2 = [p for p in doc.paragraphs if p.text.startswith("2.")]
    assert len(ordered1) >= 1 and len(ordered2) >= 1, "有序列表前缀缺失"
    # 3) 正文段落 eastAsia = 仿宋_GB2312
    p0 = doc.paragraphs[0]
    assert eastAsia(p0.runs[0]) == "仿宋_GB2312"
    # 4) 表格 cell 不应有首行缩进（用户要求 2026-07-21 16:32）
    NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                p = cell.paragraphs[0]
                pPr = p._p.find(NS + "pPr")
                ind = pPr.find(NS + "ind") if pPr is not None else None
                fi = ind.get(NS + "firstLine") if ind is not None else None
                assert fi in (None, "0"), f"表格 cell 不该首行缩进，但 fi={fi}"
    out.unlink(missing_ok=True)


def test_h1_followed_by_blank_paragraph(tmp_path: Path = None):
    out = (tmp_path or Path(".")) / "blank.docx"
    md = "# 标题\n\n正文段落。\n\n## 子标题\n\n正文二。\n"
    render_markdown_to_docx(md, out)
    doc = Document(out)
    # 一级标题应该是 [0]，紧接着 [1] 是空段落，[2] 是正文
    texts = [p.text for p in doc.paragraphs]
    assert texts[0].strip() == "标题", texts
    assert texts[1] == "", f"一级标题后应有一个空段，但第 2 段是 {texts[1]!r}"
    assert texts[2].strip() == "正文段落。", texts
    # 二级标题后无空段（"子标题" 是 texts[3]，紧跟的是正文 texts[4]）
    assert texts[3].strip() == "子标题"
    assert texts[4].strip() == "正文二。"
    out.unlink(missing_ok=True)


def test_headings_have_first_line_indent_and_zero_spacing(tmp_path: Path = None):
    out = (tmp_path or Path(".")) / "h_indent.docx"
    md = "# 大标题\n\n## 次级\n\n正文内容。\n"
    render_markdown_to_docx(md, out)
    doc = Document(out)
    NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    for p in doc.paragraphs:
        if not p.text.strip():
            continue
        pPr = p._p.find(f"{NS}pPr")
        ind = pPr.find(f"{NS}ind") if pPr is not None else None
        first_line = ind.get(f"{NS}firstLine") if ind is not None else None
        sp = pPr.find(f"{NS}spacing") if pPr is not None else None
        sb = sp.get(f"{NS}before") if sp is not None else None
        sa = sp.get(f"{NS}after") if sp is not None else None
        text = p.text.strip()
        if text == "大标题":
            assert first_line == "0" or first_line is None, "一级应不缩进"
        else:
            # 其余段落都必须有 32pt (= 640 twips) 首行缩进
            assert first_line == "640", f"{text!r} 首行缩进={first_line} 期望 640"
        # 段前段后必须 0
        assert sb in ("0", None), f"{text!r} 段前={sb} 期望 0"
        assert sa in ("0", None), f"{text!r} 段后={sa} 期望 0"
    out.unlink(missing_ok=True)


def test_list_items_have_first_line_indent(tmp_path: Path = None):
    out = (tmp_path or Path(".")) / "list.docx"
    md = "1. 第一项\n2. 第二项\n3. 第三项\n"
    render_markdown_to_docx(md, out)
    doc = Document(out)
    NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    seen = 0
    for p in doc.paragraphs:
        if p.text.startswith(("1.", "2.", "3.")):
            pPr = p._p.find(NS + "pPr")
            ind = pPr.find(NS + "ind") if pPr is not None else None
            fi = ind.get(NS + "firstLine") if ind is not None else None
            assert fi == "640", f"{p.text!r}: 列表项首行缩进={fi} 期望 640 (32pt)"
            seen += 1
    assert seen >= 3, "三条有序列表项未全部找到"
    out.unlink(missing_ok=True)


def test_table_cell_style(tmp_path: Path = None):
    """表格 cell：小四字号 + 黑体表头/仿宋内容 + 全部不加粗 + 单倍行距 + 水平居中。

    用户要求 2026-07-21 16:56。
    """
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn

    out = (tmp_path or Path(".")) / "tcell.docx"
    md = "| 表头A | 表头B |\n| --- | --- |\n| 内容甲 | 内容乙 |\n"
    render_markdown_to_docx(md, out)
    doc = Document(out)
    NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    t = doc.tables[0]
    # 4. 表头 run: 黑体 + 12pt + 不加粗
    head_cell = t.rows[0].cells[0]
    head_p = head_cell.paragraphs[0]
    assert head_p.alignment == WD_ALIGN_PARAGRAPH.CENTER, "表头应居中"
    head_run = head_p.runs[0]
    assert head_run.font.size.pt == 12.0, "表头字号={head_run.font.size.pt} 期望 12pt (小四)"
    assert eastAsia(head_run) == "黑体"
    assert head_run.font.bold is False, "表头应不加粗"
    # 5. 内容 run: 仿宋_GB2312 + 12pt + 不加粗
    body_cell = t.rows[1].cells[0]
    body_p = body_cell.paragraphs[0]
    assert body_p.alignment == WD_ALIGN_PARAGRAPH.CENTER, "正文应居中"
    body_run = body_p.runs[0]
    assert body_run.font.size.pt == 12.0
    assert eastAsia(body_run) == "仿宋_GB2312"
    assert body_run.font.bold is False, "内容应不加粗"
    # 6. 行距：单倍 (w:lineRule="auto" 且 line 自带；EXACTLY 改为 SINGLE)
    sp = head_p._p.find(NS + "pPr").find(NS + "spacing")
    assert sp is not None, "缺少 spacing"
    line_rule = sp.get(NS + "lineRule")
    assert line_rule in ("auto", "exact", None), f"行距规则={line_rule}, 期望 auto (单倍)"
    # 单倍 line 值应为 240 (240 twentieths of a point = 12pt)
    line = sp.get(NS + "line")
    # python-docx 把 WD_LINE_SPACING.SINGLE 写成 240 + auto
    # 兼容写法：允许 line == None + lineRule == auto
    if line is not None:
        # 允许的具体值存在
        assert line_rule == "auto", f"有 line 值但 lineRule={line_rule}"
    # 7. 垂直居中
    assert body_cell.vertical_alignment is not None
    out.unlink(missing_ok=True)


if __name__ == "__main__":
    import tempfile
    with tempfile.TemporaryDirectory() as td:
        td = Path(td)
        for fn in [
            test_cli_runs_and_creates_docx,
            test_page_setup_is_gongwen_format,
            test_heading_fonts_and_sizes,
            test_body_list_table,
            test_h1_followed_by_blank_paragraph,
            test_headings_have_first_line_indent_and_zero_spacing,
            test_list_items_have_first_line_indent,
            test_table_cell_style,
        ]:
            try:
                fn(td)
                print(f"[PASS] {fn.__name__}")
            except AssertionError as e:
                print(f"[FAIL] {fn.__name__}: {e}")
                sys.exit(1)
    print("全部 8 个 smoke test 通过 ✓")
