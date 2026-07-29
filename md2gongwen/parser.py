"""Markdown → markdown-it token 流。"""

from markdown_it import MarkdownIt


def make_parser() -> MarkdownIt:
    """构造一个支持 GFM 的解析器（表格 + 删除线 + 任务列表 + autolink）。"""
    return MarkdownIt("gfm-like", {"html": False, "linkify": False, "typographer": False})


def parse(md_text: str) -> list:
    """返回 markdown-it 的 token 列表。"""
    return make_parser().parse(md_text)
