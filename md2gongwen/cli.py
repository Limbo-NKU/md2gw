"""命令行入口。

用法：
    python -m md2gongwen input.md -o output.docx
    python -m md2gongwen input.md                 # 默认 output.docx
    python -m md2gongwen -                       # 从 stdin 读取
    python -m md2gongwen --help
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from . import __version__
from .renderer import render_markdown_to_docx


def _build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="md2gongwen",
        description="Markdown → 公文格式 Word (.docx) 转换器（GB/T 9704-2012 排版）",
    )
    p.add_argument(
        "input",
        nargs="?",
        default="-",
        help="Markdown 文件路径；传 - 或省略则从 stdin 读取",
    )
    p.add_argument(
        "-o", "--output",
        help="输出 .docx 路径；默认与输入同名（扩展名替换为 .docx）",
    )
    p.add_argument(
        "--title",
        help="写入 docx 的文档标题属性（核心属性，不影响正文）",
    )
    p.add_argument(
        "-V", "--version",
        action="version",
        version=f"md2gongwen {__version__}",
    )
    return p


def _read_input(source: str) -> tuple[str, Path | None]:
    """读取输入并返回 (md_text, input_path_for_default_output)。"""
    if source == "-" or source == "":
        data = sys.stdin.read()
        return data, None
    path = Path(source)
    if not path.is_file():
        raise FileNotFoundError(f"找不到输入文件: {source}")
    return path.read_text(encoding="utf-8"), path


def main(argv: list[str] | None = None) -> int:
    args = _build_parser().parse_args(argv)
    try:
        md_text, src_path = _read_input(args.input)
    except FileNotFoundError as e:
        print(f"[错误] {e}", file=sys.stderr)
        return 1
    except Exception as e:  # pragma: no cover
        print(f"[错误] 读取输入失败: {e}", file=sys.stderr)
        return 1

    if args.output:
        out_path = Path(args.output)
    elif src_path is not None:
        out_path = src_path.with_suffix(".docx")
    else:
        out_path = Path("output.docx")

    try:
        saved = render_markdown_to_docx(md_text, out_path, title=args.title)
    except Exception as e:  # pragma: no cover
        print(f"[错误] 转换失败: {e}", file=sys.stderr)
        return 2

    print(f"[OK] 已生成: {saved}")
    return 0


if __name__ == "__main__":  # pragma: no cover
    raise SystemExit(main())
