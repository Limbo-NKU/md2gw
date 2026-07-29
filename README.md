# md2gongwen · Markdown → 公文格式 Word 转换器

将 Markdown 文件转换为符合 **GB/T 9704—2012《党政机关公文格式》** 的可编辑 `.docx`，输出可在 Microsoft Word / WPS Office 中二次编辑。

## 特性

| 类别 | 内容 |
|---|---|
| 排版标准 | GB/T 9704—2012：A4、页边距 上37/下35/左28/右26 mm |
| 大标题（一级） | 方正小标宋简体，二号 (22pt)，居中，无首行缩进；标题后插入一个空段 |
| 二级标题 | 黑体，三号 (16pt)，左对齐，首行缩进 2 字符 (32pt) |
| 三级标题 | 楷体_GB2312，三号 (16pt)，左对齐，首行缩进 2 字符（不加粗）|
| 四级及以下 | 仿宋_GB2312，三号 (16pt)，加粗，首行缩进 2 字符 |
| 正文 | 仿宋_GB2312 + Times New Roman，三号 (16pt)，首行缩进 2 字符，固定行距 28pt，两端对齐，段前段后 0 |
| 表格 | 小四 (12pt)，单倍行距，水平+垂直居中，段前段后 0；表头黑体 / 内容仿宋_GB2312，**全部不加粗**；cell 段不加首行缩进 |
| 列表 | 仿宋 三号 (16pt)，首行缩进 2 字符；**Markdown `-` 与 `1.` 统一转换为 `1. 2. 3. …` 有序编号**，独立计数 |
| 引用块 | 楷体_GB2312，三号，左缩进 2 字符 |
| 代码块 | 仿宋_GB2312，小四号 (12pt)，左对齐，浅灰底纹 |
| 图片 | 仿宋_GB2312 上下文，等比缩放到 ≤ 14cm，居中 |
| 链接 | 蓝色单下划线，可点击 |
| 段前段后间距 | 全部 = 0 行 |
| 输出 | 100% 可在 Word/WPS 中二次编辑 |

## 安装

### 方式 A：从源码（推荐，开发者）

需要 Python ≥ 3.7：

```bash
git clone <repo-url> md2gongwen
cd md2gongwen
python -m pip install -r requirements.txt
```

### 方式 B：单文件二进制（无需装 Python）

下载与目标平台对应的 `md2gongwen-<os>-<arch>` 二进制，赋予执行权限：

```bash
chmod +x md2gongwen-linux-arm64
./md2gongwen-linux-arm64 input.md -o output.docx
```

> 二进制构建方法见 `offline/README.md`（针对 Python 3.7 + Linux ARM64 离线环境）。

## 使用

### 命令行

```bash
# 最常用：转换 sample.md → sample.docx（同目录生成）
python -m md2gongwen input.md

# 指定输出路径
python -m md2gongwen input.md -o /path/to/result.docx

# 从标准输入读取（管道）
cat input.md | python -m md2gongwen - > out.docx

# 设置 docx 标题属性（不影响正文，仅写入 core properties）
python -m md2gongwen input.md --title "关于 XX 的通知"

# 查看帮助
python -m md2gongwen --help
```

参数说明：

| 参数 | 说明 |
|---|---|
| `input` | Markdown 文件路径；传 `-` 或省略则从 stdin 读取 |
| `-o/--output PATH` | 输出 docx 路径；默认与输入同名（扩展名替换为 .docx）|
| `--title TITLE` | 写入 docx 的文档标题属性（核心属性，不影响正文）|
| `-V/--version` | 打印版本 |

### 作为 Python 库

```python
from md2gongwen.renderer import render_markdown_to_docx
from pathlib import Path

md_text = Path("input.md").read_text(encoding="utf-8")
render_markdown_to_docx(
    md_text,
    output_path="output.docx",
    title="我的公文标题",
)
```

## 项目结构

```
md2gongwen/
├── README.md
├── requirements.txt              # 运行时依赖（python-docx 等）
├── requirements-build.txt        # 打包依赖（含 PyInstaller）
├── LICENSE                       # MIT 许可
├── .gitignore
├── md2gongwen/                   # 核心代码
│   ├── __init__.py
│   ├── __main__.py               # python -m md2gongwen 入口
│   ├── cli.py                    # argparse CLI
│   ├── parser.py                 # markdown-it-py 解析
│   ├── renderer.py               # token → docx 核心
│   ├── styles.py                 # 公文样式应用
│   └── config.py                 # 字号/字体/页边距常量
├── examples/
│   ├── sample.md                 # 示例 Markdown
│   └── sample.docx               # 示例输出（重新运行 CLI 即可覆盖）
├── tests/
│   └── test_smoke.py             # 8 个端到端 smoke test
└── offline/                      # 离线打包脚本（Linux ARM64 / Py3.7）
    ├── README.md
    ├── download_wheels.sh
    └── build.sh
```

## 测试

```bash
python tests/test_smoke.py
```

8 个 smoke test，全部通过后将看到：

```
[PASS] test_cli_runs_and_creates_docx
[PASS] test_page_setup_is_gongwen_format
[PASS] test_heading_fonts_and_sizes
[PASS] test_body_list_table
[PASS] test_h1_followed_by_blank_paragraph
[PASS] test_headings_have_first_line_indent_and_zero_spacing
[PASS] test_list_items_have_first_line_indent
[PASS] test_table_cell_style
全部 8 个 smoke test 通过 ✓
```

## 离线打包（Linux ARM64 + Python 3.7）

**前提**：当前（Windows）环境无法交叉编译 Linux ARM64 二进制。需要：

1. 在联网的 **Linux ARM64 机器**（或 `linux/arm64` docker 容器）上：

   ```bash
   ./offline/download_wheels.sh     # 下载所有 wheel 到 ./wheels/
   ```

2. 把项目目录（含 `wheels/`）scp 到内网的目标机

3. 在目标机执行：

   ```bash
   ./offline/build.sh              # 离线安装 + PyInstaller 打包
   ./dist/md2gongwen input.md -o out.docx
   ```

详细步骤、注意事项、常见问题见 [`offline/README.md`](offline/README.md)。

## 公文排版规则速查

| 元素 | eastAsia 字体 | 字号 | 加粗 | 对齐 | 首行缩进 | 段前段后 |
|---|---|---|---|---|---|---|
| `#` 一级标题 | 方正小标宋简体 | 22pt | × | 居中 | × | 0 |
| `##` 二级标题 | 黑体 | 16pt | × | 左对齐 | 32pt | 0 |
| `###` 三级标题 | 楷体_GB2312 | 16pt | × | 左对齐 | 32pt | 0 |
| `####` 四级及以下 | 仿宋_GB2312 | 16pt | ✓ | 左对齐 | 32pt | 0 |
| 正文段落 | 仿宋_GB2312 + Times New Roman | 16pt | × | 两端对齐 | 32pt | 0 |
| 有序列表项 | 仿宋_GB2312 | 16pt | × | 左对齐 | 32pt | 0 |
| 表格表头 | 黑体 | **小四 12pt** | × | **居中** | × | 0 |
| 表格正文 | 仿宋_GB2312 | **小四 12pt** | × | **居中** | × | 0 |
| 引用块 | 楷体_GB2312 | 16pt | × | 两端对齐 | (左缩进32pt) | 0 |

修改规则：所有常量集中在 `md2gongwen/config.py`，所有样式函数集中在 `md2gongwen/styles.py`。

## 已知限制

- **字体回退**：方正小标宋简体需要方正字库授权。用户机器若无该字体，Word 会自动回退到默认宋体；如需视觉保真，请在目标机器安装方正字库。
- **只做正文版式**：不生成发文字号、红色分隔线、主送机关、签发人、版记、印章等公文版头版尾元素。
- **嵌入字体未实现**：当前不嵌入字体到 docx 内（含方正小标宋）。若需嵌入，需要在 `font_manager.py` 中通过 OOXML 的 `fontTable.xml + embeddedFontPart` 实现。
- **图片远端 URL 下载**：当前用同步 `requests` 下载，10s 超时。批量转换大量外链图片时较慢。
- **不解析 Markdown 内嵌 HTML**：出于排版可控考虑，HTML 标签会被忽略，按纯文本输出。

## 字体优先级（conftest / styles 自动回退）

| 类别 | 优先级 |
|---|---|
| 一级标题 | 方正小标宋简体 → 方正小标宋_GBK → FZXiaoBiaoSong-B05S → 华文小标宋 → STSong-Bold → Source Han Serif SC Heavy |
| 二级 | 黑体 → SimHei → STHeiti → Microsoft YaHei |
| 三级 / 引用 | 楷体_GB2312 → 楷体 → KaiTi → STKaiti |
| 正文 / 表格正文 / 列表 / 代码 | 仿宋_GB2312 → 仿宋 → FangSong → STFangsong |
| 西文（ascii/hAnsi/cs）| Times New Roman → Liberation Serif |

## 二次开发

修改字号 / 字体 / 页边距等基础常量：编辑 `md2gongwen/config.py`，无需改其他地方。

修改某个元素的样式细节：在 `md2gongwen/styles.py` 找对应 `style_xxx_paragraph` 函数调整。

新增 Markdown 元素：编辑 `md2gongwen/renderer.py` 的 `_dispatch` 方法，新增一个 `elif t == "..."` 分支。

## 许可

MIT License — 见 `LICENSE`。
