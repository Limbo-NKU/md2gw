#!/bin/sh
#
# build.sh
# ------------------------------------------------------------------
# 在 **离线 Linux ARM64 + Python 3.7** 机器上运行此脚本，把 md2gongwen
# 打包成单文件可执行 dist/md2gongwen。
#
# 使用前提：
#   1. 本项目根目录下已存在 ./wheels/（从联网机下载好的所有依赖 wheel）
#   2. 系统已安装 Python 3.7（python3.7 + pip）
#
# 用法：
#   sh offline/build.sh
#
# 退出码：
#   0   成功
#   非 0 任意一步失败
# ------------------------------------------------------------------
set -eu

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
PROJECT_ROOT="$(cd "$SCRIPT_DIR/.." && pwd)"
cd "$PROJECT_ROOT"

WHEELS_DIR="$PROJECT_ROOT/wheels"

if [ ! -d "$WHEELS_DIR" ]; then
    echo "[X] ./wheels/ 目录不存在，请先在联网机器执行下载脚本" >&2
    exit 1
fi

# 找到 python3.7
if command -v python3.7 >/dev/null 2>&1; then
    PYTHON_BIN="${PYTHON_BIN:-python3.7}"
elif command -v python3 >/dev/null 2>&1; then
    PYTHON_BIN="${PYTHON_BIN:-python3}"
elif command -v python >/dev/null 2>&1; then
    PYTHON_BIN="${PYTHON_BIN:-python}"
else
    echo "[X] 未找到 python3.7 / python3 / python，请先安装 Python 3.7" >&2
    exit 1
fi

echo "[1/6] 检查 Python 版本 ..."
$PYTHON_BIN --version
$PYTHON_BIN -m pip --version || {
    echo "[X] pip 不可用，请安装: $PYTHON_BIN -m ensurepip" >&2
    exit 1
}

echo "[2/6] 升级 pip（从本地 wheel，兼容 manylinux2014 标签）..."
# pip-24.0 是最后支持 Python 3.7 的版本
$PYTHON_BIN -m pip install --no-index --find-links "$WHEELS_DIR" --upgrade pip 2>/dev/null || \
    echo "     (pip 升级跳过，将使用 wheel 重命名兼容方案)"

echo "[3/6] 兼容处理：重命名 manylinux2014 wheel 为 linux_aarch64 ..."
# 老版本 pip (<19.3) 不认识 manylinux2014 / manylinux_2_17 标签
# 且 manylinux1 只定义了 x86_64/i686，不含 aarch64
# 改为 linux_aarch64 后任何版本 pip 都接受（前提是本机确实是 aarch64 Linux）
for whl in "$WHEELS_DIR"/*manylinux*; do
    [ -f "$whl" ] || continue
    newname=$(echo "$whl" | sed 's/manylinux_2_17_aarch64\.manylinux2014_aarch64/linux_aarch64/g; s/manylinux2014_aarch64/linux_aarch64/g')
    if [ "$whl" != "$newname" ]; then
        echo "     $(basename "$whl") -> $(basename "$newname")"
        mv "$whl" "$newname"
    fi
done

echo "[4/6] 用本地 wheel 离线安装所有依赖（--no-deps 逐个安装，兼容老 pip）..."
# 老版本 pip 在 --no-index + --find-links 下解析传递依赖时有 bug
# 用 --no-deps 逐个安装可完全绕过标签匹配问题
for whl in "$WHEELS_DIR"/*.whl; do
    echo "     installing $(basename "$whl")"
    $PYTHON_BIN -m pip install --no-index --no-deps "$whl" || {
        echo "[!] 安装 $(basename "$whl") 失败（非致命，继续）"
    }
done

echo "[5/5] 执行 PyInstaller 打包 ..."
rm -rf build dist
$PYTHON_BIN -m PyInstaller \
    --onefile \
    --name md2gongwen \
    --paths "$PROJECT_ROOT" \
    --collect-submodules markdown_it \
    --collect-data markdown_it \
    md2gongwen/__main__.py

if [ ! -f dist/md2gongwen ]; then
    echo "[X] 打包失败，未生成 dist/md2gongwen" >&2
    exit 1
fi
chmod +x dist/md2gongwen

echo ""
echo "=== 打包完成 ==="
echo "   二进制路径: $PROJECT_ROOT/dist/md2gongwen"
file dist/md2gongwen 2>/dev/null || true
echo ""
echo "使用示例："
echo "   ./dist/md2gongwen input.md -o output.docx"
