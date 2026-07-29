#!/usr/bin/env bash
#
# download_wheels.sh
# ------------------------------------------------------------------
# 在 **联网机器** 上运行此脚本，把 md2gongwen 打包所需的所有 Python
# wheel（manylinux2014_aarch64 平台 / Python 3.7 ABI）下载到 ./wheels/
# 然后把整个项目目录（含 ./wheels/）拷到内网 Linux ARM64 机器
# 运行 ./offline/build.sh 即可生成单文件二进制。
#
# 用法：
#   ./offline/download_wheels.sh
#
# 产物：
#   wheels/  ← ~11 MB，包含 pyinstaller / python-docx / markdown-it-py
#             requests / Pillow / lxml / typing-extensions 等所有依赖
# ------------------------------------------------------------------
set -euo pipefail

# 切到脚本所在的目录（项目根）
SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
PROJECT_ROOT="$(cd "$SCRIPT_DIR/.." && pwd)"
cd "$PROJECT_ROOT"

# 仅下载，不安装；如果 wheel 已存在会跳过
mkdir -p wheels

echo "[1/3] 下载适用于 linux/aarch64、Python 3.7 的所有依赖 wheel ..."
pip download \
    --dest wheels/ \
    --only-binary=:all: \
    --platform manylinux2014_aarch64 \
    --python-version 37 \
    --implementation cp \
    --abi cp37m \
    -r requirements-build.txt

echo "[2/3] 下载结果："
ls -lh wheels/ | tail -20

TOTAL=$(du -sh wheels/ | cut -f1)
echo "[3/3] 总大小: $TOTAL"

cat <<EOF

✅ 下载完成。下一步：
   1. 把整个项目目录拷贝到内网 Linux ARM64 机器：
        scp -r <项目根目录> <user>@<linux-arm64-host>:/path/
   2. 在目标机器执行：
        ./offline/build.sh
   3. 产物路径： dist/md2gongwen  （单文件二进制，可直接运行）

EOF
