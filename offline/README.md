# 离线打包指南（Linux ARM64 / Python 3.7）

目标：在一台**联网机器**上把所需 Python 包下载到本地，再把整个项目目录拷贝到一台**离线 Linux ARM64 + Python 3.7**的机器上，最终产出单文件二进制 `dist/md2gongwen`。

## 为什么不能用 Windows 直接交叉编译

- PyInstaller 不支持从 Windows 跨平台构建 Linux 二进制
- 当前机器未安装 Docker / QEMU / WSL
- 因此采用「联网机下载 wheels → 离线机安装 wheels + 打包」两步走

## 步骤

### 步骤 1：在联网机器下载 wheel

> 联网机器**可以是 Windows**。`pip download --platform` 只是按目标平台下载 wheel，不需要本机是 Linux ARM64。

Windows（CMD 或双击）：

```bat
offline\download_wheels.bat
```

Linux / macOS / Git Bash：

```bash
./offline/download_wheels.sh
```

这会创建 `./wheels/` 目录（~11 MB），包含所有依赖的 manylinux2014_aarch64 + cp37m wheel：

- python-docx 1.1.0
- markdown-it-py 2.2.0
- requests 2.31.0
- Pillow 9.5.0
- typing-extensions 4.7.1
- pyinstaller 5.13.0（打包工具，仅 build 时需要）
- 间接依赖：lxml, charset-normalizer, urllib3, idna, certifi, mdurl, altgraph, pefile, pyinstaller-hooks-contrib, setuptools, packaging, pywin32-ctypes（最后两个 PyInstaller 通用依赖，可忽略）

> **说明**：脚本通过 `--platform manylinux2014_aarch64 --python-version 37 --abi cp37m`
> 指定目标平台，因此**在任何联网机器（Windows / macOS / Linux x86）上都能正确下载
> ARM64 的 wheel**。无需 Docker 或 QEMU。

### 步骤 2：把项目目录拷贝到离线机

```bash
scp -r <项目根目录> user@linux-arm64-host:/opt/md2gongwen/
```

确保离线机上有：
- Python 3.7（`python3.7 --version`）
- pip（如果用系统 Python，可能需要 `apt install python3-pip` 或类似）
- 网络环境**完全离线**

### 步骤 3：在离线机执行打包

```bash
cd /opt/md2gongwen
./offline/build.sh
```

脚本会：
1. 用本地 wheel 安装运行时依赖（不联网）
2. 安装 PyInstaller 5.13.0
3. 打包生成 `dist/md2gongwen`（单文件 ARM64 可执行）
4. `chmod +x` 并打印使用示例

### 步骤 4：运行

```bash
./dist/md2gongwen input.md -o output.docx
./dist/md2gongwen --help
```

## 常见问题

### Q1: `pip download` 在 ARM64 上找不到 wheel

A: 部分老库（如 `python-docx 1.1` / `requests 2.31`）主要是 `py3-none-any`（纯 Python），不分平台。其他（C 扩展）必须用目标平台下载。

### Q2: `pywin32-ctypes` 出现在 wheels 里但用不到

A: PyInstaller 5.13 的元数据依赖中列了它，仅在做 Windows 钩子时用。在 Linux 上会被 pip 装上但不生效，可忽略。

### Q3: Python 版本不匹配

A: 修改 `./offline/download_wheels.sh` 里 `--python-version 37` 和 `--abi cp37m` 到你目标机器的 Python 版本（如 3.9 → `39` / `cp39`）。

### Q4: Pillow / lxml 安装失败（ABI 不匹配）

A: 99% 是 wheel 平台不匹配。在 ARM64 下载并在 ARM64 安装即可。
