@echo off
chcp 65001 >nul 2>&1
REM download_wheels.bat
REM ------------------------------------------------------------------
REM 在联网 Windows 机器上运行，下载 linux/aarch64 + Python 3.7 的 wheel
REM 然后把整个项目目录拷到内网 Linux ARM64 机器执行 build.sh 即可
REM ------------------------------------------------------------------
setlocal

cd /d "%~dp0\.."

if not exist wheels mkdir wheels

echo [1/3] 下载适用于 linux/aarch64、Python 3.7 的所有依赖 wheel ...
pip download --dest wheels/ --only-binary=:all: --platform manylinux2014_aarch64 --python-version 37 --implementation cp --abi cp37m -r requirements-build.txt
if errorlevel 1 (
    echo.
    echo ❌ 下载失败，请检查网络连接和 pip 版本
    exit /b 1
)

echo.
echo [2/3] 下载结果：
dir /b wheels\

echo.
echo [3/3] 下载完成。
echo.
echo 下一步：
echo    1. 把整个项目目录拷贝到内网 Linux ARM64 机器
echo    2. 在目标机器执行：chmod +x offline/build.sh ^&^& ./offline/build.sh
echo    3. 产物路径：dist/md2gongwen
echo.

endlocal
