@echo off
chcp 65001 >nul
setlocal enabledelayedexpansion

echo ========================================
echo   PDF 转 Word - 自动安装依赖并打包
echo ========================================
echo.

REM 检查 Python 是否可用
python --version >nul 2>&1
if errorlevel 1 (
    echo [错误] 未检测到 Python，请先安装 Python 3.9 或更高版本。
    pause
    exit /b 1
)

echo [1/3] 安装项目依赖...
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
if errorlevel 1 (
    echo [错误] 依赖安装失败。
    pause
    exit /b 1
)

echo.
echo [2/3] 查找 PyMuPDF 二进制文件...
set ADD_BINARY_ARGS=
for /f "delims=" %%i in ('python -c "import fitz, os, glob; dirs=set(); dirs.add(os.path.dirname(fitz.__file__)); import pymupdf; dirs.add(os.path.dirname(pymupdf.__file__)); [print(d) for d in sorted(dirs)]"') do (
    echo 扫描目录: %%i
    for %%f in ("%%i\*.dll") do (
        set ADD_BINARY_ARGS=!ADD_BINARY_ARGS! --add-binary "%%f;."
    )
    for %%f in ("%%i\_mupdf*.pyd") do (
        set ADD_BINARY_ARGS=!ADD_BINARY_ARGS! --add-binary "%%f;."
    )
)

if "!ADD_BINARY_ARGS!"=="" (
    echo [错误] 未找到 PyMuPDF 的 DLL 或 PYD 文件。
    pause
    exit /b 1
)

echo.
echo [3/3] 使用 PyInstaller 打包...
echo.

set ICON_ARG=
if exist "app.ico" (
    set ICON_ARG=--icon=app.ico
)

python -m PyInstaller ^
    --noconfirm ^
    --clean ^
    --onefile ^
    --windowed ^
    --name "PDF转Word" ^
    %ICON_ARG% ^
    --hidden-import=fitz ^
    --hidden-import=pdf2docx ^
    --exclude-module=matplotlib ^
    --exclude-module=scipy ^
    --exclude-module=pandas ^
    --exclude-module=IPython ^
    --exclude-module=notebook ^
    --exclude-module=tkinter.test ^
    %ADD_BINARY_ARGS% ^
    main.py

if errorlevel 1 (
    echo [错误] 打包失败。
    pause
    exit /b 1
)

echo.
echo ========================================
echo   打包完成！
echo   可执行文件位置: dist\PDF转Word.exe
echo ========================================
pause
