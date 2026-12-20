@echo off
chcp 65001 >nul
title PPTX 极清自适应压缩工具 v1.0

set "SCRIPT_DIR=%~dp0"
set "INPUT_PATH=%~1"

if "%INPUT_PATH%"=="" (
    echo ============================================================
    echo   PPTX 极清自适应压缩工具 v1.0
    echo   用法：直接把 .pptx / .pdf 或图片文件夹拖到本文件图标上即可
    echo ============================================================
    echo.
    set /p "INPUT_PATH=或者把文件拖进此窗口后按回车："
)

:: 去掉可能多余的双引号
set "INPUT_PATH=%INPUT_PATH:"=%"

if "%INPUT_PATH%"=="" (
    echo 未输入任何文件，已退出。
    pause
    exit /b 1
)

echo.
set "TARGET_MB=19.5"
set /p "TARGET_MB=请输入目标体积上限 MB（直接回车默认 19.5，严守 20MB 红线）："
if "%TARGET_MB%"=="" set "TARGET_MB=19.5"

echo.
python -u "%SCRIPT_DIR%ppt_compressor_v1.py" "%INPUT_PATH%" --target %TARGET_MB%

echo.
if errorlevel 1 (
    echo [压缩未完成，请查看上方提示]
) else (
    echo [压缩完成！新文件已保存在原文件同目录，原文件未被修改]
)
pause
