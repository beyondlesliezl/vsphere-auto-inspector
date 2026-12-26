@echo off
chcp 65001 >nul
setlocal

if "%~1"=="" (
    echo ==============================================================
    echo   vSphere Auto Inspector · Excel 控制台一键拖拽启动器
    echo ==============================================================
    echo 使用方法：请直接将客户 Excel 配置文件（如 clients\DemoCorp.xlsx）
    echo 鼠标拖拽到本「运行巡检.bat」图标上松开即可自动开始巡检！
    echo.
    pause
    exit /b 1
)

cd /d "%~dp0"

set "PY_EXE=python"
if exist "%~dp0.venv\Scripts\python.exe" set "PY_EXE=%~dp0.venv\Scripts\python.exe"
if exist "%~dp0venv\Scripts\python.exe" set "PY_EXE=%~dp0venv\Scripts\python.exe"

echo 正在使用 %PY_EXE% 执行巡检：%1
"%PY_EXE%" "%~dp0run_excel.py" "%~1"
echo.
pause
