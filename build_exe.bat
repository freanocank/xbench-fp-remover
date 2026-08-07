@echo off
setlocal
chcp 65001 >nul
title 生成 Xbench 误报清理工具
cd /d "%~dp0"

set "PYTHONHOME="
set "PYTHONPATH="
set "BUILD_VENV=%~dp0.build-venv"
set "BUILD_PYTHON=%~dp0.build-venv\Scripts\python.exe"

echo ================================================
echo   生成 Xbench 误报清理工具.exe
echo ================================================
echo.

if exist "%BUILD_PYTHON%" goto install_build_dependencies

where py >nul 2>nul
if not errorlevel 1 goto create_build_venv_with_py

where python >nul 2>nul
if not errorlevel 1 goto create_build_venv_with_python

echo 未找到 Python。请先安装 Python 3.9+。
echo 安装时勾选 Add Python to PATH。
echo.
pause
endlocal & exit /b 1

:create_build_venv_with_py
py -3 -m venv "%BUILD_VENV%"
goto check_build_venv

:create_build_venv_with_python
python -m venv "%BUILD_VENV%"

:check_build_venv
if exist "%BUILD_PYTHON%" goto install_build_dependencies
echo 打包隔离环境创建失败。请删除 .build-venv 后重试。
echo.
pause
endlocal & exit /b 1

:install_build_dependencies
echo [1/2] 安装打包组件...
"%BUILD_PYTHON%" -m pip install -q -r requirements.txt -r requirements-build.txt
if errorlevel 1 (
    echo 安装失败。请检查网络、磁盘空间、权限或删除 .build-venv 后重试。
    echo.
    pause
    endlocal & exit /b 1
)

echo [2/2] 正在生成 exe，请稍候...
"%BUILD_PYTHON%" "%~dp0tools\build_exe.py"
if errorlevel 1 (
    echo.
    echo 生成失败。请截图上方信息反馈给技术人员。
    echo.
    pause
    endlocal & exit /b 1
)

echo.
echo 已完成。
echo 文件位置：dist\Xbench误报清理工具\Xbench误报清理工具.exe
echo.
pause
endlocal
