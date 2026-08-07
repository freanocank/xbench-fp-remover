@echo off
setlocal
chcp 65001 >nul
title Xbench 误报清理工具
cd /d "%~dp0"

set "PYTHONHOME="
set "PYTHONPATH="
set "EXE=%~dp0dist\Xbench误报清理工具\Xbench误报清理工具.exe"
set "VENV=%~dp0.venv"
set "VENV_PYTHON=%~dp0.venv\Scripts\python.exe"

echo ================================================
echo   Xbench 误报清理工具
echo ================================================
echo.

if exist "%EXE%" goto run_exe

echo 未找到已打包的 exe，改用 Python 备用方式启动。
echo.

if exist "%VENV_PYTHON%" goto install_runtime

where py >nul 2>nul
if not errorlevel 1 goto create_venv_with_py

where python >nul 2>nul
if not errorlevel 1 goto create_venv_with_python

echo 未找到 Python，也未找到 exe。
echo 请双击 dist\Xbench误报清理工具\Xbench误报清理工具.exe
echo 或联系技术人员生成 exe。
echo.
pause
endlocal & exit /b 1

:create_venv_with_py
py -3 -m venv "%VENV%"
goto check_venv

:create_venv_with_python
python -m venv "%VENV%"

:check_venv
if exist "%VENV_PYTHON%" goto install_runtime
echo Python 隔离环境创建失败。
echo 请删除 .venv 后重试，或联系技术人员生成 exe。
echo.
pause
endlocal & exit /b 1

:install_runtime
echo 检查组件...
"%VENV_PYTHON%" -m pip install -q -r "%~dp0requirements.txt"
if errorlevel 1 (
    echo 组件安装失败。请检查网络、磁盘空间、权限或删除 .venv 后重试。
    echo.
    pause
    endlocal & exit /b 1
)

"%VENV_PYTHON%" "%~dp0remove_fp.py" %*
set "RC=%errorlevel%"
endlocal & exit /b %RC%

:run_exe
"%EXE%" %*
set "RC=%errorlevel%"
endlocal & exit /b %RC%
