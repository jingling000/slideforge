@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"

rem Double-click launcher: prepares .venv once, then opens the workbench.
where py >nul 2>nul
if %errorlevel%==0 (
  py -3 launch.py %*
  goto :end
)
where python >nul 2>nul
if %errorlevel%==0 (
  python launch.py %*
  goto :end
)

echo.
echo 没有找到 Python（需要 3.9 或更高版本）。
echo 1. 打开 https://www.python.org/downloads/ 下载安装
echo 2. 安装时勾选 "Add python.exe to PATH"
echo 3. 安装完成后重新双击 start.bat
echo.
pause

:end
endlocal
