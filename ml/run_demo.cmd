@echo off
rem One-click smoke test of the whole pipeline. ASCII only on purpose: cmd.exe mis-parses UTF-8 batch lines.
chcp 65001 >nul
setlocal
cd /d "%~dp0"
set "PY=%~dp0.venv\Scripts\python.exe"
if not exist "%PY%" if exist "%LOCALAPPDATA%\Programs\Python\Python312\python.exe" set "PY=%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
if not exist "%PY%" set "PY=python"
"%PY%" -X utf8 -I "%~dp0run_demo.py"
echo.
pause
