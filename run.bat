@echo off
cd /d "%~dp0"
chcp 65001 >nul
set PYTHONUTF8=1
set PYTHONIOENCODING=utf-8

echo ============================================
echo   GongBiaoKu Standards Export Tool
echo ============================================
echo.

set "VENV_PY=.venv\Scripts\python.exe"
set "PYCMD="

python --version >nul 2>&1
if not errorlevel 1 set "PYCMD=python"
if not defined PYCMD (
    py -3 --version >nul 2>&1
    if not errorlevel 1 set "PYCMD=py -3"
)
if not defined PYCMD goto :nopython

set "READY=0"
if exist "%VENV_PY%" (
    "%VENV_PY%" -c "import openpyxl,requests" >nul 2>&1
    if not errorlevel 1 set "READY=1"
)
if "%READY%"=="1" goto :run

echo [SETUP] First run - installing dependencies, please wait...
if not exist "%VENV_PY%" (
    %PYCMD% -m venv .venv
    if errorlevel 1 goto :globalpip
)
"%VENV_PY%" -m pip install --upgrade pip
"%VENV_PY%" -m pip install -r requirements.txt
if not errorlevel 1 goto :run
echo [SETUP] Default index failed, trying Tsinghua mirror...
"%VENV_PY%" -m pip install -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple
if errorlevel 1 goto :piperror
goto :run

:globalpip
echo [SETUP] venv unavailable, installing into current Python...
%PYCMD% -m pip install -r requirements.txt
if not errorlevel 1 goto :runpy
%PYCMD% -m pip install -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple
:runpy
%PYCMD% main.py %*
goto :end

:run
echo.
"%VENV_PY%" main.py %*
goto :end

:nopython
echo [ERROR] Python was not found on this computer.
echo Install Python 3.8+ from https://www.python.org/downloads/
echo and tick "Add python.exe to PATH" during installation.
goto :end

:piperror
echo [ERROR] Dependency installation failed. Check your network and re-run this file.

:end
echo.
pause
