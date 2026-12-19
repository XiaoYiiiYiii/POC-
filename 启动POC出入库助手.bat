@echo off
chcp 936 >nul
title POC 出入库录单助手
cd /d "%~dp0"

rem ===== 找 pythonw.exe（无控制台窗口）=====
set "PYW="
if exist "%LOCALAPPDATA%\Programs\Python\Python313\pythonw.exe" set "PYW=%LOCALAPPDATA%\Programs\Python\Python313\pythonw.exe"
if not defined PYW if exist "%LOCALAPPDATA%\Programs\Python\Python312\pythonw.exe" set "PYW=%LOCALAPPDATA%\Programs\Python\Python312\pythonw.exe"
if not defined PYW if exist "%LOCALAPPDATA%\Programs\Python\Python311\pythonw.exe" set "PYW=%LOCALAPPDATA%\Programs\Python\Python311\pythonw.exe"
if not defined PYW if exist "C:\Python312\pythonw.exe" set "PYW=C:\Python312\pythonw.exe"
if not defined PYW if exist "D:\Python312\pythonw.exe" set "PYW=D:\Python312\pythonw.exe"
if not defined PYW if exist "E:\Python312\pythonw.exe" set "PYW=E:\Python312\pythonw.exe"
if not defined PYW if exist "F:\Python312\pythonw.exe" set "PYW=F:\Python312\pythonw.exe"
if not defined PYW if exist "D:\Python313\pythonw.exe" set "PYW=D:\Python313\pythonw.exe"
if not defined PYW if exist "E:\Python313\pythonw.exe" set "PYW=E:\Python313\pythonw.exe"
if not defined PYW for /f "delims=" %%i in ('where pythonw 2^>nul') do if not defined PYW set "PYW=%%i"

if not defined PYW (
  echo.
  echo  [X] 没找到 pythonw.exe
  echo      请先安装 Python 3.12 并勾选 Add python.exe to PATH，
  echo      或在本 bat 里把 PYW 改成你的 pythonw.exe 完整路径。
  echo.
  pause
  exit /b 1
)

for %%i in ("%PYW%") do set "PY=%%~dpipython.exe"

rem ===== 依赖自检 =====
"%PY%" -c "import uiautomation, win32gui, pyautogui, pyperclip, openpyxl" 1>nul 2>nul
if errorlevel 1 (
  echo.
  echo  [!] 缺少依赖库，请先双击运行 安装依赖.bat
  echo.
  pause
  exit /b 1
)

start "" "%PYW%" "%~dp0poc_assistant.py"
exit /b 0