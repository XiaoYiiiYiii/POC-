@echo off
chcp 936 >nul
title 安装依赖 - POC 出入库录单助手
cd /d "%~dp0"

echo 正在查找 Python ...
set "PY="
where py >nul 2>nul
if not errorlevel 1 set "PY=py -3"
if not defined PY (
  where python >nul 2>nul
  if not errorlevel 1 set "PY=python"
)
if not defined PY goto NOPY

echo 使用：%PY%
echo.
%PY% -m pip install --upgrade pip
%PY% -m pip install -r requirements.txt
echo.
echo 依赖安装结束。
pause
exit /b 0

:NOPY
echo.
echo  [X] 没找到 Python
echo      请先安装 Python 3.12（安装时勾选 Add python.exe to PATH）
echo      https://www.python.org/downloads/release/python-3120/
echo.
pause
exit /b 1