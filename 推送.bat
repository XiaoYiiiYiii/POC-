@echo off
chcp 936 >nul
title 推送 - POC 出入库录单助手（Gitee + GitHub）
cd /d "%~dp0"

rem 把常见 git 安装位置补进 PATH（本机 git 装在 E 盘）
set "PATH=%PATH%;E:\Tools\git\cmd;E:\Git\cmd;D:\Git\cmd;%ProgramFiles%\Git\cmd"

echo ============================================
echo    POC 出入库录单助手  ·  推送（双仓库）
echo    目录：%CD%
echo ============================================
echo.

where git >nul 2>nul
if errorlevel 1 goto NOGIT

git rev-parse --is-inside-work-tree >nul 2>nul
if errorlevel 1 goto NOTREPO

echo [当前改动]
git status --short
echo.

set "DIRTY="
for /f "delims=" %%i in ('git status --porcelain') do set "DIRTY=1"
if not defined DIRTY goto PUSH

set "MSG="
set /p "MSG=请输入本次改动说明（直接回车＝更新）："
if not defined MSG set "MSG=更新"
echo.
git add -A
if errorlevel 1 goto ADDERR
git commit -m "%MSG%"
if errorlevel 1 goto COMMITERR
echo.

:PUSH
echo [推送] 正在同步到 Gitee 和 GitHub ...
git push origin master
if errorlevel 1 goto PUSHFAIL

echo.
echo  完成：两个仓库都已是最新。
echo.
echo  窗口 5 秒后自动关闭...
ping -n 6 127.0.0.1 >nul
exit /b 0


rem ================== 异常提示 ==================

:NOGIT
echo  [X] 没找到 git
echo      本机 git 在 E:\Tools\git，若被移动过，请把路径补进本 bat 的 PATH。
echo.
pause
exit /b 1

:NOTREPO
echo  [X] 当前目录不是 git 仓库
echo      请确认项目是用 git clone 拉下来的，而不是解压的 ZIP。
echo.
pause
exit /b 1

:ADDERR
echo  [X] git add 失败
echo      常见原因：文件被占用（先关掉正在运行的程序）。
echo      排查：git status
echo.
pause
exit /b 1

:COMMITERR
echo  [X] 提交失败
echo      常见原因：没有可提交的改动，或提交说明为空。
echo      排查：git status
echo.
pause
exit /b 1

:PUSHFAIL
echo.
echo  [X] 推送没有全部成功
echo.
echo      可能是一个仓库成功、另一个失败（按上面的输出顺序判断）。
echo      处理办法：
echo        1) 网络问题：等一下再双击本 bat 重跑一次即可（已成功的不会重复）
echo        2) GitHub 证书报错：本项目已单独关闭其 SSL 校验，若换电脑需重设：
echo             git config http.https://github.com/.sslVerify false
echo        3) 被拒（rejected）：远端有别人推的新提交，先双击 一键更新.bat 再推
echo.
pause
exit /b 1