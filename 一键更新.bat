@echo off
chcp 936 >nul
title 一键更新 - POC 出入库录单助手
cd /d "%~dp0"

rem 把常见 git 安装位置补进 PATH（本机 git 装在 E 盘）
set "PATH=%PATH%;E:\Tools\git\cmd;E:\Git\cmd;D:\Git\cmd;%ProgramFiles%\Git\cmd"

echo ============================================
echo    POC 出入库录单助手  ·  一键更新
echo    目录：%CD%
echo ============================================
echo.

where git >nul 2>nul
if errorlevel 1 goto NOGIT

git rev-parse --is-inside-work-tree >nul 2>nul
if errorlevel 1 goto NOTREPO

echo [当前版本]
git log -1 --format="    %%h  %%ad  %%s" --date=short
echo.

echo [1/3] 连接远端...
git fetch --prune >nul 2>nul
if errorlevel 1 goto NETFAIL

set "INCOMING="
for /f "delims=" %%i in ('git rev-list --count "HEAD..@{u}" 2^>nul') do set "INCOMING=%%i"
if "%INCOMING%"=="0" goto UPTODATE
if not defined INCOMING goto DOPULL
echo [2/3] 远端有 %INCOMING% 个新提交：
git log --oneline -8 "HEAD..@{u}"
echo.
goto DOPULL

:DOPULL
set "STASHED="
for /f "delims=" %%i in ('git status --porcelain') do set "STASHED=1"
if not defined STASHED goto PULLNOW

echo        本机有未提交改动，先暂存（拉取后可恢复）...
git stash push -u -m "auto-update-before-pull" >nul
if errorlevel 1 goto STASHFAIL

:PULLNOW
echo [3/3] 拉取最新代码...
git pull --ff-only
if errorlevel 1 goto PULLFAIL

if not defined STASHED goto FINISH

echo.
echo        恢复本机改动...
git stash pop
if errorlevel 1 goto POPFAIL

:FINISH
echo.
echo [更新后版本]
git log -1 --format="    %%h  %%ad  %%s" --date=short
echo.
echo  完成。data\ 目录里的本机配置没有被改动。
echo.
echo  窗口 8 秒后自动关闭...
ping -n 9 127.0.0.1 >nul
exit /b 0

:UPTODATE
echo [2/3] 已经是最新版本，无需更新。
echo [3/3] 跳过拉取。
goto FINISH


rem ================== 异常提示 ==================

:NOGIT
echo  [X] 没找到 git
echo.
echo      这台电脑还没装 git。本项目用的是免安装版：
echo        下载 MinGit 解压到 E:\Tools\git 即可
echo        或安装 Git for Windows：https://git-scm.com/download/win
echo.
pause
exit /b 1

:NOTREPO
echo  [X] 当前目录不是 git 仓库
echo.
echo      这个文件夹可能是直接下载的 ZIP 包，不带 git 记录。
echo      请改用以下任一方式：
echo        1) 用 git clone 重新拉一份：git clone ^<仓库地址^> D:\poc-inventory-entry-and-exit
echo        2) 或者继续用网页下载 ZIP 的方式手动替换代码
echo.
pause
exit /b 1

:NETFAIL
echo  [X] 连不上远端仓库
echo.
echo      这不是代码问题，通常是网络。可以依次试：
echo        1) 浏览器打开 https://gitee.com 或 https://github.com ，确认能上网
echo        2) GitHub 在国内经常连不上，本项目默认走 Gitee
echo        3) 公司网络限制时，用手机热点试一次
echo        4) 查看远端：git remote -v
echo.
pause
exit /b 1

:STASHFAIL
echo  [X] 暂存本机改动失败
echo.
echo      请先手动处理：git status
echo      （一般是有文件被占用，关掉正在运行的程序再试）
echo.
pause
exit /b 1

:PULLFAIL
echo.
echo  [X] 拉取失败
echo.
echo      常见原因：远端改过的文件，你本机也改过，git 不敢覆盖。
echo      处理办法（按需选一种）：
echo        1) 看冲突文件：      git status
echo        2) 放弃本机改动：    git checkout -- .
echo        3) 保留本机改动：    先把改过的文件复制到别处，再执行第 2 步
echo      注意：data\ 目录不在 git 管理内，本机配置不会因此丢失。
echo.
if defined STASHED echo      你刚才的改动已存在 stash 里，可用 git stash list 查看
pause
exit /b 1

:POPFAIL
echo.
echo  [!] 代码已更新，但恢复你本机改动时冲突了
echo.
echo      你的改动没有丢，在 stash 里：
echo        查看：git stash list
echo        取出：git stash pop（处理冲突后）
echo.
pause
exit /b 0