@echo off
chcp 936 >nul
setlocal
cd /d "%~dp0"

set "PY=C:\Users\Peizhi\AppData\Local\Programs\Python\Python312\python.exe"
if not exist "%PY%" set "PY=python"

set "GIT=C:\Program Files\Git\cmd\git.exe"
if not exist "%GIT%" set "GIT=git"

echo ============================================
echo   生成并发布日历
echo ============================================
echo.

"%PY%" build.py
if errorlevel 1 goto FAIL

echo.
echo [1/3] 暂存变更...
"%GIT%" add -A

echo [2/3] 提交...
"%GIT%" commit -m "update calendar" >nul 2>&1
if errorlevel 1 echo       内容无变化，跳过提交

echo [3/3] 推送...
"%GIT%" push
if errorlevel 1 goto PUSHFAIL

echo.
echo ============================================
echo   完成。线上约 1 分钟内生效。
echo   订阅地址：https://peizhi.github.io/calendar/calendar.ics
echo ============================================
pause
exit /b 0

:FAIL
echo.
echo [x] 生成失败，未上传。
echo     请检查「日程表.xlsx」中「标题」和「开始」两列是否为空。
pause
exit /b 1

:PUSHFAIL
echo.
echo [x] 推送失败。
echo     若弹出登录窗口，请用 GitHub 账号完成授权后重试。
pause
exit /b 1