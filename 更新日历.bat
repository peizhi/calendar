@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"

set "PATH=%PATH%;C:\Program Files\Git\cmd;C:\Users\Peizhi\AppData\Local\Programs\Python\Python312;C:\Users\Peizhi\AppData\Local\Programs\Python\Python312\Scripts"

echo ============================================
echo   生成并发布日历
echo ============================================
echo.

python build.py
if errorlevel 1 (
    echo.
    echo [x] 生成失败，未上传。
    pause
    exit /b 1
)

echo.
echo [1/3] 暂存变更...
git add -A

echo [2/3] 提交...
git commit -m "update calendar %date% %time%" >nul 2>&1
if errorlevel 1 echo      （内容无变化，跳过提交）

echo [3/3] 推送...
git push
if errorlevel 1 (
    echo.
    echo [x] 推送失败。若是第一次，可能需要在弹出的窗口里登录 GitHub。
    pause
    exit /b 1
)

echo.
echo ============================================
echo   完成。云端约 1 分钟内生效。
echo ============================================
pause
