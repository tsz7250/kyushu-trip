@echo off
chcp 65001 >nul

cd /d "%~dp0.."

echo ========================================
echo 從 Excel 重新產生脫敏靜態網頁...
echo ========================================
python work\build_web.py
if errorlevel 1 (
    echo.
    echo [錯誤] 網頁建置或隱私檢查未通過，已中止！
    pause
    exit /b 1
)

echo.
echo [完成] 已更新 outputs\web\index.html
pause
