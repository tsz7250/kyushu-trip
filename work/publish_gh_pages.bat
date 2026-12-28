@echo off
chcp 65001 >nul
setlocal enabledelayedexpansion

cd /d "%~dp0.."

echo ========================================
echo [1/3] 從 Excel 重新產生脫敏靜態網頁...
echo ========================================
python work\build_web.py
if errorlevel 1 (
    echo.
    echo [錯誤] 網頁建置或隱私檢查未通過，已中止發布！
    pause
    exit /b 1
)

echo.
echo ========================================
echo [2/3] 檢查 outputs\web 獨立 Git 倉庫...
echo ========================================
cd /d "%~dp0..\outputs\web"

if not exist ".git" (
    echo 首次發布：於 outputs\web 初始化獨立 Git 倉庫（原始 Excel 不會上傳）...
    git init -b main
)

for /f "delims=" %%i in ('git remote get-url origin 2^>nul') do set "REMOTE_URL=%%i"
if not defined REMOTE_URL (
    echo.
    echo 尚未綁定 GitHub Pages Public Repo。
    echo 請先在 GitHub 網頁建立一個空的 Public Repo，然後貼上 HTTPS 網址
    echo 例如：https://github.com/你的帳號/kyushu-trip.git
    set /p "INPUT_URL=請貼上 Repo URL（直接按 Enter 可略過推送）："
    if "!INPUT_URL!"=="" (
        echo 已略過推送。網頁已更新於 outputs\web\index.html。
        pause
        exit /b 0
    )
    git remote add origin "!INPUT_URL!"
    set "REMOTE_URL=!INPUT_URL!"
)

echo.
echo ========================================
echo [3/3] 推送 index.html 至 GitHub Pages...
echo ========================================
git add index.html .nojekyll

git diff --cached --quiet
if not errorlevel 1 (
    echo 網頁內容與上次發布完全相同，無需推送。
    pause
    exit /b 0
)

for /f "tokens=1-4 delims=/ " %%a in ('date /t') do set "TODAY=%%a-%%b-%%c"
for /f "tokens=1-2 delims=:." %%a in ('time /t') do set "NOW=%%a:%%b"
git commit -m "Update itinerary !TODAY! !NOW!"
git push -u origin main
if errorlevel 1 (
    echo.
    echo [錯誤] git push 失敗，請確認 GitHub 登入權限或遠端網址：!REMOTE_URL!
    pause
    exit /b 1
)

echo.
echo [完成] 已推送至 GitHub Pages，約 30-60 秒後手機網址即更新！
pause
