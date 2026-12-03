@echo off
chcp 65001 > nul

echo ==================================================
echo  1. Xスクリーンショット解析 ＆ 取材マスタ・速報更新
echo ==================================================
python "C:\Users\naka8\Desktop\がっつり\Xposts\analyze_x_screenshots.py"
if %errorlevel% neq 0 (
    echo [ERROR] Xスクリーンショット解析でエラーが発生しました。
    pause
    exit /b 1
)

echo.
echo ==================================================
echo  2. Excel集計 ＆ 全28店舗HTML・バトル・サイトマップ生成
echo ==================================================
cd /d "C:\Users\naka8\Desktop\仕事\toujouslo"
python build_site.py
if %errorlevel% neq 0 (
    echo [ERROR] サイト生成スクリプト(build_site.py)でエラーが発生しました。
    pause
    exit /b 1
)

echo.
echo ==================================================
echo  3. GitHubへ自動コミット ＆ プッシュ
echo ==================================================
git add .
git diff --cached --quiet
if %errorlevel% equ 0 (
    echo [INFO] 更新差分がないためプッシュをスキップしました。
    pause
    exit /b 0
)

git commit -m "Auto-update site pages, stats, and X notices (%date% %time:~0,5%)"
git push
if %errorlevel% neq 0 (
    echo [ERROR] git push に失敗しました。ネットワークや認証状態を確認してください。
    pause
    exit /b 1
)

echo.
echo === 完了：約1分後に本番サイトへ反映されます ===
pause