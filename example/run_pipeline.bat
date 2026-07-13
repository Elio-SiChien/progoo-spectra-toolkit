@echo off
REM Progoo 光谱工具箱 — 一键两步流程 (Windows)
REM 在当前目录运行：从原始 .xls 提取光谱 → 去重清洗

echo ===== Step 1: progoo-extract (光谱提取) =====
python ..\progoo-extract\extract_spectra.py
if %errorlevel% neq 0 (
    echo Step 1 失败，退出。
    pause
    exit /b %errorlevel%
)

echo.
echo ===== Step 2: progoo-clean (光谱清洗) =====
python ..\progoo-clean\clean_spectra.py
if %errorlevel% neq 0 (
    echo Step 2 失败，退出。
    pause
    exit /b %errorlevel%
)

echo.
echo ===== 全部完成！ =====
echo 提取结果: *_extracted.xlsx
echo 清洗结果: *_cleaned.xlsx
pause
