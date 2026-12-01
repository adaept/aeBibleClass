@echo off
rem normalize_vba.bat (beside the docm, moved from py/ 2026-12-01): the casing normalizer on src; export-code.bat runs it after the export.
echo.
echo ========================================
echo  VBA Casing Normalizer
echo ========================================

wsl python3 /mnt/c/adaept/aeBibleClass/py/normalize_vba.py /mnt/c/adaept/aeBibleClass/src

if %ERRORLEVEL% NEQ 0 (
    echo ERROR: Normalization failed.
    pause
    exit /b 1
)

echo.
echo Normalization complete. Safe to commit.
echo.
pause