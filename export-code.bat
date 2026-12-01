@echo off
rem export-code.bat (beside the docm) - double-click: exports the VBA modules of the open docm to src and runs the casing normalizer (RT-159).
rem Word starts no program; see export-code.vbs.
cscript //nologo "%~dp0tools\word-com\export-code.vbs" %*
echo.
pause
