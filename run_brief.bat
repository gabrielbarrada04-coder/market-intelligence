@echo off
cd /d "%~dp0"
echo Running Daily Market ^& Macro Intelligence...
echo.
python market_brief.py
echo.
if exist "output\Morning_Brief.html" (
    echo Opening Morning Brief in your browser...
    start "" "output\Morning_Brief.html"
)
pause
