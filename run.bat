@echo off
REM Double-click to open the guided menu, or drag a document onto this file to humanize it.
cd /d "%~dp0"
if exist .venv\Scripts\activate.bat call .venv\Scripts\activate.bat
python humanizer.py %*
echo.
pause
