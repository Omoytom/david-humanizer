@echo off
REM One-time setup on Windows: virtual environment, dependencies and .env file.
cd /d "%~dp0"

python -m venv .venv
call .venv\Scripts\activate.bat
python -m pip install --upgrade pip >nul
pip install -r requirements.txt
if not exist samples mkdir samples
if not exist drafts mkdir drafts
if not exist output mkdir output

if not exist .env (
  copy .env.example .env >nul
  echo Created .env. Open it and paste in your ANTHROPIC_API_KEY.
)

echo.
echo Done. Next steps:
echo   1. Paste your API key into .env  (open it with Notepad)
echo   2. Put your own writing in the samples folder  (.docx, .pdf, .txt, .md)
echo   3. Put documents to humanize in the drafts folder
echo   4. Double-click run.bat and follow the menu
echo.
pause
