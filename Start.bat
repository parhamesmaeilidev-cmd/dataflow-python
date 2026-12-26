@echo off
setlocal
cd /d "%~dp0"
if exist .venv\Scripts\python.exe goto ready
py -3.12 -m venv .venv || python -m venv .venv || goto fail
:ready
.venv\Scripts\python.exe -c "import openpyxl" 2>nul || .venv\Scripts\python.exe -m pip install -r requirements.txt || goto fail
.venv\Scripts\python.exe app.py || goto fail
exit /b 0
:fail
echo Check Python 3.12, Tk and internet access for first installation.
pause
