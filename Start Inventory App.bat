@echo off
setlocal
cd /d "%~dp0"
set "PY=python"
where python >nul 2>nul || set "PY=py"
if exist ".venv\Scripts\python.exe" set "PY=.venv\Scripts\python.exe"
"%PY%" -c "import streamlit, pandas, openpyxl" >nul 2>nul
if errorlevel 1 (
  echo Required packages are missing. See README.md, "First-time setup".
  pause
  exit /b 1
)
"%PY%" app.py --urls
set "INVENTORY_URLS_SHOWN=1"
"%PY%" -m streamlit run app.py --server.address 0.0.0.0 --server.port 8501 --theme.base light --browser.gatherUsageStats false
if errorlevel 1 pause
