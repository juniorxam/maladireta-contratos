@echo off
setlocal
cd /d "%~dp0"
py -3 -c "import streamlit, openpyxl, lxml.etree, reportlab" >nul 2>&1
if errorlevel 1 (
    py -3 -m pip install -r requirements.txt
    if errorlevel 1 (
        pause
        exit /b 1
    )
)
py -3 -m streamlit run app.py
if errorlevel 1 pause
