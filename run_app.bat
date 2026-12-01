@echo off
cd /d "%~dp0"
py -3 -m streamlit run streamlit_app.py
if errorlevel 1 pause
