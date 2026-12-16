@echo off
cd /d "%~dp0"
call .\.venv\Scripts\activate.bat
streamlit run src\app_streamlit.py
pause