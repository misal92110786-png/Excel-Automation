@echo off
cd /d "%~dp0"
python -m streamlit run app.py --theme.base light --theme.primaryColor "#1E6B47" --theme.backgroundColor "#F6F7F9" --theme.secondaryBackgroundColor "#FFFFFF" --theme.textColor "#1F2933"
pause