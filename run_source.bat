@echo off
chcp 65001 >nul
cd /d "%~dp0"

call conda activate excel_exporter
python -m pip install -r requirements.txt
python app.py
