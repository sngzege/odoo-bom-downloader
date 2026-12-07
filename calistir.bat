@echo off
cd /d "%~dp0"
python -m pip install -q openpyxl pillow keyring >nul 2>&1
start "" pythonw bom_indirici.py
