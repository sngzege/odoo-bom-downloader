@echo off
chcp 65001 >nul
cd /d "%~dp0"
python --version || (echo Python bulunamadi. & pause & exit /b 1)
python -m pip install --upgrade openpyxl pillow keyring pyinstaller || (pause & exit /b 1)
python -m PyInstaller --noconfirm --clean --onefile --windowed --name "BOM_Indirici" ^
  --add-data "kurallar.json;." --collect-submodules keyring bom_indirici.py || (pause & exit /b 1)
echo.
echo dist\BOM_Indirici.exe
pause
