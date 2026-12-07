@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo === BOM Indirici .exe derleniyor ===
python --version || (echo Python bulunamadi. python.org'dan kur, kurarken "Add to PATH" isaretle. & pause & exit /b 1)
python -m pip install --upgrade openpyxl keyring pyinstaller || (pause & exit /b 1)
python -m PyInstaller --noconfirm --clean --onefile --windowed --name "BOM_Indirici" --collect-submodules keyring bom_indirici.py || (pause & exit /b 1)
echo.
echo Hazir:  %~dp0dist\BOM_Indirici.exe
echo Bu tek dosyayi planlama ekibine verebilirsin, Python kurulumu gerekmez.
pause
