@echo off
chcp 65001 >nul
cd /d "%~dp0"
python --version || (echo Python bulunamadi. & pause & exit /b 1)
python -m pip install --upgrade openpyxl pillow keyring pyinstaller || (pause & exit /b 1)
for /f %%v in ('python -c "import odoo_bom_export as m; print(m.__version__)"') do set APPVER=%%v
python -m PyInstaller --noconfirm --clean --onedir --windowed --name "BOM_Indirici" ^
  --add-data "kurallar.json;." --collect-submodules keyring bom_indirici.py || (pause & exit /b 1)
set ISCC="%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe"
if exist %ISCC% (
  %ISCC% /DAppVersion=%APPVER% installer\BOM_Indirici.iss || (pause & exit /b 1)
  echo dist\BOM_Indirici_Setup_%APPVER%.exe
) else (
  echo Inno Setup 6 bulunamadi; yalnizca dist\BOM_Indirici\ olusturuldu.
)
pause
