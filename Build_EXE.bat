@echo off
cd /d "%~dp0"
echo Installing dependencies...
py -m pip install -r requirements.txt
if errorlevel 1 python -m pip install -r requirements.txt
echo Building standalone EXE...
py -m PyInstaller --noconfirm --onefile --windowed --name AutoCombo AutoCombo.py
if errorlevel 1 python -m PyInstaller --noconfirm --onefile --windowed --name AutoCombo AutoCombo.py
echo.
if exist "dist\AutoCombo.exe" (
  echo EXE ready: dist\AutoCombo.exe
) else (
  echo Build failed. See the messages above.
)
pause
