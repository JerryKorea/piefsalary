@echo off
setlocal
cd /d "%~dp0"
python -m venv .venv
if errorlevel 1 goto failed
call .venv\Scripts\activate.bat
python -c "import os,json; from pathlib import Path; Path('piefsalary/data/build.json').write_text(json.dumps({'run_number':int(os.environ.get('GITHUB_RUN_NUMBER','0')),'sha':os.environ.get('GITHUB_SHA','')}),encoding='utf-8')"
if errorlevel 1 goto failed
python -m pip install -r requirements-build.txt
if errorlevel 1 goto failed
python -m unittest discover -s tests -q
if errorlevel 1 goto failed
python -m PyInstaller --noconfirm --clean --windowed --name PIEFSalary --collect-all openpyxl --collect-all fontTools --collect-all pymupdf --add-data "piefsalary\data;piefsalary\data" launch.py
if errorlevel 1 goto failed
set "PIEF_ISCC="
where ISCC.exe >nul 2>nul
if not errorlevel 1 set "PIEF_ISCC=ISCC.exe"
if exist "%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe" set "PIEF_ISCC=%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe"
if exist "%ProgramFiles%\Inno Setup 6\ISCC.exe" set "PIEF_ISCC=%ProgramFiles%\Inno Setup 6\ISCC.exe"
if not defined PIEF_ISCC (
  echo Inno Setup 6 was not found. Install it to build the installer.
  goto failed
)
"%PIEF_ISCC%" installer.iss
if errorlevel 1 goto failed
echo Installer built: installer-output\PIEFSalary-Setup.exe
echo This build still requires Windows and payroll validation before production use.
exit /b 0
:failed
echo Build failed.
exit /b 1
