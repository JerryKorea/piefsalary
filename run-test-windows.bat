@echo off
setlocal
cd /d "%~dp0"
chcp 65001 >nul
where py >nul 2>nul
if errorlevel 1 (
  echo Python launcher was not found. Install Python 3.10 or newer from python.org.
  goto failed
)
if not exist ".venv\Scripts\python.exe" (
  echo Creating the local test environment...
  py -3 -m venv .venv
  if errorlevel 1 goto failed
)
if exist "payroll-policy.json" if not exist "%LOCALAPPDATA%\PIEFSalary\policy.json" (
  if not exist "%LOCALAPPDATA%\PIEFSalary" mkdir "%LOCALAPPDATA%\PIEFSalary"
  copy /y "payroll-policy.json" "%LOCALAPPDATA%\PIEFSalary\policy.json" >nul
  if errorlevel 1 goto failed
)
".venv\Scripts\python.exe" -c "import openpyxl, fitz, fontTools, lxml, cryptography" >nul 2>nul
if errorlevel 1 (
  echo Installing dependencies. Internet is needed for this step...
  ".venv\Scripts\python.exe" -m pip install -r requirements.txt
  if errorlevel 1 goto failed
)
echo Starting the development preview...
".venv\Scripts\python.exe" -m piefsalary
if errorlevel 1 goto failed
exit /b 0
:failed
echo.
echo Could not start. Please copy the error above when reporting the issue.
pause
exit /b 1
