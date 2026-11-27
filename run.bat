@echo off
rem GAP Analysis monthly report.
rem Use: drag the raw report (RepairedAlreadyReport*.xls) onto this file,
rem      or double-click it to use the newest RepairedAlreadyReport*.xls in this folder.
setlocal
cd /d "%~dp0"

set "REPORT=%~1"
if "%REPORT%"=="" (
  for /f "delims=" %%F in ('dir /b /o-d "RepairedAlreadyReport*.xls" 2^>nul') do if not defined REPORT set "REPORT=%%~fF"
)
if "%REPORT%"=="" (
  echo No report found. Put a RepairedAlreadyReport*.xls file in this folder, or drag one onto run.bat.
  pause
  exit /b 1
)
echo Report: %REPORT%

set "PY=python"
where py >nul 2>nul && set "PY=py -3"

if not exist output mkdir output
if exist "output\work\xlsx_path.txt" del "output\work\xlsx_path.txt"

echo Step 1 of 2: calculating columns...
%PY% gap_process.py "%REPORT%" output\work output
if errorlevel 1 (
  echo.
  echo Step 1 failed. See the message above.
  pause
  exit /b 1
)

set /p OUT=<"output\work\xlsx_path.txt"
echo Step 2 of 2: building the Excel report (this takes a minute)...
powershell -NoProfile -ExecutionPolicy Bypass -File gap_build_xlsx.ps1 output\work "%OUT%"
if errorlevel 1 (
  echo.
  echo Step 2 failed. See the message above.
  pause
  exit /b 1
)

echo.
echo Done: %OUT%
pause
