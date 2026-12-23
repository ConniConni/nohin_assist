@echo off
rem Recreate the management sheet (collect --new). The current sheet is backed up to _backup
rem Usage: drag and drop delivery.toml onto this file, or run without args (uses delivery.toml in the tool folder)
setlocal
set PYTHONUTF8=1
cd /d "%~dp0.."
rem Prefer the py launcher (python on PATH may be the Microsoft Store stub)
where py >nul 2>&1 && (set "PY=py -3") || (set "PY=python")
if "%~1"=="" (set "DELIV=delivery.toml") else (set "DELIV=%~f1")
echo The management sheet will be recreated. The current sheet will be backed up to _backup.
echo Statuses and other manual entries in the sheet will NOT be carried over.
echo To only add new files, use collect.bat instead.
set "ANS="
set /p ANS="Continue? (y/N): "
if /i not "%ANS%"=="y" (
  echo Cancelled. Nothing was changed.
  echo.
  pause
  exit /b 0
)
%PY% -m nohin collect -d "%DELIV%" --new
echo.
pause
