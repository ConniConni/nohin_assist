@echo off
rem Delete the backups (_backup) after the delivery is complete. Deleted files cannot be recovered
rem Usage: drag and drop delivery.toml onto this file, or run without args (uses delivery.toml in the tool folder)
setlocal
set PYTHONUTF8=1
cd /d "%~dp0.."
rem Prefer the py launcher (python on PATH may be the Microsoft Store stub)
where py >nul 2>&1 && (set "PY=py -3") || (set "PY=python")
if "%~1"=="" (set "DELIV=delivery.toml") else (set "DELIV=%~f1")
%PY% -m nohin cleanup -d "%DELIV%" --mode list
if errorlevel 1 (
  echo.
  echo Nothing was deleted.
  echo.
  pause
  exit /b 1
)
echo.
echo The backups listed above will be deleted permanently. This cannot be undone.
set "ANS="
set /p ANS="Continue? (y/N): "
if /i not "%ANS%"=="y" (
  echo Cancelled. Nothing was changed.
  echo.
  pause
  exit /b 0
)
%PY% -m nohin cleanup -d "%DELIV%" --mode delete
echo.
pause
