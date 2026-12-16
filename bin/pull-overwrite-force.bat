@echo off
rem Take in files returned by the partner, INCLUDING rows whose original was changed after sending
rem and review records whose partner stamps look incomplete (e.g. stamped off the frame; check them by eye).
rem Originals are backed up to _backup, then overwritten (post-send changes to an original remain only in _backup)
rem Usage: drag and drop delivery.toml onto this file, or run without args (uses delivery.toml in the tool folder)
setlocal
set PYTHONUTF8=1
cd /d "%~dp0.."
rem Prefer the py launcher (python on PATH may be the Microsoft Store stub)
where py >nul 2>&1 && (set "PY=py -3") || (set "PY=python")
if "%~1"=="" (set "DELIV=delivery.toml") else (set "DELIV=%~f1")
echo Original files in the work folders will be backed up and overwritten.
echo Rows whose original was changed after sending are ALSO overwritten.
echo Review records with missing partner stamps are ALSO taken in (status stays pending).
echo Changes made to those originals after sending remain only in _backup.
set "ANS="
set /p ANS="Continue? (y/N): "
if /i not "%ANS%"=="y" (
  echo Cancelled. Nothing was changed.
  echo.
  pause
  exit /b 0
)
%PY% -m nohin pull -d "%DELIV%" --mode overwrite --allow-changed-src --allow-unstamped
echo.
pause
