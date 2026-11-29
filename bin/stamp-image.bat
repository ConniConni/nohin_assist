@echo off
rem Make a seal image (PNG) from config.toml [stamp] and [stamp_image]. Does not touch any Excel file
rem Usage: run without args (today's date, name = [stamp] handler, dept = [stamp] department)
setlocal
set PYTHONUTF8=1
cd /d "%~dp0.."
rem Prefer the py launcher (python on PATH may be the Microsoft Store stub)
where py >nul 2>&1 && (set "PY=py -3") || (set "PY=python")
%PY% -m nohin stamp-image
echo.
pause
