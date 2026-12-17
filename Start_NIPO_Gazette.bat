@echo off
setlocal
cd /d "%~dp0"
title NIPO Gazette Translator V1.1.1
where py >nul 2>nul
if not errorlevel 1 (
  py -3 "%~dp0converter.py"
  goto done
)
where python >nul 2>nul
if not errorlevel 1 (
  python "%~dp0converter.py"
  goto done
)
echo Python 3 is required. Install Python 3 from python.org, enable Add Python to PATH, and run this launcher again.
:done
if errorlevel 1 (
  echo.
  echo The local workspace stopped or could not start. Review the message above.
)
pause
