@echo off
setlocal
where py >nul 2>nul
if errorlevel 1 (
  python "%~dp0tarkista.py"
) else (
  py -3 "%~dp0tarkista.py"
)
if errorlevel 1 pause
