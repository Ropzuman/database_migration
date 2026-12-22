@echo off
setlocal
where py >nul 2>nul
if errorlevel 1 (
  python "%~dp0baseline.py"
) else (
  py -3 "%~dp0baseline.py"
)
if errorlevel 1 pause
