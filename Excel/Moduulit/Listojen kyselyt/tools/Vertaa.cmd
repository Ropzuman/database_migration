@echo off
setlocal
where py >nul 2>nul
if errorlevel 1 (
  python "%~dp0compare.py" %*
) else (
  py -3 "%~dp0compare.py" %*
)
set "rc=%errorlevel%"
if not "%rc%"=="0" pause
exit /b %rc%
