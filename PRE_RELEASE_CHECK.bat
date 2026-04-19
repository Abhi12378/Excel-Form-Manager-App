@echo off
setlocal

if exist .venv\Scripts\python.exe (
  .venv\Scripts\python.exe preflight_check.py
) else (
  python preflight_check.py
)

set EXIT_CODE=%ERRORLEVEL%
if not "%EXIT_CODE%"=="0" (
  echo.
  echo Pre-release checks failed.
  exit /b %EXIT_CODE%
)

echo.
echo Pre-release checks passed.
exit /b 0
