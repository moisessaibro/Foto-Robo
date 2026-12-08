@echo off
setlocal
cd /d "%~dp0"
where py >nul 2>nul
if not errorlevel 1 (
  py -3 -m venv .venv
) else (
  python -m venv .venv
)
if errorlevel 1 goto erro
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 goto erro
".venv\Scripts\python.exe" -m playwright install chromium
if errorlevel 1 goto erro
".venv\Scripts\python.exe" robo.py
if errorlevel 1 goto erro
exit /b 0
:erro
echo.
echo Falha. Instale Python 3.10 ou superior e verifique a internet.
pause
exit /b 1
