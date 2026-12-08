@echo off
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  call INSTALAR_E_ABRIR.bat
  exit /b
)
".venv\Scripts\python.exe" robo.py
if errorlevel 1 pause
