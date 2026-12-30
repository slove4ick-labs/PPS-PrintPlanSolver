@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
call tools\resolve_venv.bat
if errorlevel 1 (
  echo [ERROR] venv not found. Run 01_install_dependencies.bat first.
  pause
  exit /b 1
)
for %%F in (src\main_gui.py run.py main.py app.py gui.py) do if exist "%%F" (
  "%VENV_PY%" "%%F"
  if errorlevel 1 (
    echo [ERROR] Program ended with an error. See logs\gui_startup_error.log
    pause
    exit /b 1
  )
  exit /b 0
)
echo [ERROR] Entry point not found.
pause
exit /b 1
