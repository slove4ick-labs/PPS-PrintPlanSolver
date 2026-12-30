@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
call tools\resolve_venv.bat create
if errorlevel 1 goto fail
echo [INFO] venv: %VENV_DIR%
if exist "%VENV_DIR%\app_environment.json" (
  findstr /c:"PrintPlanSolver" "%VENV_DIR%\app_environment.json" >nul || (
    echo [ERROR] %VENV_DIR% belongs to another application. Example: set VENV_DIR=D:\setup\program\PrintPlanSolver\venv
    goto fail
  )
)
"%VENV_PY%" -m pip install --upgrade pip
if errorlevel 1 goto fail
"%VENV_PY%" -m pip install -r requirements.txt
if errorlevel 1 goto fail
"%VENV_PY%" -m pip check
if errorlevel 1 goto fail
"%VENV_PY%" tools\check_env.py --write-env
if errorlevel 1 goto fail
> venv_path.txt echo %VENV_DIR%
echo [OK] Dependencies installed. Next: 06_run_tests.bat, 02_run.bat
pause
exit /b 0
:fail
echo [ERROR] Installation failed - see messages above.
pause
exit /b 1
