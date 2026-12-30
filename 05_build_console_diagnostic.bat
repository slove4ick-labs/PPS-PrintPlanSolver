@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
call tools\resolve_venv.bat
if errorlevel 1 (
  echo [ERROR] venv not found. Run 01_install_dependencies.bat first.
  goto fail
)
"%VENV_PY%" -m pip install -r requirements-build.txt
if errorlevel 1 goto fail
"%VENV_PY%" tools\check_env.py --build
if errorlevel 1 goto fail
"%VENV_PY%" tools\build_exe.py --debug
if errorlevel 1 goto fail
echo [OK] dist\PrintPlanSolver_DEBUG\PrintPlanSolver_DEBUG.exe - copy the whole folder.
pause
exit /b 0
:fail
echo [ERROR] Build failed - see messages above.
pause
exit /b 1
