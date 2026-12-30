@echo off
setlocal
chcp 65001 >nul
cd /d "%~dp0"
call tools\resolve_venv.bat
if errorlevel 1 (
  echo [ERROR] venv not found. Run 01_install_dependencies.bat first.
  exit /b 1
)
"%VENV_PY%" tools\publish_update.py --github-release-assets-dir release-assets
if errorlevel 1 (
  echo.
  echo [ERROR] GitHub update assets were not prepared. Check settings.json and dist\PrintPlanSolver.
  exit /b 1
)
echo GitHub update assets prepared in release-assets. Publish them through the Release workflow.
pause
exit /b 0
