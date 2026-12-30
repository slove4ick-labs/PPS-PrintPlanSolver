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
echo Unsigned GitHub update assets prepared in release-assets.
echo After the Release workflow creates a draft, download its update ZIP and manifest.
echo Sign the manifest offline with tools\sign_update.py, upload update-manifest.json.sig,
echo then verify all three update assets with tools\verify_update.py before publishing.
pause
exit /b 0
