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
echo [INFO] Reference orders (deterministic mode). Report: tests\benchmarks\last_benchmark_report.txt
"%VENV_PY%" tools\benchmark.py %*
set "RC=%errorlevel%"
if not "%RC%"=="0" echo [ERROR] Result is worse than the baseline - see the report.
pause
exit /b %RC%
