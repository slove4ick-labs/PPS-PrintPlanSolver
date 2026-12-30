@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
if not exist "logs" mkdir "logs"
set "EXE="
if exist "PrintPlanSolver.exe" set "EXE=%CD%\PrintPlanSolver.exe"
if not defined EXE if exist "PrintPlanSolver_DEBUG.exe" set "EXE=%CD%\PrintPlanSolver_DEBUG.exe"
if not defined EXE if exist "dist\PrintPlanSolver\PrintPlanSolver.exe" set "EXE=%CD%\dist\PrintPlanSolver\PrintPlanSolver.exe"
if not defined EXE if exist "dist\PrintPlanSolver_DEBUG\PrintPlanSolver_DEBUG.exe" set "EXE=%CD%\dist\PrintPlanSolver_DEBUG\PrintPlanSolver_DEBUG.exe"
>>"logs\exe_startup_error.log" echo [%date% %time%] CWD=%CD% EXE=%EXE%
if not defined EXE goto noexe
echo [INFO] Starting %EXE%
start "" /wait "%EXE%"
set "RC=%errorlevel%"
>>"logs\exe_startup_error.log" echo ExitCode=%RC%
echo [INFO] Exit code: %RC%. Log: logs\exe_startup_error.log, logs\gui_startup_error.log
pause
exit /b %RC%
:noexe
>>"logs\exe_startup_error.log" echo [ERROR] EXE not found
echo [ERROR] EXE not found. Build it with 03_build_portable_exe.bat or 05_build_console_diagnostic.bat.
pause
exit /b 2
