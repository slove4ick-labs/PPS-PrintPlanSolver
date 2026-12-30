@echo off
rem Shared venv resolver for install / run / build. Sets VENV_DIR and VENV_PY. Exit code 1 = not found.
rem v3.0.12: a venv of ANOTHER application (app_environment.json without PrintPlanSolver) is never used or modified.
rem Search: VENV_DIR (explicit) -> venv_path.txt -> D:\setup\program\venv (only if it is ours)
rem         -> D:\setup\program\PrintPlanSolver\venv -> %USERPROFILE%\PrintPlanSolver\venv -> Store LocalCache.
rem Create (install only): explicit VENV_DIR, else the first FREE folder of
rem         D:\setup\program\venv -> D:\setup\program\PrintPlanSolver\venv -> %USERPROFILE%\PrintPlanSolver\venv.
set "RV_CREATE=%~1"
set "VENV_PY="
set "RV_FOREIGN="
if not defined VENV_DIR goto rv_list
call :try "%VENV_DIR%"
if not errorlevel 1 goto found
if defined RV_FOREIGN goto rv_explicit_foreign
if /i not "%RV_CREATE%"=="create" goto rv_explicit_missing
call :findpy
if errorlevel 1 exit /b 1
call :make "%VENV_DIR%"
if not errorlevel 1 goto found
:rv_explicit_missing
echo [ERROR] VENV_DIR=%VENV_DIR% - no working Python 3.10+ venv there.
exit /b 1
:rv_explicit_foreign
echo [ERROR] VENV_DIR=%VENV_DIR% belongs to another application. Choose another folder.
exit /b 1
:rv_list
if exist "venv_path.txt" (
  for /f "usebackq delims=" %%L in ("venv_path.txt") do if not "%%L"=="" call :try "%%L" && goto found
)
call :try "D:\setup\program\venv" strict && goto found
call :try "D:\setup\program\PrintPlanSolver\venv" && goto found
call :try "%USERPROFILE%\PrintPlanSolver\venv" && goto found
for /d %%D in ("%LOCALAPPDATA%\Packages\PythonSoftwareFoundation.Python.*") do (
  call :try "%%D\LocalCache\Local\PrintPlanSolver\venv" && goto found
)
if /i not "%RV_CREATE%"=="create" exit /b 1
call :findpy
if errorlevel 1 exit /b 1
call :make "D:\setup\program\venv" && goto found
call :make "D:\setup\program\PrintPlanSolver\venv" && goto found
call :make "%USERPROFILE%\PrintPlanSolver\venv" && goto found
echo [ERROR] Could not create a virtual environment.
exit /b 1
:found
exit /b 0

:try
rem %1 = folder, %2 = strict (a venv without app_environment.json is treated as unknown and skipped)
set "RV_FOREIGN="
set "CAND=%~1"
if "%CAND%"=="" exit /b 1
if not exist "%CAND%\Scripts\python.exe" exit /b 1
if not exist "%CAND%\app_environment.json" goto try_nomark
findstr /c:"PrintPlanSolver" "%CAND%\app_environment.json" >nul 2>&1
if errorlevel 1 goto try_foreign
goto try_python
:try_nomark
if /i "%~2"=="strict" goto try_unknown
:try_python
"%CAND%\Scripts\python.exe" -c "import sys; sys.exit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>&1
if errorlevel 1 exit /b 1
set "VENV_DIR=%CAND%"
set "VENV_PY=%CAND%\Scripts\python.exe"
exit /b 0
:try_foreign
set "RV_FOREIGN=1"
echo [INFO] Skipped, venv of another application: %CAND%
exit /b 1
:try_unknown
echo [INFO] Skipped, venv not created by this program: %CAND%
exit /b 1

:make
rem Creates a venv only in a folder WITHOUT an existing Python; an existing venv is never modified.
set "MK=%~1"
if exist "%MK%\Scripts\python.exe" exit /b 1
echo [INFO] Creating venv: %MK%
%PYLAUNCH% -m venv "%MK%" >nul 2>&1
if not exist "%MK%\Scripts\python.exe" exit /b 1
> "%MK%\app_environment.json" echo {"app_id": "PrintPlanSolver", "stage": "created"}
call :try "%MK%"
exit /b

:findpy
set "PYLAUNCH="
py -3 -c "import sys; sys.exit(0 if sys.version_info >= (3, 10) and sys.maxsize > 2**32 else 1)" >nul 2>&1 && set "PYLAUNCH=py -3"
if not defined PYLAUNCH python -c "import sys; sys.exit(0 if sys.version_info >= (3, 10) and sys.maxsize > 2**32 else 1)" >nul 2>&1 && set "PYLAUNCH=python"
if not defined PYLAUNCH (
  echo [ERROR] 64-bit Python 3.10+ not found.
  exit /b 1
)
exit /b 0
