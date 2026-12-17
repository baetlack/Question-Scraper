@echo off
setlocal EnableExtensions
cd /d "%~dp0"
set "PYTHONUTF8=1"
set "QS_OFFLINE=0"
where py >nul 2>nul
if errorlevel 1 goto use_python
py -3.11 -c "import sys" >nul 2>nul
if errorlevel 1 goto use_py3
py -3.11 setup_windows.py download
goto result
:use_py3
py -3 setup_windows.py download
goto result
:use_python
where python >nul 2>nul
if errorlevel 1 goto no_python
python setup_windows.py download
goto result
:no_python
echo [ERROR] Python not found. Install Python 3.11 x64 from python.org.
pause
exit /b 1
:result
set "RESULT=%ERRORLEVEL%"
if "%RESULT%"=="0" echo [OK] Completed successfully.
if not "%RESULT%"=="0" echo [ERROR] Operation failed. See details above.
pause
exit /b %RESULT%
