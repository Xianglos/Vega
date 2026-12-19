@echo off
setlocal
set "ROOT=%~dp0.."
set "PY=%ROOT%\.venv\Scripts\python.exe"
if not exist "%PY%" (
    echo Python virtual environment was not found: %PY%
    exit /b 1
)
"%PY%" "%ROOT%\scripts\python\build_addin.py" %*
exit /b %ERRORLEVEL%
