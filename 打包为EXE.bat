@echo off
cd /d "%~dp0"

set "PY_314=%LocalAppData%\Programs\Python\Python314\python.exe"

if exist "%PY_314%" (
    "%PY_314%" "%~dp0build_exe.py"
) else (
    python "%~dp0build_exe.py"
)

pause
