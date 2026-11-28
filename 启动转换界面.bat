@echo off
setlocal
pushd "%~dp0"
if errorlevel 1 (
    >&2 echo ERROR: Could not open the launcher directory.
    pause
    exit /b 1
)

set "RC=1"
if not exist "%~dp0eplan_converter_gui.py" (
    >&2 echo ERROR: eplan_converter_gui.py was not found next to this launcher.
    goto failed
)

set "PYTHON_EXE=%LocalAppData%\Programs\Python\Python314\python.exe"
if not exist "%PYTHON_EXE%" (
    where /q $PATH:python.exe
    if errorlevel 1 (
        >&2 echo ERROR: python.exe was not found. Install Python or add it to PATH.
        goto failed
    )
    for %%I in (python.exe) do set "PYTHON_EXE=%%~$PATH:I"
)

"%PYTHON_EXE%" "%~dp0eplan_converter_gui.py" %*
set "RC=%ERRORLEVEL%"
if "%RC%"=="0" goto done
>&2 echo ERROR: Python exited with code %RC%.

:failed
pause

:done
popd
exit /b %RC%
