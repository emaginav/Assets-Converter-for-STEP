@echo off
REM ===========================================================================
REM Makes the user manual (Dutch and English PDF) for the current version.
REM Reuses the build environment of build_exe.bat and adds reportlab to it.
REM
REM The PDFs land in this manual folder. Copy them to the users' folder in
REM Teams (Handleiding_Collect_Assets) yourself, after reading them through.
REM ===========================================================================
cd /d "%~dp0"

set VENV=%LOCALAPPDATA%\ImageConverterSTEP-build\.venv

if not exist "%VENV%\Scripts\python.exe" py -m venv "%VENV%"
"%VENV%\Scripts\python.exe" -m pip install --quiet reportlab
if errorlevel 1 goto failed

"%VENV%\Scripts\python.exe" make_manual.py
if errorlevel 1 goto failed
pause
exit /b 0

:failed
echo.
echo FAILED - see the messages above.
pause
exit /b 1
