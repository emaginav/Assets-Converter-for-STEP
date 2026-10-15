@echo off
REM ===========================================================================
REM Makes the user manual (Dutch and English PDF) for the current version.
REM Reuses the build environment of build_exe.bat and adds reportlab to it.
REM
REM The PDFs go straight to the shared manual folder in Teams when this PC
REM syncs it; otherwise to manual\output.
REM ===========================================================================
cd /d "%~dp0"

set VENV=%LOCALAPPDATA%\ImageConverterSTEP-build\.venv
set TARGET=%USERPROFILE%\LYRECO MANAGEMENT\BEN.OG.MKT.Teams2 - Documenten\General\7. COMMON\PRODUCT CONTENT\___TOOLS\Image Converter for STEP\Handleiding_Collect_Assets

if not exist "%VENV%\Scripts\python.exe" py -m venv "%VENV%"
"%VENV%\Scripts\python.exe" -m pip install --quiet reportlab
if errorlevel 1 goto failed

if exist "%TARGET%" (
    "%VENV%\Scripts\python.exe" make_manual.py "%TARGET%"
) else (
    "%VENV%\Scripts\python.exe" make_manual.py
)
if errorlevel 1 goto failed
pause
exit /b 0

:failed
echo.
echo FAILED - see the messages above.
pause
exit /b 1
