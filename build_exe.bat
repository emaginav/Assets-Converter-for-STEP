@echo off
REM ===========================================================================
REM Builds Assets_Converter_for_STEP_v<version>.exe: one file, double-click, no
REM Python needed on the machine that runs it. The version comes from
REM version.py, so every version gets its own exe and an older one in dist\
REM is never overwritten. Building the same version again does replace it.
REM
REM Run this on a Windows PC that already has Python set up. Needs internet
REM only for this build step.
REM ===========================================================================
cd /d "%~dp0"

REM The build environment and PyInstaller's work folder live OUTSIDE this
REM folder, in the local profile. This folder is on OneDrive, and a virtual
REM environment is thousands of files that OneDrive would sync for nothing.
REM Only the finished exe lands here, in dist\.
set BUILDROOT=%LOCALAPPDATA%\ImageConverterSTEP-build
set VENV=%BUILDROOT%\.venv

REM A virtual environment of its own, not the system Python: PyInstaller packs
REM whatever it can find, so a pandas or numpy that happens to be installed on
REM this PC would end up in the exe. Pillow 11.3+ reads AVIF by itself;
REM HEIC (iPhone photos) needs pillow-heif.
echo Setting up the build environment (one-time, reused afterwards)...
if not exist "%VENV%\Scripts\python.exe" py -m venv "%VENV%"
"%VENV%\Scripts\python.exe" -m pip install --quiet --upgrade pip
"%VENV%\Scripts\python.exe" -m pip install --quiet pyinstaller "pillow>=11.3" pillow-heif openpyxl
if errorlevel 1 goto failed

REM The same name the spec gives the exe. "call" in front, because for /f
REM cannot run a command that starts with a quoted path.
for /f "delims=" %%v in ('call "%VENV%\Scripts\python.exe" -c "from version import APP_VERSION; print(APP_VERSION)"') do set APP_VERSION=%%v
if "%APP_VERSION%"=="" goto failed
set EXE=dist\Assets_Converter_for_STEP_v%APP_VERSION%.exe

echo.
echo Building %EXE% ...
"%VENV%\Scripts\python.exe" -m PyInstaller --clean --noconfirm ^
    --workpath "%BUILDROOT%\work" --distpath dist Assets_Converter_for_STEP.spec
if errorlevel 1 goto failed

echo.
echo Checking the build (converts one image of every format)...
start "" /wait %EXE% --self-test "%BUILDROOT%\self_test_result.txt"
set SELFTEST=%errorlevel%
type "%BUILDROOT%\self_test_result.txt"
echo.
if not "%SELFTEST%"=="0" goto failed

REM The copy colleagues get, without a version number in its name: the
REM manual can name it, and a new version simply replaces it. The window
REM shows the version.
set SHARED=dist\Assets_Converter_for_STEP.exe
copy /y %EXE% %SHARED% >nul
if errorlevel 1 goto failed

echo ============================================================
echo Build complete!
echo.
echo Your app is at:  %SHARED%   (and %EXE%)
echo.
echo That one file is all a colleague needs. Copy it anywhere: a desktop,
echo a shared Teams folder, OneDrive. Each person's last-used folder is
echo stored in their own Windows profile, not next to the exe.
echo ============================================================
pause
exit /b 0

:failed
echo.
echo BUILD FAILED - see the messages above.
pause
exit /b 1
