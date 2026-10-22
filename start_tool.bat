@echo off
REM Starts the tool from the source code (for development). Colleagues use
REM dist\Assets_Converter_for_STEP.exe instead, which needs no Python.
cd /d "%~dp0"
py app.py
if errorlevel 1 pause
