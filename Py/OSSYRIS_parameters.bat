@echo off
rem Opens the OSSYRIS parameters questionnaire in the default browser (local only).
rem Usage: OSSYRIS_parameters.bat [KTB folder of the project]   (default: last project opened)
rem Starts the hidden server if needed; "Close questionnaire" in the app stops it.
if "%~1"=="" (
  powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0OSSYRIS_parameters_server.ps1"
) else (
  powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0OSSYRIS_parameters_server.ps1" -Project "%~1"
)
if errorlevel 1 (pause & exit /b 1)
start "" http://localhost:8501
