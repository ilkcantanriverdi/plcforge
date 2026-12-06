@echo off
cd /d "%~dp0"
if not exist "PLCForge.exe" (
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0DERLE.ps1"
  if errorlevel 1 (
    pause
    exit /b 1
  )
)
start "" "%~dp0PLCForge.exe"
