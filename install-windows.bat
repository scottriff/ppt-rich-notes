@echo off
REM Double-click this file to install the Rich Notes PowerPoint add-in.
REM Wraps install-windows.ps1 with -ExecutionPolicy Bypass so users
REM don't need to change their PowerShell policy.

cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "install-windows.ps1"
