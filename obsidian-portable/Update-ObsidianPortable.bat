@echo off
chcp 65001 >nul
setlocal
rem ============================================================
rem  Obsidian Portable updater - double-click launcher
rem  Creates or updates the portable Obsidian in this folder.
rem  Extra arguments are passed through to the PowerShell script,
rem  e.g. Update-ObsidianPortable.bat -CloseObsidian -Launch
rem ============================================================
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Update-ObsidianPortable.ps1" %*
echo.
pause
endlocal
