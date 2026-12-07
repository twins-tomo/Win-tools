@echo off
chcp 65001 >nul
setlocal
rem ============================================================
rem  Obsidian Portable launcher
rem  Redirects APPDATA / LOCALAPPDATA into the Data folder next
rem  to this file, then starts App\Obsidian.exe.
rem  Extra arguments are passed through to Obsidian.
rem ============================================================
cd /d "%~dp0"
if not exist "%~dp0App\Obsidian.exe" (
    echo App\Obsidian.exe not found.
    echo Run Update-ObsidianPortable.bat first to create it.
    pause
    exit /b 1
)
set "APPDATA=%~dp0Data\Roaming"
set "LOCALAPPDATA=%~dp0Data\Local"
if not exist "%APPDATA%" mkdir "%APPDATA%"
if not exist "%LOCALAPPDATA%" mkdir "%LOCALAPPDATA%"
start "" "%~dp0App\Obsidian.exe" %*
endlocal
