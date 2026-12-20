@echo off
rem Title Database launcher.
rem Builds TitleDatabase.exe from TitleDatabase.cs on first run and after
rem a version change, using the C# compiler that ships with Windows.
rem No downloads and no PowerShell. Data stays in title-database.sqlite3.
setlocal
cd /d "%~dp0"

set "VERSION="
if exist "VERSION" set /p VERSION=<VERSION
set "BUILT="
if exist ".built-version" set /p BUILT=<.built-version

if exist "TitleDatabase.exe" if "%VERSION%"=="%BUILT%" goto launch

echo Building TitleDatabase.exe (first run or update)...
set "CSC="
set "PLATFORM="
if exist "%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe" (
  set "CSC=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
  set "PLATFORM=x64"
)
if not defined CSC if exist "%WINDIR%\Microsoft.NET\Framework\v4.0.30319\csc.exe" (
  set "CSC=%WINDIR%\Microsoft.NET\Framework\v4.0.30319\csc.exe"
  set "PLATFORM=x86"
)
if not defined CSC (
  echo The Windows C# compiler csc.exe was not found.
  echo This tool needs Windows 10 or later with .NET Framework 4.x.
  pause
  exit /b 1
)

"%CSC%" /nologo /target:winexe /platform:%PLATFORM% /out:"TitleDatabase.exe" /win32manifest:"TitleDatabase.manifest" /reference:System.dll /reference:System.Drawing.dll /reference:System.Windows.Forms.dll "TitleDatabase.cs" > "compile.log" 2>&1
if errorlevel 1 (
  echo Build failed. Details are in compile.log:
  type "compile.log"
  echo.
  echo If TitleDatabase is already running, close it and try again.
  pause
  exit /b 1
)
> ".built-version" echo %VERSION%
echo Build finished.

:launch
start "" "TitleDatabase.exe" %*
exit /b 0
