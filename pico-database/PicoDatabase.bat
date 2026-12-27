@echo off
rem pico Database launcher.
rem Builds PicoDatabase.exe from PicoDatabase.cs on first run and after
rem a version change, using the C# compiler that ships with Windows.
rem No downloads and no PowerShell. Data stays in title-database.sqlite3.
setlocal
cd /d "%~dp0"

set "VERSION="
if exist "VERSION" set /p VERSION=<VERSION
set "BUILT="
if exist ".built-version" set /p BUILT=<.built-version

if exist "PicoDatabase.exe" if "%VERSION%"=="%BUILT%" goto launch

echo Building PicoDatabase.exe (first run or update)...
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

if not exist "PicoDatabase.ico" if exist "PicoDatabase.ico.b64" certutil -decode "PicoDatabase.ico.b64" "PicoDatabase.ico" >nul 2>&1
set "ICONFLAG="
if exist "PicoDatabase.ico" set "ICONFLAG=/win32icon:PicoDatabase.ico"
"%CSC%" /nologo /target:winexe /platform:%PLATFORM% /out:"PicoDatabase.exe" /win32manifest:"PicoDatabase.manifest" %ICONFLAG% /reference:System.dll /reference:System.Drawing.dll /reference:System.Windows.Forms.dll "PicoDatabase.cs" > "compile.log" 2>&1
if errorlevel 1 (
  echo Build failed. Details are in compile.log:
  type "compile.log"
  echo.
  echo If PicoDatabase is already running, close it and try again.
  pause
  exit /b 1
)
> ".built-version" echo %VERSION%
echo Build finished.

:launch
start "" "PicoDatabase.exe" %*
exit /b 0
