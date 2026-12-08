@echo off
rem Mail Case Manager launcher (local-only web UI on 127.0.0.1)
rem Uses the bundled Python in .\python ; downloads it on first run and
rem checks for a newer 3.13.x patch release at most once a day.
rem Starts windowless (pythonw) with a system tray icon; exit from the
rem tray icon menu or the web UI. Output goes to data\app.log.
cd /d "%~dp0"
if not exist "python\python.exe" echo First run: setting up the bundled Python ^(one-time download^)...
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Setup-MailCaseManager.ps1" -CheckUpdate
if exist "python\pythonw.exe" (
  start "" "python\pythonw.exe" mail_case_manager.py serve %*
  exit /b 0
)
if exist "python\python.exe" (
  "python\python.exe" mail_case_manager.py serve %*
  pause
  exit /b %errorlevel%
)
echo Bundled Python setup did not complete. Trying system Python...
pyw -3 mail_case_manager.py serve %*
if not errorlevel 9009 exit /b 0
py -3 mail_case_manager.py serve %*
if errorlevel 9009 python mail_case_manager.py serve %*
pause
