@echo off
rem Mail Case Manager launcher (local-only web UI on 127.0.0.1)
rem Uses the bundled Python in .\python ; downloads it on first run and
rem checks for a newer 3.13.x patch release at most once a day.
cd /d "%~dp0"
if not exist "python\python.exe" echo First run: setting up the bundled Python ^(one-time download^)...
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Setup-MailCaseManager.ps1" -CheckUpdate
if exist "python\python.exe" (
  "python\python.exe" mail_case_manager.py serve %*
  pause
  exit /b %errorlevel%
)
echo Bundled Python setup did not complete. Trying system Python...
py -3 mail_case_manager.py serve %*
if errorlevel 9009 python mail_case_manager.py serve %*
pause
