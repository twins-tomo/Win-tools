@echo off
rem Muse log viewer launcher (local-only web UI on 127.0.0.1:39189)
rem Mail Case Manager uses port 39187; this app uses 39189.
rem Uses the bundled Python in .\python ; downloads the official
rem embeddable Python on first run (signature verified by the setup
rem script). Starts windowless (pythonw) with a system tray icon;
rem exit from the tray icon menu or the web UI. Output goes to
rem data\app.log. Falls back to system Python if setup cannot complete.
cd /d "%~dp0"
if not exist "python\python.exe" (
  echo First run: setting up the bundled Python ^(one-time download^)...
  powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Setup-MuseLogViewer.ps1"
)
if exist "python\pythonw.exe" (
  start "" "python\pythonw.exe" muse_log_viewer.py serve %*
  exit /b 0
)
if exist "python\python.exe" (
  "python\python.exe" muse_log_viewer.py serve %*
  pause
  exit /b %errorlevel%
)
echo Bundled Python setup did not complete. Trying system Python...
pyw -3 muse_log_viewer.py serve %*
if not errorlevel 9009 exit /b 0
py -3 muse_log_viewer.py serve %*
if not errorlevel 9009 (
  pause
  exit /b %errorlevel%
)
python muse_log_viewer.py serve %*
pause
