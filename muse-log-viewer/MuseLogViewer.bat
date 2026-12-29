@echo off
rem Muse log viewer launcher (local-only web UI on 127.0.0.1:39189)
rem Uses the bundled Python in .\python ; downloads the official
rem embeddable Python on first run (signature verified by the setup
rem script). Falls back to system Python if setup cannot complete.
rem Output also goes to data\app.log.
cd /d "%~dp0"
if not exist "python\python.exe" (
  echo First run: setting up the bundled Python ^(one-time download^)...
  powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Setup-MuseLogViewer.ps1"
)
if exist "python\python.exe" (
  echo Muse log viewer starting: http://127.0.0.1:39189/
  "python\python.exe" muse_log_viewer.py serve %*
  pause
  exit /b %errorlevel%
)
echo Bundled Python setup did not complete. Trying system Python...
py -3 muse_log_viewer.py serve %*
if not errorlevel 9009 (
  pause
  exit /b %errorlevel%
)
python muse_log_viewer.py serve %*
pause
