@echo off
rem Mail Case Manager launcher (local-only web UI on 127.0.0.1)
cd /d "%~dp0"
py -3 mail_case_manager.py serve %*
if errorlevel 9009 python mail_case_manager.py serve %*
pause
