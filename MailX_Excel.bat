@echo off
REM ============================================================
REM  MailX launcher (--excel)
REM  Double-click to run. Edit config.json to change behaviour.
REM ============================================================
cd /d "%~dp0"
python mailx.py --excel
pause
