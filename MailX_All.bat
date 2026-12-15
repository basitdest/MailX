@echo off
REM ============================================================
REM  MailGuy launcher (--all)
REM  Double-click to run. Edit config.json to change behaviour.
REM ============================================================
cd /d "%~dp0"
python mailx.py --all
pause
