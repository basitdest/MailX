@echo off
REM ============================================================
REM  MailGuy launcher (--pdf)
REM  Double-click to run. Edit config.json to change behaviour.
REM ============================================================
cd /d "%~dp0"
python mailguy.py --pdf
pause
