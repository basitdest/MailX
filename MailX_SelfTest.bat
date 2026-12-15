@echo off
REM ============================================================
REM  MailGuy launcher (--selftest)
REM  Double-click to run. Edit config.json to change behaviour.
REM ============================================================
cd /d "%~dp0"
python mailguy.py --selftest
pause
