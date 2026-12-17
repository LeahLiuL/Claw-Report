@echo off
REM ============================================================
REM  Full-field report DB - local query UI launcher.
REM  Starts a localhost-only HTTP server and opens the browser.
REM  The 200MB DB and archived xlsx NEVER leave this machine.
REM  Close the server window (or press Ctrl+C) to stop.
REM  ASCII-ONLY + CRLF on purpose (cmd.exe GBK parsing).
REM ============================================================
cd /d %~dp0
set PYEXE=C:\Users\culadmin\.workbuddy\binaries\python\envs\default\Scripts\python.exe
if not exist "%PYEXE%" set PYEXE=C:\Users\culadmin\.workbuddy\binaries\python\versions\3.13.12\python.exe

echo Starting local report query server at http://127.0.0.1:8765 ...
start "" http://127.0.0.1:8765
"%PYEXE%" report_query_server.py
pause
