@echo off
REM ============================================================
REM  Full-field report DB daily core - called from ROB bat, NOT scheduled itself.
REM  Collects all key->value fields from every crew report xlsx into
REM  rob_data/reports.db (LOCAL ONLY - the 180MB DB is NOT uploaded daily).
REM  Incremental: skips already-archived mail_ids and already-parsed reports.
REM  Failure here never blocks ROB. See rob_data\report_db_daily.log
REM ============================================================
cd /d %~dp0
set LOG=rob_data\report_db_daily.log
set PYEXE=C:\Users\culadmin\.workbuddy\binaries\python\envs\default\Scripts\python.exe
if not exist "%PYEXE%" set PYEXE=C:\Users\culadmin\.workbuddy\binaries\python\versions\3.13.12\python.exe

echo ----- report_db_core %date% %time% ----- >> %LOG%

REM 7-day lookback: if a scheduled run is missed, next run still backfills.
REM collect skips already-seen mail_ids, so this stays incremental + idempotent.
"%PYEXE%" report_db.py --collect --days 7 >> %LOG% 2>&1
if errorlevel 1 echo [report_db][WARN] collect failed, continue >> %LOG%

REM parse only reports with parsed_at IS NULL (idempotent).
"%PYEXE%" report_db.py --parse >> %LOG% 2>&1
if errorlevel 1 echo [report_db][WARN] parse failed, continue >> %LOG%

REM export ALL fields into per-vessel encrypted .enc files for the web
REM Report Explorer. Incremental: only vessels with new reports are rewritten.
REM These small encrypted files ARE committed (unlike reports.db) so Pages can
REM serve them. Failure here never blocks ROB. See rob_data\fields_export.log
echo ----- fields_export %date% %time% ----- >> rob_data\fields_export.log
"%PYEXE%" report_fields_export.py >> rob_data\fields_export.log 2>&1
if errorlevel 1 echo [fields][WARN] export failed, continue >> rob_data\fields_export.log

REM export ORIGINAL xlsx report grids (sparse cells + merges) into encrypted
REM per-vessel .enc files, so Report Explorer can show the actual report sheet
REM (incl. 20'/40' cargo matrices the field parser misses). Incremental: only
REM vessels with new reports are rewritten. Small files ARE committed for Pages.
echo ----- layout_export %date% %time% ----- >> rob_data\layout_export.log
"%PYEXE%" report_layout_export.py >> rob_data\layout_export.log 2>&1
if errorlevel 1 echo [layout][WARN] export failed, continue >> rob_data\layout_export.log

echo [report_db] CORE DONE >> %LOG%
exit /b 0
