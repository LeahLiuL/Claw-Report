@echo off
REM ============================================================
REM  ROB FAST daily update  (scheduled task entry, runs 01:00 + 13:00)
REM
REM  Step 1: original crew report emails (rob_mail_sync)  = primary source
REM          (the 1data.info summary emails miss many reports)
REM  Step 2: pre-built vessel management summary emails    = supplement
REM  Step 3: rebuild page (safe: preserves rob_draft_* fields)
REM  Step 4: safe commit + push
REM
REM  ASCII-ONLY ON PURPOSE.  UTF-8 Chinese inside a .bat makes cmd.exe
REM  mis-parse the file (it reads bytes as GBK) and the whole script dies
REM  on line 1 without even writing the log.  Never add Chinese here.
REM ============================================================
cd /d %~dp0
set LOG=rob_data\fastupdate.log
set PYEXE=C:\Users\culadmin\.workbuddy\binaries\python\envs\default\Scripts\python.exe
if not exist "%PYEXE%" set PYEXE=C:\Users\culadmin\.workbuddy\binaries\python\versions\3.13.12\python.exe

echo ===== %date% %time% ===== >> %LOG%

REM ---- [1/4] git operation mutex lock ----
"%PYEXE%" git_op_lock.py acquire --owner rob_fast --wait 300 >> %LOG% 2>&1
if errorlevel 1 (
    echo [ERROR] git op lock held by another job, skip this run >> %LOG%
    exit /b 1
)

REM ---- [2/4] git fetch ----
echo [2/4] git fetch ... >> %LOG%
git fetch origin >> %LOG% 2>&1
if errorlevel 1 echo [WARN] git fetch failed, reconcile via safe-push >> %LOG%

REM ---- [2b/4] sync templates from FETCH_HEAD ----
REM `git fetch` does not move the working tree, so without this step the render
REM below uses the template synced at the END of the previous run (code changes
REM take effect one cycle late). sync_templates.py writes ONLY templates/, with
REM a path whitelist, HTML validation, backup and atomic replace. Data files
REM (rob_data/, *.csv, *.json) are never opened for writing.
echo [2b/4] sync_templates.py ^(templates/ + voyage_consumption.py, never data^) ... >> %LOG%
REM Refresh the sync tool itself from FETCH_HEAD EVERY run (was: only if missing),
REM so a newly whitelisted file (voyage_consumption.py) reaches this machine even
REM when an older copy already exists. .new + move keeps a failed cat-file safe.
git cat-file -e FETCH_HEAD:sync_templates.py 2>nul && git cat-file blob FETCH_HEAD:sync_templates.py > sync_templates.py.new 2>nul && move /y sync_templates.py.new sync_templates.py >nul 2>&1
if exist sync_templates.py.new del /q sync_templates.py.new >nul 2>&1
if exist sync_templates.py (
    "%PYEXE%" sync_templates.py >> %LOG% 2>&1
    if errorlevel 1 echo [WARN] template sync failed - keep current templates, continue >> %LOG%
) else (
    echo [WARN] sync_templates.py not available, keep current templates >> %LOG%
)

REM ---- [3/4a] original crew report mail sync (primary) ----
REM 5-day window: even if one scheduled run is missed, the next one backfills.
echo [3/4] rob_mail_sync (original crew reports) ... >> %LOG%
"%PYEXE%" rob_mail_sync.py --days 5 --apply >> %LOG% 2>&1
if errorlevel 2 (
    echo [SKIP] outlook cache not synced - exit 2 - skip this round, next run backfills >> %LOG%
    "%PYEXE%" git_op_lock.py release --owner rob_fast >> %LOG% 2>&1
    exit /b 1
)
if errorlevel 1 echo [WARN] rob_mail_sync failed, continue with summary sync >> %LOG%

REM ---- [3/4b] summary email sync (supplement) ----
echo [3/4b] rob_summary_sync ... >> %LOG%
"%PYEXE%" rob_summary_sync.py --days 4 --apply >> %LOG% 2>&1
if errorlevel 2 (
    echo [SKIP] outlook cache not synced - exit 2 - skip this round >> %LOG%
    "%PYEXE%" git_op_lock.py release --owner rob_fast >> %LOG% 2>&1
    exit /b 1
)
if errorlevel 1 echo [WARN] rob_summary_sync failed, continue >> %LOG%

REM ---- [3/4c] safe rebuild ----
"%PYEXE%" rob_fast_rebuild.py >> %LOG% 2>&1
if errorlevel 1 (
    echo [ERROR] rob_fast_rebuild failed >> %LOG%
    "%PYEXE%" git_op_lock.py release --owner rob_fast >> %LOG% 2>&1
    exit /b 1
)

REM ---- [3/4d] abstract log daily core (collect+upload+pagegen, no git) ----
REM  Failure here never blocks ROB. See rob_data\abstract_daily.log
echo [3/4d] abstract_core ... >> %LOG%
call "%~dp0abstract_core.bat" >> %LOG% 2>&1
if errorlevel 1 echo [WARN] abstract_core failed, ROB continues >> %LOG%

REM ---- [3/4e] full-field report DB core (local only, no GitHub upload) ----
REM  Incremental collect+parse of ALL fields from every report xlsx into
REM  rob_data/reports.db. The 180MB DB is NEVER uploaded daily. Failure
REM  here never blocks ROB. See rob_data\report_db_daily.log
echo [3/4e] report_db_core ... >> %LOG%
call "%~dp0report_db_core.bat" >> %LOG% 2>&1
if errorlevel 1 echo [WARN] report_db_core failed, ROB continues >> %LOG%

REM ---- [4/4] safe push ----
echo [4/4] safe commit and push ... >> %LOG%
set CLAW_LOCK_OWNER=rob_fast
"%PYEXE%" git_safe_push.py -m "ROB fast update %date%" report_fields/ report_layout/ >> %LOG% 2>&1
if errorlevel 1 (
    echo [ERROR] git_safe_push failed >> %LOG%
    "%PYEXE%" git_op_lock.py release --owner rob_fast >> %LOG% 2>&1
    exit /b 1
)

echo DONE >> %LOG%
"%PYEXE%" git_op_lock.py release --owner rob_fast >> %LOG% 2>&1
exit /b 0
