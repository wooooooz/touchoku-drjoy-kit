@echo off
rem kotai_record.bat - update the official duty-change record (kotai xlsx) for every month folder. 20260929 / 20261122
rem Normally run inside the daily sync (dtx14_daily_sync.py) and every 10 minutes with --quick. This bat is for manual runs.
set PY=python
if defined TOUCHOKU_PYTHON set PY=%TOUCHOKU_PYTHON%
cd /d "%~dp0.."
"%PY%" -X utf8 -W ignore tools\kotai_record.py %*
