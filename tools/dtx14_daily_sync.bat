@echo off
rem dtx14_daily_sync.bat - run the daily sync (shared master -> DTX14 -> public PDF). 20260929 / 20261122
rem Registered in Task Scheduler as "Touchoku_DTX14_sync" (daily, the administrator's PC; see tools\Register-TouchokuTasks.ps1).
rem Python errors that happen before logging starts (import errors etc.) go to a local file.
rem Exit code 1 = some month/stage failed (an alert mail was sent by the script).
rem PY: set TOUCHOKU_PYTHON to a python.exe to use a specific one; otherwise python on PATH.
set PY=python
if defined TOUCHOKU_PYTHON set PY=%TOUCHOKU_PYTHON%
set LOGDIR=%LOCALAPPDATA%\Touchoku\log
if not exist "%LOGDIR%" mkdir "%LOGDIR%"
cd /d "%~dp0.."
"%PY%" -X utf8 -W ignore tools\dtx14_daily_sync.py %* 2>> "%LOGDIR%\dtx14_daily_sync.err"
exit /b %ERRORLEVEL%
