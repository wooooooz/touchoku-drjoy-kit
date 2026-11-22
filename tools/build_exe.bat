@echo off
rem build_exe.bat - build the admin tool and the xlsx helper with PyInstaller (pure ASCII launcher). 20261122
rem   dist\admin_tool.exe     admin tool (month folder / submission report / confirm / import manual rows into DTX14).
rem                           deploy_prod.py --what admin puts it on the share as the Japanese-named admin exe.
rem   dist\touchoku_xlsx.exe  console helper called by the Electron app (export/import the duty xlsx).
rem                           month_setup.py copies it into each month folder; deploy_prod.py --what master puts it in _hontai.
rem Needs: pip install pyinstaller openpyxl pywin32
rem Change data\site.json BEFORE building: the exes carry a copy of data\.
rem Smoke check (no window): dist\admin_tool.exe --selfcheck out.txt   -> out.txt ends with "RESULT OK"
setlocal
cd /d "%~dp0.."
set PY=python
if defined TOUCHOKU_PYTHON set PY=%TOUCHOKU_PYTHON%
"%PY%" -X utf8 -m PyInstaller --onefile --windowed --clean --noconfirm ^
  --collect-data openpyxl --add-data "data;data" --paths tools ^
  --hidden-import contract --hidden-import month_setup --hidden-import make_month --hidden-import aggregate --hidden-import make_staff_csv ^
  --hidden-import dtx14_fill --hidden-import dtx14_extract --hidden-import duty_sheet --hidden-import sheet_style ^
  --hidden-import new_month --hidden-import dtx14_daily_sync --hidden-import dtx14_split_rows --hidden-import dtx14_manual_import ^
  --hidden-import master_store --hidden-import kotai_record --hidden-import set_acl --hidden-import shozoku --hidden-import mail_send ^
  --hidden-import win32com --hidden-import win32com.client --hidden-import pythoncom --hidden-import pywintypes --hidden-import win32timezone ^
  --name admin_tool tools\admin_gui.py
if errorlevel 1 ( echo *** build failed: admin_tool *** & exit /b 1 )
rem --- xlsx CLI helper (console, NOT --windowed: the Electron app reads stdout/stderr) ---
"%PY%" -X utf8 -m PyInstaller --onefile --console --clean --noconfirm ^
  --collect-data openpyxl --add-data "data;data" --paths tools ^
  --hidden-import contract --hidden-import duty_sheet --hidden-import sheet_style --hidden-import master_store ^
  --name touchoku_xlsx tools\touchoku_xlsx.py
if errorlevel 1 ( echo *** build failed: touchoku_xlsx *** & exit /b 1 )
echo done: dist\admin_tool.exe  dist\touchoku_xlsx.exe
