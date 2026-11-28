@echo off
rem Runs from the folder this file sits in, so no path problems.
cd /d "%~dp0"
title NGX daily update

echo ==============================================
echo  STEP 1 of 2: getting today's NGX data into Excel
echo ==============================================
python update_ngx_excel.py
if errorlevel 1 (
  echo.
  echo ----------------------------------------------
  echo  STOPPED at step 1. Read the message above.
  echo  Excel and MySQL were not changed by this run.
  echo ----------------------------------------------
  pause
  exit /b 1
)

echo.
echo ==============================================
echo  STEP 2 of 2: updating MySQL from the Excel file
echo ==============================================
python load_ngx.py
if errorlevel 1 (
  echo.
  echo ----------------------------------------------
  echo  STOPPED at step 2. Excel was updated, MySQL was not.
  echo  Check MySQL is running and the password in load_ngx.py.
  echo ----------------------------------------------
  pause
  exit /b 1
)

echo.
echo ==============================================
echo  ALL DONE. Excel and MySQL are updated.
echo  Now open Power BI and click Refresh.
echo ==============================================
pause