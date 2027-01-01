@echo off
rem Daily update for the SKIPS research project (registered in Windows Task Scheduler as "SKIPS_Research_Daily_Update").
rem Remove with:  schtasks /Delete /TN "SKIPS_Research_Daily_Update" /F
cd /d "D:\SKIPS_VentureLab\SKIPS_Entrepreneurship_Research"
set PYTHONIOENCODING=utf-8
"C:\Python314\python.exe" "_tools\daily_update.py" >> "_logs\daily_update.log" 2>&1
