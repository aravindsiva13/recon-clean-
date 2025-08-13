@REM powershell.exe -NoProfile -ExecutionPolicy Bypass -File "Prepare_Input_Files.ps1"
@REM python load2table_TruncateTables.py




@REM @echo off
@REM cd /d "C:\Users\Arvind Siva\Downloads\Recon_Automation_LatestScripts"
@REM powershell.exe -NoProfile -ExecutionPolicy Bypass -File "Prepare_Input_Files.ps1"
@REM python load2table_TruncateTables.py



@echo off
cd /d "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "Prepare_Input_Files.ps1"
python load2table_TruncateTables.py