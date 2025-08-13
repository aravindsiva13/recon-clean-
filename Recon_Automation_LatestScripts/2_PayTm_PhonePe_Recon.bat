@REM @echo off
@REM Start powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\Users\Arvind Siva\Downloads\Recon_Automation_LatestScripts\Process_PayTm.ps1" -WindowStyle Hidden
@REM Start powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\Users\Arvind Siva\Downloads\Recon_Automation_LatestScripts\Process_PhonePe.ps1" -WindowStyle Hidden
@REM Start powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\Users\Arvind Siva\Downloads\Recon_Automation_LatestScripts\Process_iCloud_Payment.ps1" -WindowStyle Hidden
@REM Start powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\Users\Arvind Siva\Downloads\Recon_Automation_LatestScripts\Process_iCloud_Refund.ps1" -WindowStyle Hidden




@echo off
cd /d "%~dp0"
Start powershell.exe -NoProfile -ExecutionPolicy Bypass -File "Process_PayTm.ps1" -WindowStyle Hidden
Start powershell.exe -NoProfile -ExecutionPolicy Bypass -File "Process_PhonePe.ps1" -WindowStyle Hidden
Start powershell.exe -NoProfile -ExecutionPolicy Bypass -File "Process_iCloud_Payment.ps1" -WindowStyle Hidden
Start powershell.exe -NoProfile -ExecutionPolicy Bypass -File "Process_iCloud_Refund.ps1" -WindowStyle Hidden