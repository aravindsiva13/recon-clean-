@REM @echo off
@REM python "C:\Users\Arvind Siva\Downloads\Recon_Automation_LatestScripts\load2table_PhonePe.py"
@REM python "C:\Users\Arvind Siva\Downloads\Recon_Automation_LatestScripts\load2table_PayTM.py"
@REM python "C:\Users\Arvind Siva\Downloads\Recon_Automation_LatestScripts\load2table_iCloud_Payment.py"
@REM python "C:\Users\Arvind Siva\Downloads\Recon_Automation_LatestScripts\load2table_iCloud_Refund.py"
@REM python "C:\Users\Arvind Siva\Downloads\Recon_Automation_LatestScripts\Update_Recon_Outcome.py"
@REM python "C:\Users\Arvind Siva\Downloads\Recon_Automation_LatestScripts\Generate_Recon_Output.py"
@REM python "C:\Users\Arvind Siva\Downloads\Recon_Automation_LatestScripts\Update_Recon_Summary.py"
@REM python "C:\Users\Arvind Siva\Downloads\Recon_Automation_LatestScripts\Generate_Recon_Summary.py"





@echo off
cd /d "%~dp0"
python "load2table_PhonePe.py"
python "load2table_PayTM.py"
python "load2table_iCloud_Payment.py"
python "load2table_iCloud_Refund.py"
python "Update_Recon_Outcome.py"
python "Generate_Recon_Output.py"
python "Update_Recon_Summary.py"
python "Generate_Recon_Summary.py"