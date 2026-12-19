@echo off
REM Used by Windows Task Scheduler. Edit the path below to your project folder.
cd /d C:\dev\excel-ai-bot
call .venv\Scripts\activate.bat
python excel_ai_upsert.py >> logs\scheduler_stdout.log 2>&1
