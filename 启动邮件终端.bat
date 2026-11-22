@echo off
chcp 65001 >nul
cd /d "%~dp0"
title EWS Outlook Terminal
".venv\Scripts\python.exe" "mail_app\main.py" %*
if errorlevel 1 (
  echo.
  echo [ERROR] Application exited with an error. See logs\app.log for details.
  pause
)
