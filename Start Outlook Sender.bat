@echo off
title Dealer Deck Outlook Sender
cd /d "%~dp0"
py -3 -c "import win32com.client" >nul 2>&1
if errorlevel 1 (
  echo Installing Outlook automation support...
  py -3 -m pip install --user pywin32
  if errorlevel 1 (
    echo Could not install pywin32. Please install Python 3 from python.org and try again.
    pause
    exit /b 1
  )
)
py -3 outlook_sender.py
pause
