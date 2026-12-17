@echo off
rem Starts Jira Ticket Watch in the system tray with no console window.
start "" conhost.exe --headless powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File "%~dp0JiraTicketWatch.ps1"
