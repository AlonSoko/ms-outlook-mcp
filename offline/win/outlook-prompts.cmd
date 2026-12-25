@echo off
rem Stops the security prompts classic Outlook shows when a program reads mail
rem or addresses. Double-click it, or run it with -Status, -Undo or -Send:
rem outlook-prompts.ps1 beside this file does the work and says what it sets.
rem With delayed expansion on, a ! in the folder's name would be lost.
setlocal DisableDelayedExpansion
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0outlook-prompts.ps1" %*
set "CODE=%ERRORLEVEL%"
if "%~1"=="" pause
exit /b %CODE%
