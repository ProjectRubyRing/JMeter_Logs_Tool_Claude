@echo off
rem ===========================================================================
rem  Log analysis tool launcher.
rem  Double-click this file to open the screen (Invoke-LogAnalysisGui.ps1),
rem  select a zip file, output targets and an output folder, then run
rem  Invoke-LogAnalysis.ps1. Progress is shown in this console window.
rem  You can also drag and drop a zip file onto this file.
rem
rem  Keep this file ASCII only: cmd.exe reads .bat files in the console
rem  code page, so non-ASCII text here may break the script.
rem ===========================================================================
setlocal
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -STA -File "%~dp0Invoke-LogAnalysisGui.ps1" "%~1"
if not "%ERRORLEVEL%"=="0" pause
endlocal
