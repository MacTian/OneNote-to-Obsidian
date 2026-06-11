@echo off
REM OneNote to Obsidian Migration Tool
REM Both files (this .bat and .ps1) must be in the same directory.
REM %~dp0 resolves to the directory containing this .bat file.
"C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe" ^
    -ExecutionPolicy Bypass ^
    -File "%~dp0ExportOneNoteToObsidian.ps1"
if errorlevel 1 pause
