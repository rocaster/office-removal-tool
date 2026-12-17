@echo off
:: Launcher for Remove-OfficeCompletely.ps1 (Windows 10 / Windows 11)
:: Double-click it: it asks for Administrator rights and runs the script in 64-bit PowerShell.
:: Pass -WhatIf as an argument for a dry run, e.g.:  Remove-Office.bat -WhatIf

net session >nul 2>&1
if %errorlevel% neq 0 (
    rem Start-Process rejects an empty -ArgumentList, so only pass it when there are arguments
    if "%~1"=="" (
        powershell -NoProfile -Command "Start-Process -FilePath '%~f0' -Verb RunAs"
    ) else (
        powershell -NoProfile -Command "Start-Process -FilePath '%~f0' -ArgumentList '%*' -Verb RunAs"
    )
    exit /b
)

set "PS=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
if exist "%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe" set "PS=%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe"

"%PS%" -NoProfile -ExecutionPolicy Bypass -File "%~dp0Remove-OfficeCompletely.ps1" %*
pause
