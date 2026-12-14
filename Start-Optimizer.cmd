@echo off
setlocal EnableExtensions DisableDelayedExpansion
title ClearStart 11
rem Use Windows' own PowerShell modules in this launcher process only.
set "PSModulePath=%SystemRoot%\System32\WindowsPowerShell\v1.0\Modules"
set "OptimizerFile=%~dp0Win11-Optimizer.ps1"
set "OptimizerHash=968FD0EC042F6D84C5FA9C92103832EF5CED0D4DA168EF1E99C695BD8EA56EFC"
set "WinPS=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
if exist "%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe" set "WinPS=%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe"
echo Checking the local optimizer script...
"%WinPS%" -NoLogo -NoProfile -STA -Command "$ErrorActionPreference='Stop'; $p=$env:OptimizerFile; $guard=[IO.File]::Open($p,'Open','Read','Read'); try { if ((Get-FileHash -LiteralPath $p -Algorithm SHA256).Hash -cne $env:OptimizerHash) { throw 'The script has changed. Verify this copy before running it.' }; & $p } finally { $guard.Dispose() }"
if errorlevel 1 (
    echo.
    echo The optimizer could not start or reported an error. Read the message above.
    echo Keep the original files together. See Quick-Start.txt for policy and integrity checks.
    pause
    exit /b 1
)
endlocal
