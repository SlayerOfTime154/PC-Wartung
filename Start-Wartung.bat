@echo off
setlocal
rem Startet Wartung.ps1 aus demselben Ordner. Alle Parameter werden durchgereicht,
rem z. B.: Start-Wartung.bat -Module Treiber,Winget
if not exist "%~dp0Wartung.ps1" (
    echo Wartung.ps1 wurde nicht gefunden. Beide Dateien muessen im selben Ordner liegen.
    pause
    exit /b 1
)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Wartung.ps1" %*
exit /b %errorlevel%
