@echo off
rem MailboxAccess - Setup starten (baut die EXE lokal, legt Verknuepfungen an)
rem Startet Setup-MailboxAccess.ps1 ohne Konsolenfenster, unabhaengig von der Ausfuehrungsrichtlinie.
setlocal
set "PS=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
set "SETUP=%~dp0Setup-MailboxAccess.ps1"

if not exist "%SETUP%" (
    echo Setup-MailboxAccess.ps1 wurde nicht gefunden.
    echo Bitte das komplette ZIP entpacken und Setup.cmd im entpackten Ordner starten.
    pause
    exit /b 1
)

start "" "%PS%" -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -STA -File "%SETUP%" %*
endlocal
exit /b 0
