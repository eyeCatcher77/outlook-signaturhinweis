@echo off
echo.
echo  Der Hinweis wird in Ihre Outlook-Signatur eingetragen ...
echo.
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Signaturhinweis.ps1" -Konfig "%~dp0config.json" -Autostart
echo.
echo  Fertig. Bitte Outlook jetzt schliessen und neu starten.
echo.
pause
