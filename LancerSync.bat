@echo off
title GromecSync - NE PAS FERMER
:loop
powershell -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "U:\GromecOutlook\SyncDTW.ps1"
echo %date% %time% - SyncDTW arrete (ou deja actif ailleurs), nouvel essai dans 60 secondes...
timeout /t 60 /nobreak >nul
goto loop
