@echo off
powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "%~dp0onboarding.ps1" -ForceShow -LauncherPath "%~dp0openlp_launcher.ps1"
