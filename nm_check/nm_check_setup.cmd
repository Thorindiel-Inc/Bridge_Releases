@echo off
rem N-M kontrolu kurulumu: runs nm_check_setup.ps1 from the same folder (for a manual start).
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0nm_check_setup.ps1" %*
