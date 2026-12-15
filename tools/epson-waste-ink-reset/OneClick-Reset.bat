@echo off
rem Epson L3210 / L3250 waste ink counter reset - one click
chcp 65001 >nul
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0reset-waste-ink.ps1" -Auto %*
