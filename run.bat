@echo off
REM YouTube Playlist Exporter - double-click launcher
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0run.ps1" %*
