@echo off
title SEC Filings Downloader
cd /D "C:\sec_script"
if errorlevel 1 (
  echo No se encontro C:\sec_script
  pause
  exit /b 1
)
".venv\Scripts\python.exe" sec.py %*
