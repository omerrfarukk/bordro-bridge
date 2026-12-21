@echo off
chcp 65001 >nul
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo Önce README.tr.md dosyasındaki kurulum adımlarını uygulayın.
  pause
  exit /b 1
)
".venv\Scripts\python.exe" -m bordro_bridge.gui
if errorlevel 1 pause
