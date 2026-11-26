@echo off
chcp 65001 >nul
cd /d "%~dp0"
where py >nul 2>nul
if not errorlevel 1 (
  py -3 "inventory_cost_analyzer.py"
) else (
  python "inventory_cost_analyzer.py"
)
if errorlevel 1 (
  echo.
  echo 請確認已安裝 Python，以及 pandas、openpyxl。
  pause
)

