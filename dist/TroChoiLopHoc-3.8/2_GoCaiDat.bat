@echo off
rem Go add-in Tro choi lop hoc
chcp 65001 >nul
if exist "%~dp0tep\gocaidat.ps1" (
  powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0tep\gocaidat.ps1"
) else (
  powershell -NoProfile -ExecutionPolicy Bypass -File "%APPDATA%\Microsoft\AddIns\TroChoiLopHoc\gocaidat.ps1"
)
pause
