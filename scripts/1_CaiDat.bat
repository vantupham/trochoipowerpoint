@echo off
rem Cai dat / cap nhat add-in Tro choi lop hoc
chcp 65001 >nul
if not exist "%~dp0tep\caidat.ps1" (
  echo.
  echo   KHONG TIM THAY THU MUC "tep" BEN CANH TEP NAY.
  echo   Hay giai nen file zip truoc: chuot phai file zip, chon Extract All, bam Extract.
  echo   Sau do bam dup 1_CaiDat.bat trong thu muc vua giai nen.
  echo.
  pause
  exit /b 1
)
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0tep\caidat.ps1"
pause
