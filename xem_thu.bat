@echo off
chcp 65001 >nul
set PYTHONUTF8=1
cd /d "%~dp0"
set VETC_DATA=%~dp0..\DuLieu
rem ---- Python: uu tien duong dan do TuDong truyen vao (VETC_PY); neu khong thi thu python roi py
rem (lenh 'python' co the la loi tat Microsoft Store, khong chay duoc - phai thu that)
set PY=python
if defined VETC_PY if exist "%VETC_PY%" set PY="%VETC_PY%"
if defined VETC_PY if exist "%VETC_PY%" goto pyok
python --version >nul 2>nul || set PY=py
:pyok
%PY% tools\build_monitor.py || (pause & exit /b 1)
start "" "docs\index.html"
pause
