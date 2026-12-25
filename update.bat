@echo off
chcp 65001 >nul
set PYTHONUTF8=1
cd /d "%~dp0"
set VETC_DATA=%~dp0..\DuLieu
echo ==============================================
echo   VETC MONITOR - Cap nhat bao cao hang ngay
echo ==============================================
rem ---- Python: uu tien duong dan do TuDong truyen vao (VETC_PY); neu khong thi thu python roi py
rem (lenh 'python' co the la loi tat Microsoft Store, khong chay duoc - phai thu that)
set PY=python
if defined VETC_PY if exist "%VETC_PY%" set PY="%VETC_PY%"
if defined VETC_PY if exist "%VETC_PY%" goto pyok
python --version >nul 2>nul || set PY=py
:pyok

echo Dong bo voi GitHub...
git pull --rebase --autostash -q origin main
if errorlevel 1 echo [CANH BAO] Chua dong bo duoc voi GitHub - van tiep tuc
echo.

%PY% tools\build_monitor.py
if errorlevel 1 (
  echo.
  echo [LOI] Khong tao duoc du lieu. Kiem tra file trong thu muc DuLieu\
  if "%1"=="" pause
  exit /b 1
)

rem ---- trang gui Zalo mot cham (docs\tin_nhan.html): ma hoa tin nhan noi bo cua ngay
%PY% tools\tin_nhan_web.py

rem ---- tin nhan Zalo: ban noi bo chep vao clipboard, ban nhom chung mo bang Notepad
rem (che do auto - chay theo lich: bo qua, tin nhan do TuDong\tu_dong.py gui cho anh)
if /i "%1"=="auto" goto skipmsg
if exist tin_nhan_noibo.txt powershell -NoProfile -Command "Get-Content -Raw -Encoding UTF8 'tin_nhan_noibo.txt' | Set-Clipboard"
if exist tin_nhan_noibo.txt echo [OK] Tin nhan NHOM NOI BO BH PVI da chep san - mo Zalo nhan Ctrl+V
if exist tin_nhan_chung.txt start "" notepad tin_nhan_chung.txt
if exist tin_nhan_chung.txt echo [OK] Tin nhan NHOM CHUNG (co doi tac) da mo trong Notepad
:skipmsg
echo.

git add docs tools *.bat README.md .gitignore
git status --short | findstr /i ".xls matkhau data_kiemtra" && (echo [DUNG] Phat hien file khong duoc phep day len! & pause & exit /b 1)
for /f %%i in ('powershell -NoProfile -Command "Get-Date -Format yyyy-MM-dd_HHmm"') do set TS=%%i
git diff --cached --quiet
if errorlevel 1 git commit -q -m "Cap nhat du lieu %TS%"
rem ---- day len ca ban da commit nhung lan truoc day loi (mang chap chon)
git status -sb | findstr /c:"ahead" >nul
if errorlevel 1 (
  echo Khong co thay doi so voi lan cap nhat truoc.
  goto end
)
git push -q
if errorlevel 1 (
  echo [LOI] Day len GitHub that bai. Kiem tra mang / dang nhap GitHub.
  if "%1"=="" pause
  exit /b 1
)
echo.
echo [OK] Da day len GitHub. Trang se cap nhat sau khoang 1 phut:
echo https://pvi-aviationdivision.github.io/VETC_MONITOR/
echo Trang gui Zalo mot cham: https://pvi-aviationdivision.github.io/VETC_MONITOR/tin_nhan.html

:end
if "%1"=="" pause
