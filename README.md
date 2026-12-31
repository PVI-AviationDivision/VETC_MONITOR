# VETC Monitor

Bao cao hang ngay bao hiem o to ban qua kenh VETC, BH PVI dong bao hiem 50%, luy ke tu 17/12/2026.
Link: https://pvi-aviationdivision.github.io/VETC_MONITOR/ (co mat khau).

## Cau truc thu muc `D:\6. VETC_Monitor\`

```
DuLieu\input\            file bao cao VETC hang ngay (khong day len GitHub), lay file MOI NHAT
Monitor\                 repo GitHub VETC_MONITOR
  update.bat             tao so lieu + day len GitHub
  xem_thu.bat            tao so lieu + mo trang tren may, khong day len
  ket_noi_github_lan_dau.bat   chay 1 lan sau khi tao repo
  matkhau.txt            mat khau xem trang (chi nam tren may, KHONG day len)
  tools\build_monitor.py doc Excel -> docs\data.enc.js (da ma hoa) + tin nhan
  tools\zalo_msg.py      soan tin_nhan_noibo.txt, tin_nhan_chung.txt
  tools\tin_nhan_web.py  ma hoa tin nhan cho docs\tin_nhan.html
  docs\                  trang web (GitHub Pages)
TuDong\                  tu dong tai file, cap nhat, gui email (xem TuDong\HUONG_DAN.txt)
```

## Cap nhat hang ngay
- Tu dong: Task Scheduler `VETC_TuDong` (thu 2 - thu 6, 15 phut/lan).
- Lam tay: luu file vao `DuLieu\input\` roi nhap dup `Monitor\update.bat`.

## Bao mat
- So lieu ma hoa AES-256 bang mat khau trong `matkhau.txt` truoc khi day len; repo chi chua chuoi da ma hoa.
- Trang khong co ten khach hang (ca nhan lan doanh nghiep), SDT, bien so; chi co so don.
- `update.bat` dung lai neu thay file `.xls` hoac `matkhau` trong git.
- Doi mat khau: sua `matkhau.txt`, chay `update.bat`, bao mat khau moi cho nguoi xem.

## Quy uoc so lieu
- Cot "Tien phi" cua file la phi GOM VAT 10%. So tren trang la phi CHUA VAT = Tien phi / 1,1, cho nao gom VAT deu ghi ro.
- Phan BH PVI = 50%.
- So chuyen xe = Tien phi / 990 (lam tron). Lech voi SL file dinh kem (CK), hoac don C / D khac 1 chuyen xe -> muc "Can kiem tra".
- Chi tinh don "Da duyet". Trang thai khac thong ke rieng o tab Can kiem tra.
- Dong co SDBS: cong/tru phi va so chuyen xe, khong dem them don.
- Trung so don: van tinh vao tong (de khop dong Tong cua file) va neu o muc "Can kiem tra".
- Ngay bao cao = ngay trong ten file. File luu truoc 20h cua chinh ngay do thi ngay do coi la "chua du ngay":
  tang giam va binh quan chuyen xe/ngay chi tinh tren cac ngay da du.
- Nhom khach hang doan theo tu trong ten (cong ty, TNHH, HTX...). "-" hoac trong = "Khong ten".

Cac so 990, 50%, 17/12/2026, 20h nam trong `CONFIG` o dau `tools\build_monitor.py`.
