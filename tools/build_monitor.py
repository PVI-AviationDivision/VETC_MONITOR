# -*- coding: utf-8 -*-
"""
VETC MONITOR — báo cáo hằng ngày bảo hiểm bán qua kênh VETC (BH PVI đồng bảo hiểm 50%), luỹ kế từ 17/12/2026.

Đọc dữ liệu trong thư mục DuLieu (cùng cấp với thư mục Monitor):
    DuLieu/input/   file "BÁO CÁO PHÁT SINH DOANH THU VETC ĐẾN NGÀY dd-mm.xlsx" (lấy file MỚI NHẤT — số liệu luỹ kế;
                    file liền trước chỉ dùng để so xem luỹ kế có bị giảm không)

Kết quả: docs/data.enc.js — số liệu ĐÃ TỔNG HỢP và MÃ HOÁ bằng mật khẩu trong file matkhau.txt
(matkhau.txt không đẩy lên GitHub). Không xuất tên khách hàng (cá nhân lẫn doanh nghiệp), chỉ có số đơn.

Quy ước phí: cột "Tiền phí" của file là phí ĐÃ GỒM VAT 10%. Trang Monitor hiện phí chưa VAT = Tiền phí / 1,1.
"""
import argparse, datetime as dt, glob, json, os, re, sys, unicodedata
from collections import Counter, defaultdict

try:
    import openpyxl
except ImportError:
    sys.exit("Thiếu thư viện openpyxl. Chạy: pip install openpyxl")

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import aes_ctr

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.environ.get("VETC_DATA") or os.path.join(os.path.dirname(ROOT), "DuLieu")

CONFIG = {
    "start": "2026-12-17",
    "pvi_share": 0.50,          # phần đồng bảo hiểm của BH PVI
    "vat": 0.10,
    "unit_fee": 990,            # phí chuẩn 1 chuyến xe, đã gồm VAT
    "ok_status": "Đã duyệt",
    "full_day_hour": 20,        # file lưu từ giờ này trở đi thì ngày báo cáo coi là đủ ngày
    "top_n": 15,
}
NAME_KEY = "PHAT SINH DOANH THU VETC"
KINDS = ("CK", "C", "D", "KHAC")


# ---------------------------------------------------------------- tiện ích
def fold(s):
    """Bỏ dấu, viết hoa, gộp khoảng trắng."""
    s = unicodedata.normalize("NFD", str(s if s is not None else ""))
    s = "".join(c for c in s if unicodedata.category(c) != "Mn").replace("đ", "d").replace("Đ", "D")
    return " ".join(s.upper().split())


def txt(v):
    return "" if v is None else str(v).strip()


def to_date(v):
    if v is None or v == "":
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    s = str(v).strip()[:10]
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d.%m.%Y"):
        try:
            return dt.datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def to_num(v):
    if v is None or v == "":
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace(" ", "").replace("\xa0", "")
    if re.fullmatch(r"-?\d{1,3}([.,]\d{3})+", s):       # 197.010 hoặc 197,010
        s = re.sub(r"[.,]", "", s)
    try:
        return float(s.replace(",", ""))
    except ValueError:
        return 0.0


def file_date(path):
    """Ngày ghi trong tên file: dd-mm-yyyy, ddmmyyyy hoặc dd-mm (năm suy từ ngày sửa file). Lấy ngày CUỐI CÙNG trong tên."""
    name = os.path.splitext(os.path.basename(path))[0]
    out = []
    for pat in (r"(?<!\d)(\d{1,2})[._\-/ ](\d{1,2})[._\-/ ](20\d{2})(?!\d)", r"(?<!\d)(\d{2})(\d{2})(20\d{2})(?!\d)"):
        for m in re.finditer(pat, name):
            try:
                out.append(dt.date(int(m[3]), int(m[2]), int(m[1])))
            except ValueError:
                pass
    if out:
        return max(out)
    ref = dt.date.fromtimestamp(os.path.getmtime(path))
    for m in re.finditer(r"(?<!\d)(\d{1,2})[._\-](\d{1,2})(?!\d)", name):
        try:
            d = dt.date(ref.year, int(m[2]), int(m[1]))
            if d > ref + dt.timedelta(days=31):          # file 31-12 nhưng lưu/chép sang tháng 1
                d = dt.date(ref.year - 1, int(m[2]), int(m[1]))
            out.append(d)
        except ValueError:
            pass
    return out[-1] if out else None


def input_files():
    """Các file báo cáo VETC, cũ → mới."""
    fs = [f for f in glob.glob(os.path.join(DATA, "input", "*.xls*"))
          if not os.path.basename(f).startswith("~$") and NAME_KEY in fold(os.path.basename(f))]

    def key(f):
        d = file_date(f)
        if d is None:                                    # tên không có ngày: lấy ngày lớn nhất trong dữ liệu
            ds = [r["d"] for r in load_report(f)["rows"] if r["d"]]
            d = max(ds) if ds else dt.date.min
        return (d, os.path.getmtime(f))
    return sorted(fs, key=key)


# ---------------------------------------------------------------- đọc báo cáo VETC
COLS = {"so_don": "SO DON BH", "ngay": "NGAY CAP DON", "sdbs": "SDBS", "kh": "KHACH HANG",
        "phi": "TIEN PHI", "sl": "SL FILE DINH KEM", "tt": "TRANG THAI"}


def order_kind(so_don):
    m = re.match(r"(CK|C|D)\d", so_don.rsplit("/", 1)[-1].upper())
    return m[1] if m else "KHAC"


COMPANY = re.compile(r"\b(CONG TY|CTY|CT TNHH|CT CP|CTCP|TNHH|CO PHAN|DOANH NGHIEP|DNTN|HOP TAC XA|HTX|COMPANY|CO LTD|LTD|JSC)\b"
                     # các từ dưới đây trùng với tên người (Ngân Hằng, Trung Tâm, Văn Phong, họ Trương) nên chỉ xét ở đầu tên
                     r"|^(CHI NHANH|TAP DOAN|NGAN HANG|TRUNG TAM|VAN PHONG|BENH VIEN|UBND|SO GIAO THONG|"
                     r"TRUONG (TIEU HOC|THCS|THPT|MAM NON|DAI HOC|CAO DANG|TRUNG CAP))\b")


def cust_group(name):
    f = " ".join(fold(name).replace(".", " ").split())
    if not re.search(r"[A-Z]", f):
        return "KT"                                      # không tên ("-", trống)
    return "DN" if COMPANY.search(f) else "CN"


def load_report(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = hdr = None
    for w in sorted(wb.worksheets, key=lambda w: "DANH SACH O TO" not in fold(w.title)):
        rows = list(w.iter_rows(values_only=True))
        for i, r in enumerate(rows[:30]):
            f = [fold(v) for v in r]
            if COLS["so_don"] in f and COLS["phi"] in f:
                ws, hdr = w, i
                break
        if ws is not None:
            break
    if ws is None:
        sys.exit(f"Không tìm thấy dòng tiêu đề (Số đơn BH, Tiền phí...) trong file {os.path.basename(path)}")
    head = [fold(v) for v in rows[hdr]]
    c = {k: (head.index(v) if v in head else None) for k, v in COLS.items()}
    missing = [k for k in ("so_don", "ngay", "phi", "sl", "tt") if c[k] is None]
    if missing:
        sys.exit(f"File {os.path.basename(path)} thiếu cột: " + ", ".join(COLS[k] for k in missing))
    g = lambda r, k: r[c[k]] if c[k] is not None and c[k] < len(r) else None
    out, tong, dong_pvi = [], None, None
    for r in rows[hdr + 1:]:
        first = next((fold(v) for v in r if v not in (None, "")), "")
        if not first:
            continue
        if first.startswith("PHAN DONG"):
            dong_pvi = to_num(g(r, "phi"))
            continue
        if first.startswith("TONG"):
            tong = to_num(g(r, "phi"))
            continue
        so = txt(g(r, "so_don"))
        if not so:
            continue
        out.append(dict(so=so, d=to_date(g(r, "ngay")), draw=txt(g(r, "ngay")), bs=txt(g(r, "sdbs")),
                        v=round(to_num(g(r, "phi"))), sl=int(to_num(g(r, "sl"))), tt=txt(g(r, "tt")),
                        k=order_kind(so), g=cust_group(txt(g(r, "kh")))))
    mod = wb.properties.modified                         # giờ lưu file (UTC) → giờ Việt Nam
    return dict(rows=out, tong=tong, dong_pvi=dong_pvi, saved=mod + dt.timedelta(hours=7) if mod else None)


# ---------------------------------------------------------------- tổng hợp
def summarize(rep, rdate, prev=None):
    """rep: kết quả load_report của file mới nhất; prev: của file liền trước (để so luỹ kế)."""
    start = dt.date.fromisoformat(CONFIG["start"])
    fee = CONFIG["unit_fee"]
    all_rows = rep["rows"]
    ok = [r for r in all_rows if fold(r["tt"]) == fold(CONFIG["ok_status"])]
    for r in all_rows:
        r["x"] = round(r["v"] / fee)
        r["n"] = 0 if r["bs"] else 1                     # SĐBS: cộng/trừ phí và chuyến xe, không đếm thêm đơn
    last = max([rdate, start] + [r["d"] for r in ok if r["d"] and r["d"] <= rdate])

    # ngày báo cáo đã đủ ngày chưa (file thường lưu buổi sáng)
    s = rep["saved"]
    if s and s.date() > last:
        full = True
    elif s and s.date() == last:
        full = s.hour >= CONFIG["full_day_hour"]
    else:
        full = last < dt.date.today()
    last_full = last if full else last - dt.timedelta(days=1)

    days = {start + dt.timedelta(days=i): [0, 0, 0] for i in range((last - start).days + 1)}
    odd = [0, 0, 0]
    kinds, groups = defaultdict(lambda: [0, 0, 0]), defaultdict(lambda: [0, 0, 0])
    for r in ok:
        for acc in (days.get(r["d"], odd), kinds[r["k"]], groups[r["g"]]):
            acc[0] += r["n"]; acc[1] += r["x"]; acc[2] += r["v"]
    tn, tx, tv = (sum(kinds[k][i] for k in kinds) for i in range(3))

    # ---- cần kiểm tra (chỉ nêu số đơn, không nêu tên khách)
    chk = []

    def add(title, items, lvl="w"):
        if items:
            chk.append(dict(t=title, lv=lvl, rows=items))
    iso = lambda r: r["d"].isoformat() if r["d"] else r["draw"]
    mism = []
    for r in ok:
        if r["bs"]:
            if r["v"] % fee:
                mism.append([r["so"], iso(r), f"SĐBS: phí {r['v']:,} đ không chia hết cho {fee}".replace(",", ".")])
            continue
        exp = r["sl"] if r["k"] == "CK" else max(1, r["sl"])
        if r["v"] % fee or r["v"] <= 0 or r["x"] != exp:
            mism.append([r["so"], iso(r), (f"phí {r['v']:,} đ = {r['v'] / fee:g} chuyến xe, trong khi SL file đính kèm {r['sl']}")
                         .replace(",", ".")])
    add("Số chuyến xe không khớp phí / 990 đ", mism, "b")
    add("Chưa duyệt (không tính vào số liệu)", [[r["so"], iso(r), f"{r['tt'] or 'trống'} · {r['x']} xe"]
                                                  for r in all_rows if fold(r["tt"]) != fold(CONFIG["ok_status"])])
    cnt = Counter(r["so"] for r in all_rows if not r["bs"])
    add("Trùng số đơn (vẫn đang tính vào tổng)", [[k, "", f"xuất hiện {n} lần"] for k, n in cnt.items() if n > 1], "b")
    add("Ngày cấp đơn bất thường", [[r["so"], r["draw"] or "trống", "không đọc được ngày" if not r["d"] else
                                     f"trước ngày bắt đầu {start:%d/%m/%Y}" if r["d"] < start else "sau ngày báo cáo"]
                                    for r in all_rows if not r["d"] or r["d"] < start or r["d"] > last])
    add("Số đơn không theo mẫu CK / C / D", [[r["so"], iso(r), f"{r['x']} xe"] for r in ok if r["k"] == "KHAC"])
    recon = []
    raw = sum(r["v"] for r in all_rows)
    vnd = lambda v: f"{v:,.0f} đ".replace(",", ".")
    if rep["tong"] is not None and abs(rep["tong"] - raw) > 0.5:
        recon.append(["Dòng Tổng", "", f"file ghi {vnd(rep['tong'])}, cộng các dòng được {vnd(raw)}"])
    if rep["dong_pvi"] is not None and abs(rep["dong_pvi"] - raw * CONFIG["pvi_share"]) > 1:
        recon.append(["Phần đồng của PVI", "", f"file ghi {vnd(rep['dong_pvi'])}, tính ra {vnd(raw * CONFIG['pvi_share'])}"])
    add("Dòng Tổng của file không khớp", recon, "b")
    if prev:
        drop = []
        pr = prev["rows"]
        if len(all_rows) < len(pr):
            drop.append(["Số dòng", "", f"file mới {len(all_rows)} dòng, file trước {len(pr)} dòng"])
        if raw < sum(r["v"] for r in pr):
            drop.append(["Tổng phí gồm VAT", "", f"file mới {vnd(raw)}, file trước {vnd(sum(r['v'] for r in pr))}"])
        have = {r["so"] for r in all_rows}
        drop += [[r["so"], iso(r), "có ở file trước, không còn ở file mới"] for r in pr if r["so"] not in have]
        add("Luỹ kế bị giảm so với file trước", drop, "b")

    top = sorted((r for r in ok if not r["bs"] and r["x"] > 1), key=lambda r: (-r["x"], iso(r)))[:CONFIG["top_n"]]
    st = defaultdict(lambda: [0, 0, 0])
    for r in all_rows:
        a = st[r["tt"] or "(trống)"]
        a[0] += r["n"]; a[1] += r["x"]; a[2] += r["v"]
    return dict(
        meta=dict(start=CONFIG["start"], report_date=last.isoformat(), full=full, last_full=last_full.isoformat(),
                  report_time=s.strftime("%H:%M") if s and s.date() == last else "",
                  share=CONFIG["pvi_share"], vat=CONFIG["vat"], unit_fee=fee,
                  total_n=tn, total_x=tx, total_v=tv, file_tong=rep["tong"], file_pvi=rep["dong_pvi"],
                  sdbs=sum(1 for r in ok if r["bs"]), generated_at=dt.datetime.now().strftime("%Y-%m-%dT%H:%M")),
        days=[[d.isoformat(), *a] for d, a in sorted(days.items())],       # [ngày, số đơn, số chuyến xe, phí GỒM VAT]
        odd=odd, kinds={k: kinds[k] for k in KINDS if k in kinds}, groups={k: groups[k] for k in ("DN", "CN", "KT") if k in groups},
        status=dict(st), top=[[r["so"], iso(r), r["k"], r["g"], r["x"], r["v"]] for r in top], check=chk)


# ---------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default=os.path.join(ROOT, "docs"))
    ap.add_argument("--plain", action="store_true", help="ghi thêm bản chưa mã hoá để kiểm tra (không đẩy lên)")
    a = ap.parse_args()

    fs = input_files()
    if not fs:
        sys.exit(f"Chưa có file 'BÁO CÁO PHÁT SINH DOANH THU VETC ...' trong {os.path.join(DATA, 'input')}")
    path = fs[-1]
    rep = load_report(path)
    if not rep["rows"]:
        sys.exit(f"File {os.path.basename(path)} không có dòng đơn nào")
    dmax = max((r["d"] for r in rep["rows"] if r["d"]), default=None)
    rdate = file_date(path) or dmax
    if rdate is None:
        sys.exit("Không xác định được ngày số liệu (tên file không có ngày, cột Ngày cấp đơn không đọc được)")
    prev = load_report(fs[-2]) if len(fs) > 1 else None
    data = summarize(rep, rdate, prev)
    M = data["meta"]
    M["source"] = os.path.basename(path)
    M["prev_source"] = os.path.basename(fs[-2]) if prev else ""

    # ---- tin nhắn Zalo hằng ngày (2 mẫu)
    try:
        import zalo_msg
        nb, ch = zalo_msg.make(data)
        for fn, t in (("tin_nhan_noibo.txt", nb), ("tin_nhan_chung.txt", ch)):
            with open(os.path.join(ROOT, fn), "w", encoding="utf-8") as f:
                f.write(t)
        print("✔ Đã soạn tin nhắn Zalo: tin_nhan_noibo.txt (nhóm BH PVI), tin_nhan_chung.txt (nhóm có đối tác)")
    except Exception as ex:
        print(f"  ⚠ Không soạn được tin nhắn Zalo: {ex}")

    # ---- mã hoá & ghi
    pw_file = os.path.join(ROOT, "matkhau.txt")
    pw = open(pw_file, encoding="utf-8-sig").read().strip() if os.path.exists(pw_file) else ""
    if not pw:
        sys.exit("Chưa có mật khẩu: tạo file matkhau.txt trong thư mục Monitor, ghi mật khẩu vào dòng đầu tiên rồi chạy lại.")
    raw = json.dumps(data, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    enc = aes_ctr.encrypt(raw, pw)
    os.makedirs(a.out, exist_ok=True)
    with open(os.path.join(a.out, "data.enc.js"), "w", encoding="utf-8") as f:
        f.write("window.VETC_ENC=" + json.dumps(enc) + ";\n")
    idx = os.path.join(a.out, "index.html")
    if os.path.exists(idx):
        html = open(idx, encoding="utf-8", newline="").read()
        html2 = re.sub(r'src="data\.enc\.js(?:\?v=[^"]*)?"', f'src="data.enc.js?v={dt.datetime.now():%Y%m%d%H%M%S}"', html)
        if html2 != html:
            open(idx, "w", encoding="utf-8", newline="").write(html2)
    if a.plain:
        with open(os.path.join(ROOT, "data_kiemtra_KHONG_DAY_LEN.json"), "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=1)

    sh, net = CONFIG["pvi_share"], M["total_v"] / (1 + CONFIG["vat"])
    print(f"• File mới nhất: {M['source']}" + (f" | file trước: {M['prev_source']}" if prev else ""))
    print(f"• Ngày số liệu: {rdate:%d/%m/%Y} {M['report_time']}" + ("" if M["full"] else " (ngày cuối chưa đủ ngày)"))
    print(f"• Luỹ kế: {M['total_n']} đơn | {M['total_x']} chuyến xe")
    print(f"• Phí chưa VAT: {net:,.0f}đ | phần BH PVI {sh:.0%}: {net * sh:,.0f}đ")
    print(f"• Phí gồm VAT : {M['total_v']:,.0f}đ | phần BH PVI {sh:.0%}: {M['total_v'] * sh:,.0f}đ")
    if rep["tong"] is not None:
        khop = abs(rep["tong"] - sum(r["v"] for r in rep["rows"])) < 0.5
        print(f"• Đối chiếu dòng Tổng: {rep['tong']:,.0f}đ" + (f", Phần đồng của PVI: {rep['dong_pvi']:,.0f}đ" if rep["dong_pvi"] is not None else "")
              + (" → KHỚP" if khop else " → LỆCH"))
    for c in data["check"]:
        print(f"  ⚠ {c['t']}: {len(c['rows'])}")
    print("✔ Đã ghi docs/data.enc.js (đã mã hoá)")


if __name__ == "__main__":
    main()
