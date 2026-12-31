"""Soạn tin nhắn Zalo tổng kết hằng ngày từ dữ liệu VETC Monitor.
- tin_nhan_noibo.txt : nhóm nội bộ BH PVI (đủ số liệu, phần BH PVI 50%, cần lưu ý, link Monitor)
- tin_nhan_chung.txt : nhóm có đối tác (chỉ số tổng: đơn, chuyến xe, phí, tăng trưởng)
Phí trong tin là phí CHƯA VAT, trừ dòng ghi rõ "gồm VAT".
"""
import datetime as dt

LINK = "https://pvi-aviationdivision.github.io/VETC_MONITOR/"
KIND = {"CK": "Danh sách (CK)", "C": "Lẻ có hồ sơ (C)", "D": "Lẻ tự động (D)", "KHAC": "Khác"}


def vi(n):
    return f"{round(n):,}".replace(",", ".")


def tr(v):
    a = abs(v)
    s = f"{v/1e9:,.2f} tỷ" if a >= 1e9 else f"{v/1e6:,.1f} tr" if a >= 1e7 else f"{round(v):,} đ"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def pct(cur, prev, label):
    if not prev:
        return ""
    ch = (cur - prev) / prev * 100
    return f" | số chuyến xe {'▲' if ch >= 0 else '▼'}{abs(ch):.0f}% so {label}"


def make(D):
    M = D["meta"]
    share, k = M["share"], 1 + M["vat"]
    rd, y, start = (dt.date.fromisoformat(M[x]) for x in ("report_date", "last_full", "start"))
    dm = {dt.date.fromisoformat(d): (n, x, v / k) for d, n, x, v in D["days"]}
    one = dt.timedelta(days=1)
    z = (0, 0, 0)
    full = [d for d in dm if d <= y]
    yn, yx, yp = dm.get(y, z)
    grow = pct(yx, dm.get(y - one, z)[1], f"ngày {y - one:%d/%m}")
    total = f"{vi(M['total_n'])} đơn | {vi(M['total_x'])} chuyến xe được BH | {tr(M['total_v'] / k)}"
    span = lambda a, b: [sum(c) for c in zip(z, *(dm.get(a + one * i, z) for i in range((b - a).days + 1)))]
    w7 = span(y - one * 6, y) if len(full) >= 7 else None
    w0 = span(y - one * 13, y - one * 7) if len(full) >= 14 else None
    m1 = y.replace(day=1)
    mon = span(m1, y) if m1 > start else None

    # ---------- nội bộ
    L = [f"📊 VETC – BÁO CÁO NGÀY {rd:%d/%m/%Y}",
         f"(Số liệu file VETC đến {M['report_time'] + ' ' if M['report_time'] else ''}{rd:%d/%m}, phí chưa VAT)", ""]
    if full:
        L.append(f"▶ Ngày {y:%d/%m}: {vi(yn)} đơn | {vi(yx)} chuyến xe được BH | {tr(yp)} | phần BH PVI {share:.0%}: {tr(yp * share)}{grow}")
    if y < rd:
        n, x, p = dm.get(rd, z)
        L.append(f"▶ Ngày {rd:%d/%m} (chưa đủ ngày): {vi(n)} đơn | {vi(x)} chuyến xe được BH | {tr(p)}")
    if w7:
        L.append(f"▶ 7 ngày gần nhất: {vi(w7[0])} đơn | {vi(w7[1])} chuyến xe được BH | {tr(w7[2])}"
                 + (pct(w7[1], w0[1], "7 ngày trước đó") if w0 else ""))
    if mon:
        L.append(f"▶ Luỹ kế tháng {y.month} (01–{y:%d/%m}): {vi(mon[0])} đơn | {vi(mon[1])} chuyến xe được BH | {tr(mon[2])}")
    L.append(f"▶ Luỹ kế từ {start:%d/%m}: {total} | phần BH PVI: {tr(M['total_v'] / k * share)}")
    L.append(f"   (gồm VAT: {tr(M['total_v'])} | phần BH PVI: {tr(M['total_v'] * share)})")
    if full:
        L.append(f"▶ Bình quân: {vi(sum(dm[d][1] for d in full) / len(full))} chuyến xe được BH/ngày ({len(full)} ngày đủ số liệu)")
    L += ["", "🧾 Hình thức cấp:"]
    L += [f"• {KIND[a]}: {vi(b[0])} đơn, {vi(b[1])} chuyến xe được BH" for a, b in D["kinds"].items()]
    if D["check"]:
        L += ["", "⚠ Cần kiểm tra:"] + [f"• {c['t']}: {len(c['rows'])}" for c in D["check"]]
    L += ["", f"👉 Chi tiết: {LINK}", "(Dashboard nội bộ BH PVI – không chia sẻ ra ngoài)"]

    # ---------- nhóm có đối tác
    G = [f"🚗 BẢO HIỂM QUA VETC – CẬP NHẬT NGÀY {rd:%d/%m/%Y}", ""]
    if full:
        G.append(f"• Ngày {y:%d/%m}: {vi(yn)} đơn | {vi(yx)} chuyến xe được BH | {tr(yp)}{grow}")
    if w7:
        G.append(f"• 7 ngày gần nhất: {vi(w7[0])} đơn | {vi(w7[1])} chuyến xe được BH | {tr(w7[2])}"
                 + (pct(w7[1], w0[1], "7 ngày trước đó") if w0 else ""))
    G += [f"• Luỹ kế từ {start:%d/%m}: {total}", "(Phí chưa VAT, 100% phí bảo hiểm)", "",
          "Bảo hiểm PVI đồng hành cùng VETC – chúc các anh chị một ngày làm việc hiệu quả! 💪"]
    return "\n".join(L), "\n".join(G)
