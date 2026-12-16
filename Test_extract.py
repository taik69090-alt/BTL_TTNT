# -*- coding: utf-8 -*-
"""Kiểm thử trích xuất chứng từ từ văn bản OCR. Chạy: python kiem_thu_ocr.py
Muốn thử hệ thống của bạn: thay hàm extract(text), giữ nguyên định dạng kết quả."""
import re, csv, unicodedata, datetime

def norm(s):
    s = unicodedata.normalize("NFD", s.lower().replace("đ", "d"))
    return "".join(c for c in s if unicodedata.category(c) != "Mn")

DIG = dict(khong=0, mot=1, hai=2, ba=3, bon=4, tu=4, nam=5, lam=5, sau=6, bay=7, tam=8, chin=9)
def words_to_number(s):
    total = group = 0; d = None; seen = False
    for w in norm(s).split():
        w = w.strip(".,;")
        if w in DIG: d = DIG[w]
        elif w == "muoi": group += (1 if d is None else d) * 10; d = None
        elif w == "tram": group += (d or 0) * 100; d = None
        elif w in ("nghin", "ngan", "trieu", "ty"):
            total += (group + (d or 0)) * {"nghin":10**3,"ngan":10**3,"trieu":10**6,"ty":10**9}[w]; group = 0; d = None
        elif w in ("le", "linh"): continue
        else: break
        seen = True
    return total + group + (d or 0) if seen else None

MONEY = r"\d{1,3}(?:[., ]\d{3})+|\d+(?:[.,]\d{2})?"
def money(s):
    s = re.sub(r"[.,]00$", "", s) if re.fullmatch(r"\d+[.,]00", s) else s
    return int(re.sub(r"\D", "", s))

def fix_digits(line):
    """Sửa nhầm O->0, l/I->1 bên trong cụm số."""
    return re.sub(r"(?<=\d[.,])[0-9OolI]{3}|(?<=\d)[OolI](?=[\dOolI.,])",
                  lambda m: m.group().translate(str.maketrans("OolI", "0011")), line)

def amount_after(lines, keys):
    for k in keys:
        for i, l in enumerate(lines):
            if k in l:
                rest = l.split(k, 1)[1]
                found = re.findall(MONEY, rest)
                if not found and i + 1 < len(lines) and re.fullmatch(rf"\s*({MONEY})\s*(d|vnd)?", lines[i+1]):
                    found = re.findall(MONEY, lines[i+1])
                if found: return money(found[-1])
    return None

TYPES = [("phieu thu", "phieu_thu"), ("phieu chi", "phieu_chi"), ("phieu xuat kho", "phieu_xuat_kho"),
         ("tam tinh", "phieu_tam_tinh"), ("phieu thanh toan", "hoa_don_ban_le"),
         ("hoa don", "hoa_don_ban_le"), ("hoa on", "hoa_don_ban_le")]
TOTAL_KEYS = ["tong thanh toan", "tien thanh toan", "phai t.toan", "tong cong", "cong tien hang", "so tien:", "cong:"]

def extract(text):
    raw = [l for l in text.splitlines() if l.strip()]
    L = [norm(fix_digits(l)) for l in raw]
    full = "\n".join(L)
    warn = set()
    if any(fix_digits(l) != l for l in raw): warn.add("sua_ky_tu_so")
    head = "\n".join(L[:8])
    kind = next((v for k, v in TYPES if k in head), "khong_ro")
    if kind == "khong_ro": warn.add("khong_ro_loai")

    date = None
    m = (re.search(r"ngay\s*(\d{1,2})\s*thang\s*(\d{1,2})\s*nam\s*(\d{4})", full)
         or re.search(r"\b(\d{1,2})[/.\-](\d{1,2})[/.\-](20\d\d)\b", re.sub(r".*thong tu.*|.*ngay \d+/\d+/\d{4} cua.*", "", full)))
    if m:
        d, mo, y = map(int, m.groups())
        try:
            dt = datetime.date(y, mo, d); date = dt.isoformat()
            if dt > datetime.date.today(): warn.add("ngay_tuong_lai")
        except ValueError: warn.add("ngay_sai")
    else: warn.add("thieu_ngay")

    m = re.search(r"(?:so phieu|so hd|so chung tu|so gd|so):[ \t]*([a-z]{0,4}[ \-]?\d[\w\-]*)", full) or re.search(r"\bh:(\d+)", full)
    number = m.group(1).upper() if m else None

    total = None
    if kind != "phieu_xuat_kho":
        total = amount_after(L, TOTAL_KEYS)
        if total is None: warn.add("thieu_tong_tien")

    for l in L:
        m = re.search(r"(?:bang chu|viet bang chu):\s*(.+)", l)
        if m and total is not None:
            n = words_to_number(m.group(1))
            if n is not None and n != total: warn.add("lech_so_chu")

    items = []
    for l in L:
        m = re.search(rf"(?:^|\s)(\d{{1,3}})\s+({MONEY})\s+({MONEY})$", l)
        if m:
            q, p, a = int(m.group(1)), money(m.group(2)), money(m.group(3))
            items.append(a)
            if q * p != a: warn.add("lech_dong_hang")
    if items and total is not None:
        sub = amount_after(L, ["tong:"]) if "chiet khau" in full else total
        if sub is not None and sum(items) != sub: warn.add("lech_tong_dong")

    paid = amount_after(L, ["khach tra:", "khach dua:", "tien mat"])
    change = amount_after(L, ["tra lai vnd", "tra lai khach", "tien tra lai", "tra khach", "tien thua"])
    extra = amount_after(L, ["vinid"]) or 0
    if None not in (total, paid, change) and paid + extra - change != total: warn.add("lech_tien_thoi")

    if "711" in full and "ban hang" in full: warn.add("nghi_sai_tai_khoan")
    return dict(loai=kind, ngay=date, so=number, tong=total, canh_bao=warn)

# ---------------- DỮ LIỆU: chép tay từ ảnh (không phải đầu ra OCR thật) ----------------
DOCS = {}
def doc(name, kind, date, number, total, warns, text): DOCS[name] = (text, dict(loai=kind, ngay=date, so=number, tong=total, canh_bao=set(warns)))

doc("phieu_thu_vnd","phieu_thu","2024-02-03","PT00002",8800000,["nghi_sai_tai_khoan"], """PHIẾU THU
Ngày 03 tháng 02 năm 2024
Số: PT00002
Nợ: 1111
Có: 711, 33311
Họ tên người nộp tiền: Công ty Cổ phần Đại Phát
Lý do nộp: Thu tiền bán hàng Công ty Cổ phần Đại Phát theo hóa đơn số 00003
Số tiền: 8.800.000 VND
Viết bằng chữ: Tám triệu tám trăm nghìn đồng.""")

doc("phieu_thu_usd","phieu_thu","2020-08-04","PT00001",600,[], """PHIẾU THU
RECEIPT
NGÀY 04 THÁNG 08 NĂM 2020
Số phiếu: PT00001
Nợ/ Debit: 11121 600.00
Có/ Credit: 131112 600
Lý do nộp/ Memo: thu tiền hàng từ công ty bcd
Số tiền: 600,00 USD
Bằng chữ: Sáu trăm đô la Mỹ""")

doc("xuat_kho","phieu_xuat_kho","2025-03-10",None,None,[], """PHIẾU XUẤT KHO
Ngày 10 tháng 3 năm 2025
Họ và tên người nhận hàng: Cty Việt Hưng
Xuất tại kho: Đại Phát
355421LPAQ pcs 321 +630
355421LPBQ 70
355321LPAQ 710
355421LPBP 267""")

doc("thuc_coffee","phieu_tam_tinh","2019-03-17",None,35000,[], """THỨC COFFEE
PHIẾU TẠM TÍNH
Số HĐ:
Ngày: 17.03.2019
COFFEE WITH MILK ICE 1,00 35 000 35 000
Tiền Thanh Toán : 35 000
Khách đưa: 35 000
Tiền thừa: 0""")

doc("nam_oanh","hoa_don_ban_le","2020-08-12","SON55655",178000,[], """CỬA HÀNG NĂM OÁNH
HÓA ĐƠN BÁN HÀNG
Số: SON55655 Ngày: 12-08-2020
NG Ariel Dịu nhẹ 3.1L
1 145,000 145,000
BVS Sensi Cool mỏng cánh 8m
1 18,500 18,500
BVS Diana dày kc siêu thấm
1 14,500 14,500
Cộng tiền hàng 178,000""")

doc("anan","hoa_don_ban_le","2020-08-12","000AC2212008001602",85000,[], """MINIMART ANAN
HÓA ĐƠN BÁN HÀNG
8934609209408 Bánh Bibica 350g NT
1 HOP 85,000 85,000
Tổng cộng : 85,000
Tiền khách trả: VND 85,000
Số GD: 000AC2212008001602 Ngày: 12/08/2020-12:22""")

doc("vin_tim_ga","hoa_don_ban_le","2020-08-15","00073384",75900,[], """VinCommerce
HÓA ƠN BÁN HÀNG
Ngày bán:15/08/2020 10:59 H:00073384
Tim gà CP 500g
110001500000015 75.900 1 75.900
TỔNG TIỀN PHẢI T.TOÁN 75.900
TIỀN MẶT 77.000
TIỀN TRẢ LẠI 1.100""")

doc("vin_kem","hoa_don_ban_le","2020-08-14","00073317",42900,[], """VinCommerce
HÓA ƠN BÁN HÀNG
Ngày bán:14/08/2020 19:55 H:00073317
LOTTE Kem tháp đôi Berry
8801118253003 33.900 1 33.900
URC Trà xanh hương chanh C2
8934564600357 9.000 1 9.000
TỔNG TIỀN PHẢI T.TOÁN 42.900
TIỀN MẶT 39.900
VinID 3.000
TIỀN TRẢ LẠI 0""")

doc("thanh_xuan","hoa_don_ban_le","2020-09-30","I00038-540101",87300,[], """Tiệm trà Thanh Xuân
PHIẾU THANH TOÁN
Số chứng từ: I00038-540101
Ngày/ giờ vào: 30.09.2020 20.10
Thanh Xuân 1 39 000 39 000
Thanh Xuân 1 39 000 39 000
Đậu hủ chiên sả ớt 1 19 000 19 000
Tổng: 3 97 000
Tiền chiết khấu: 10% 9 700
Tiền Thanh Toán : 87 300
+ Khách trả: 97 000
+ Trả khách: 9 700""")

doc("sieu_thi","hoa_don_ban_le","2020-08-10","000AD2212008000771",114800,[], """SIEU THI BACH HOA TONG HOP
HÓA ĐƠN BÁN HÀNG
MST: 5700662791
Bình giữ nhiệt 300ml KD797 NT
1 CHI 114,800 114,800
Tổng cộng (đã gồm VAT): 114,800
Tiền khách trả: VND 120,000
Tiền trả lại VND: 5,200
Số GD: 000AD2212008000771 Ngày: 10/08/2020-12:""")

doc("co_tho","hoa_don_ban_le","2020-08-10","2003000896",145000,[], """SCTC CÔ THỎ 104 TRẦN PHÚ
HÓA ĐƠN THANH TOÁN
Số: 2003000896
Ngày: 10/08/2020 (08:25 CH - 08:25 CH)
1 Sữa chua đào 2 35.000 70.000
2 Sữa chua việt quất 1 35.000 35.000
3 Sữa chua trắng 2 20.000 40.000
Tổng thanh toán 145.000đ
Tiền mặt 145.000đ
Trả lại khách 0đ""")

doc("hmong","hoa_don_ban_le",None,None,360000,["thieu_ngay"], """H'Mông quán
HÓA ĐƠN BÁN HÀNG
Ba chỉ rang 1 150
Cá kho 1 80
Cần xào 1 30
Cải luộc 1 20
Canh chua 1 50
Cơm 1 30
360
Ngày.......tháng.......năm 202....""")

doc("phieu_chi","phieu_chi","2020-01-01","PC001",120000000,[], """PHIẾU CHI
Ngày 01 tháng 01 năm 2020
Số: PC001
Nợ: 11211 120.000.000
Có: 1111 120.000.000
Lý do chi: Nộp tiền mặt vào tài khoản ngân hàng.
Số tiền: 120.000.000
Bằng chữ: Một trăm hai mươi triệu đồng""")

# ---------------- CA THIẾU / SAI THÔNG TIN ----------------
CASES = [(f"G{i:02d}", "Gốc", n, *DOCS[n]) for i, n in enumerate(DOCS, 1)]
def bad(group, name, base, edits, **changes):
    text, exp = DOCS[base]
    for a, b in edits:
        assert a in text, (name, a)
        text = text.replace(a, b, 1)
    exp = {**exp, **changes}
    if "canh_bao" in changes: exp["canh_bao"] = set(changes["canh_bao"])
    CASES.append((f"L{len(CASES)-len(DOCS)+1:02d}", group, name, text, exp))

bad("Thiếu","Mất dòng ngày","nam_oanh",[(" Ngày: 12-08-2020","")], ngay=None, canh_bao=["thieu_ngay"])
bad("Thiếu","Mất tổng tiền","co_tho",[("Tổng thanh toán 145.000đ\n","")], tong=None, canh_bao=["thieu_tong_tien"])
bad("Thiếu","Mất số phiếu","phieu_chi",[("Số: PC001","Số:")], so=None)
bad("Thiếu","Mất tiêu đề","anan",[("HÓA ĐƠN BÁN HÀNG\n","")], loai="khong_ro", canh_bao=["khong_ro_loai"])
bad("Sai","Số và chữ lệch","phieu_chi",[("Một trăm hai mươi triệu","Một trăm hai mươi mốt triệu")], canh_bao=["lech_so_chu"])
bad("Sai","Thành tiền sai","co_tho",[("2 35.000 70.000","2 35.000 75.000")], canh_bao=["lech_dong_hang","lech_tong_dong"])
bad("Sai","Tiền thối sai","sieu_thi",[("5,200","2,500")], canh_bao=["lech_tien_thoi"])
bad("Sai","Ngày không tồn tại","phieu_thu_vnd",[("Ngày 03 tháng 02","Ngày 30 tháng 02")], ngay=None, canh_bao=["ngay_sai","nghi_sai_tai_khoan"])
bad("Sai","Ngày tương lai","vin_tim_ga",[("15/08/2020","15/08/2030")], ngay="2030-08-15", canh_bao=["ngay_tuong_lai"])
bad("Nhiễu OCR","Chữ O thay số 0","nam_oanh",[("tiền hàng 178,000","tiền hàng 178,OOO")], canh_bao=["sua_ky_tu_so"])
bad("Nhiễu OCR","Mất toàn bộ dấu","phieu_chi",[])
CASES[-1] = (*CASES[-1][:3], norm(CASES[-1][3]).upper(), CASES[-1][4])
bad("Nhiễu OCR","Đọc 9 thành 3 ở tổng","vin_tim_ga",[("T.TOÁN 75.900","T.TOÁN 75.300")], tong=75300, canh_bao=["lech_tong_dong","lech_tien_thoi"])
bad("Nhiễu OCR","Tổng rớt xuống dòng","co_tho",[("toán 145.000đ","toán\n145.000đ")])
bad("Nhiễu OCR","Từ khóa sai chính tả","co_tho",[("Tổng thanh toán","Tổng thanh foán")])
bad("Nhiễu OCR","Dính chữ","phieu_thu_vnd",[("Số tiền: 8.800.000","Sốtiền:8.800.000")])
CASES.append(("L16","Đầu vào lạ","Văn bản rỗng","",dict(loai="khong_ro",ngay=None,so=None,tong=None,canh_bao={"khong_ro_loai","thieu_ngay","thieu_tong_tien"})))

if __name__ == "__main__":
    rows, fields = [], ["loai","ngay","so","tong","canh_bao"]
    ok_field = {f: 0 for f in fields}
    for cid, group, name, text, exp in CASES:
        got = extract(text)
        wrong = [f for f in fields if got[f] != exp[f]]
        for f in fields: ok_field[f] += f not in wrong
        rows.append([cid, group, name, "ĐẠT" if not wrong else "LỖI",
                     "; ".join(f"{f}: mong đợi {exp[f] or None}, nhận {got[f] or None}" for f in wrong)])
    with open("ket_qua_kiem_thu.csv","w",newline="",encoding="utf-8-sig") as fh:
        w = csv.writer(fh); w.writerow(["Mã","Nhóm","Tên ca","Kết quả","Chi tiết lỗi"]); w.writerows(rows)
    for r in rows:
        if r[3] == "LỖI": print(r)
    for g in dict.fromkeys(r[1] for r in rows):
        s = [r for r in rows if r[1]==g]; print(g, sum(r[3]=="ĐẠT" for r in s), "/", len(s))
    print("Tổng", sum(r[3]=="ĐẠT" for r in rows), "/", len(rows), ok_field)