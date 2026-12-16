"""In kết quả thực thi từ bộ mẫu và ghi kết quả JSONL, không cần kết nối mạng."""
import argparse
import json
import os
import sys
from datetime import date
from pathlib import Path

if __package__:
    from .postprocess import run, ocr_fields, summary
else:
    from postprocess import run, ocr_fields, summary

BASE = Path(__file__).resolve().parents[1]
SAMPLE = BASE / "examples" / "mau.jsonl"
OUT = BASE / "results"
REF = date(2026, 12, 15)


def fmt(v):
    if v is None:
        return "null"
    return f"{v:,}".replace(",", ".") if type(v) is int else str(v)


def line(s, style=0):
    color = sys.stdout.isatty() and os.name != "nt" and "NO_COLOR" not in os.environ
    print(f"\033[{style}m{s}\033[0m" if color and style else s)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("buoc", choices=["tong", "doi_chieu", "dinh_dang", "thong_ke", "tat_ca"],
                        nargs="?", default="tat_ca")
    mode = parser.parse_args().buoc
    inputs = {r["image_id"]:r for r in map(json.loads, SAMPLE.read_text(encoding="utf-8").splitlines())}
    results = run(SAMPLE, OUT/"mau_da_kiem_tra.jsonl", REF)
    rows = {r["image_id"]:r for r in results}
    if mode in ("tong", "tat_ca"):
        key = "mcocr_public_145013idjei.jpg"
        r = rows[key]
        c = r["doi_chieu"][0]
        line(key, 34)
        for t in inputs[key]["text"].splitlines():
            if t.startswith("Tổng"):
                line("  " + t)
        line(f"Đã trích      {fmt(c['ghi_nhan']):>9} đ     Đối chiếu   {fmt(c['doi_chieu']):>8} đ")
        line(f"Chênh lệch    {fmt(c['chenh_lech']):>9} đ     {r['trang_thai']}", 31)
        line("Cảnh báo      " + ", ".join(r["canh_bao"]), 31)
    if mode in ("doi_chieu", "tat_ca"):
        key = "mcocr_public_145014bwelu.jpg"
        money = ocr_fields(inputs[key]["text"])[0]
        r = rows[key]
        paid = next(iter(money["tien_khach_dua"]))
        change = next(iter(money["tien_tra_lai"]))
        line(key, 34)
        line(f"  {fmt(paid)} − {fmt(change)} = {fmt(r['tong_tien'])} đ     {r['trang_thai']}", 32)
        line("Ca    Phép kiểm tra       Ghi nhận    Tính lại        Lệch", 34)
        for k in ("G09","L06","L07"):
            for c in rows[k]["doi_chieu"]:
                if c["phep"] == "dong_hang" and c["chenh_lech"] == 0:
                    continue
                if k == "L06" and c["phep"]=="thanh_toan":
                    continue
                name = {"tong_dong":("Tổng sau giảm" if k=="G09" else "Tổng dòng hàng"),"thanh_toan":"Thanh toán",
                        "dong_hang":f"Dòng {c.get('dong')}"}[c["phep"]]
                line(f"{k:6}{name:16}{fmt(c['ghi_nhan']):>12}{fmt(c['doi_chieu']):>12}{fmt(c['chenh_lech']):>12}",
                     31 if c["chenh_lech"] else 32)
    if mode in ("dinh_dang","tat_ca"):
        line("Mẫu   Đầu vào          Kết quả          Cảnh báo",34)
        for k,kind in [("G09","ngay_lap"),("M01","ngay_lap"),("mcocr_public_145013hfxkr.jpg","ngay_lap"),
                       ("M03","ngay_lap"),("G10","ma_so_thue"),("M01","ma_so_thue"),("M02","ma_so_thue")]:
            r = rows[k]
            value = r["goc"][kind]
            if kind == "ma_so_thue" and not value:
                value = r["goc"]["mst_tu_ocr"][0]
            flag = next((s for s in r["canh_bao"] if ("ngay" if kind=="ngay_lap" else "mst") in s),"—")
            label = "OCR" if k.startswith("mcocr_") else k
            line(f"{label:6}{value:17}{fmt(r[kind]):17}{flag}", 31 if flag != "—" else 0)
    if mode in ("thong_ke","tat_ca"):
        saved = OUT/"kiem_tra_193.jsonl"
        if not saved.is_file():
            line("Chưa có kết quả của tập 193 hóa đơn.")
            return
        rs = list(map(json.loads, saved.read_text(encoding="utf-8").splitlines()))
        s = summary(rs)
        line(f"Tập kiểm thử MC-OCR     {s['so_ban_ghi']} bản ghi",34)
        for k,n in s["trang_thai"].items():
            line(f"  {k:23}{n:3}    {100*n/s['so_ban_ghi']:5.1f}%".replace(".",","))
        line(f"Tổng tiền từ mục 2.3.3     {s['tong_dau_vao']:3}")
        line(f"Bổ sung từ nhãn OCR        {s['tong_tu_nhan']:3}")
        line(f"Đối chiếu được thanh toán  {s['kiem_tra_thanh_toan']:3}")


if __name__ == "__main__":
    main()
