"""Mục 2.3.4 — chuẩn hóa và kiểm tra chứng từ. Chỉ dùng thư viện chuẩn."""
from __future__ import annotations

import argparse
import json
import re
import unicodedata
from collections import Counter
from datetime import date
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

# Chỉ bỏ dấu trên nhãn, không dùng thao tác này để thay chữ bằng số.
def fold(s):
    text = unicodedata.normalize("NFD", s.lower().replace("đ", "d"))
    return " ".join("".join(c for c in text if not unicodedata.combining(c)).split())


def missing(value):
    return value is None or isinstance(value, str) and not value.strip()


def vnd(value):
    """Số tiền VND không âm. Chấp nhận một kiểu phân tách nghìn trong mỗi số."""
    if type(value) is int:
        return value if 0 <= value < 10**18 else None
    if not isinstance(value, str):
        return None
    s = " ".join(value.strip().lower().split())
    s = re.sub(r"^(?:vnd|vnđ|đ|₫)\s*", "", s)
    s = re.sub(r"\s*(?:vnd|vnđ|đ|₫|đồng|dong|d)$", "", s)
    if re.fullmatch(r"[0-9]{1,3}([., ])[0-9]{3}(?:\1[0-9]{3})*", s):
        s = re.sub(r"[., ]", "", s)
    return int(s) if re.fullmatch(r"[0-9]{1,18}", s) else None


def parse_date(value, as_of):
    if missing(value):
        return None, "thieu_ngay"
    s = fold(str(value))
    m = re.fullmatch(r"([0-9]{1,2})([./-])([0-9]{1,2})\2([0-9]{4})", s)
    words = re.fullmatch(r"ngay ([0-9]{1,2}) thang ([0-9]{1,2}) nam ([0-9]{4})", s)
    try:
        if m:
            dt = date(int(m[4]), int(m[3]), int(m[1]))
        elif words:
            dt = date(int(words[3]), int(words[2]), int(words[1]))
        elif re.fullmatch(r"[0-9]{4}-[0-9]{2}-[0-9]{2}", s):
            dt = date.fromisoformat(s)
        else:
            return None, "sai_dinh_dang_ngay"
    except ValueError:
        return None, "ngay_sai"
    return dt.isoformat(), "ngay_tuong_lai" if dt > as_of else None


def tax_code(value):
    """Kiểm tra hình thức theo các dạng trong bộ mẫu. Giữ số 0 ở đầu."""
    if not isinstance(value, str):
        return None
    s = re.sub(r"\s+", "", value).replace("–", "-").replace("‑", "-")
    m = re.fullmatch(r"([0-9]{10})(?:-?([0-9]{3}))?", s)
    if not m:
        return None
    return m[1] + ("-" + m[2] if m[2] else "")


def ocr_fields(text):
    """Chỉ dùng dòng có nhãn, không lấy chuỗi số bất kỳ làm MST hay tổng."""
    labels = {
        "phai_tra": r"tong (?:so )?thanh toan|(?:tong )?tien thanh toan|tong tien phai (?:t\.toan|thanh toan)",
        "tong": r"tong cong(?: \(da gom vat\))?|tong tien",
        "tien_khach_dua": r"tien khach dua|khach dua|tien mat|khach tra",
        "khach_tra": r"tien khach tra",
        "tien_tra_lai": r"tien tra lai(?: vnd)?|tien thua|tra lai khach|tra khach",
        "thanh_toan_khac": r"vinid",
    }
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    found = {k: set() for k in labels}
    codes = []
    ambiguous = False
    for i, raw in enumerate(lines):
        line = fold(raw).strip(" |+`~")
        after = lines[i+1].strip(" |`") if i+1 < len(lines) else ""
        mst = re.fullmatch(r"(?:mst|ma so thue)\b\s*[:：]?\s*(.*)", line)
        if mst:
            codes.append(mst[1] or (after if re.fullmatch(r"[0-9 -]+", after) else ""))
            continue
        for k, label in labels.items():
            m = re.fullmatch(r"(?:" + label + r")(?=\s|[:：]|$)\s*[:：]?\s*(.*)", line)
            if not m:
                continue
            candidate = m[1] or after
            val = vnd(candidate)
            if val is not None:
                found[k].add(val)
            elif k in ("tien_khach_dua", "thanh_toan_khac") and (k != "thanh_toan_khac" or re.match(r"[0-9]", candidate)):
                # Có nhãn nhưng OCR làm hỏng số. Không lấy tiền đã thanh toán thay cho tiền mặt.
                found[k].add(None)
            elif k in ("phai_tra", "tong") and re.match(r"(?:vnd\s*)?[0-9]", candidate):
                ambiguous = True
            break
    return found, codes, ambiguous


def quantity(v):
    try:
        s = str(v).strip().replace(",", ".")
        if re.fullmatch(r"[0-9]{1,9}(?:\.[0-9]{1,6})?", s):
            return Decimal(s)
    except (ValueError, InvalidOperation):
        pass
    return None


def validate_invoice(fields, ocr_text="", as_of=None):
    """Không sửa đối tượng đầu vào. Dữ liệu có cấu trúc được ưu tiên."""
    ref = as_of or date.today()
    flags = set(fields.get("canh_bao") or [])
    comparisons = []
    kind = fields.get("loai_bieu_mau", fields.get("loai"))
    number = fields.get("so_chung_tu", fields.get("so"))
    raw_date = fields.get("ngay_lap", fields.get("ngay"))
    raw_total = fields.get("tong_tien", fields.get("tong"))
    raw_tax = fields.get("ma_so_thue", fields.get("mst"))
    out_date, err = parse_date(raw_date, ref)
    if err:
        flags.add(err)
    evidence, codes, ambiguous = ocr_fields(ocr_text)
    tax = None
    ocr_tax_codes = codes.copy()
    if not missing(raw_tax):
        codes.append(raw_tax)
    if codes:
        parsed = {tax_code(x) for x in codes}
        if None in parsed:
            flags.add("mst_sai_dinh_dang")
        elif len(parsed) > 1:
            flags.add("mst_khong_thong_nhat")
        else:
            tax = parsed.pop()
    elif fields.get("bat_buoc_mst") is True:
        flags.add("thieu_mst")

    def compare(name, observed, expected, error, line=None):
        delta = observed - expected
        check = dict(phep=name, ghi_nhan=observed, doi_chieu=expected, chenh_lech=delta)
        if line is not None:
            check["dong"] = line
        comparisons.append(check)
        if delta:
            flags.add(error)

    applicable = fold(str(kind)).replace("_", " ") != "phieu xuat kho" or not missing(raw_total)
    currency = str(fields.get("don_vi_tien") or "VND").upper()
    supported = currency in ("VND", "VNĐ", "Đ", "₫")
    total = vnd(raw_total) if supported else None
    source = "trich_xuat" if total is not None else None
    if not supported:
        flags.add("ngoai_pham_vi_vnd")
    elif applicable:
        if ambiguous:
            flags.add("dong_tong_mo_ho")
        candidates = evidence["phai_tra"] or evidence["tong"]
        if len(candidates) > 1:
            flags.add("nhieu_tong_tien")
        if not missing(raw_total) and total is None:
            flags.add("tong_sai_dinh_dang")
        elif total is None:
            if len(candidates) == 1 and not ambiguous:
                total = next(iter(candidates))
                source = "nhan_ocr"
            else:
                flags.add("thieu_tong_tien")
        elif len(candidates) == 1:
            printed = next(iter(candidates))
            if total != printed:
                compare("nhan_thanh_toan", total, printed, "lech_nhan_tong")
        if total == 0:
            flags.add("tong_bang_0")

    def amount(key, default=None):
        value = fields.get(key)
        if not missing(value):
            result = vnd(value)
            if result is None:
                flags.add("sai_" + key)
            return result
        if key in fields:  # null tường minh nghĩa là chưa biết
            return None
        choices = evidence.get(key, set())
        if None in choices:
            flags.add("sai_" + key)
            return None
        if len(choices) > 1:
            flags.add("nhieu_" + key)
            return None
        return next(iter(choices), default)

    if supported and applicable:
        items = fields.get("mat_hang") or []
        subtotal = 0
        complete = fields.get("du_dong_hang") is True and bool(items)
        for i, item in enumerate(items, 1):
            q = quantity(item.get("so_luong"))
            price, line_sum = vnd(item.get("don_gia")), vnd(item.get("thanh_tien"))
            if line_sum is None:
                complete = False
                flags.add("thieu_thanh_tien")
            else:
                subtotal += line_sum
                if q is not None and price is not None:
                    expected = int((q * price).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
                    compare("dong_hang", line_sum, expected, "lech_dong_hang", i)
                else:
                    flags.add("thieu_so_luong_hoac_don_gia")
        if complete and total is not None:
            discount = amount("chiet_khau", 0)
            vat = amount("tien_thue", 0)
            if fields.get("da_gom_thue") is True:
                vat = 0
            elif (vat not in (None, 0) and fields.get("da_gom_thue") is not False):
                vat = None
            if discount is None or vat is None:
                flags.add("chua_ro_dieu_chinh")
            else:
                compare("tong_dong", total, subtotal - discount + vat, "lech_tong_dong")
        paid, change = amount("tien_khach_dua"), amount("tien_tra_lai")
        extra = amount("thanh_toan_khac", 0)
        # Khi đã có tiền mặt hoặc điểm, không cộng thêm dòng tổng tiền khách trả.
        if "tien_khach_dua" not in fields and not evidence["tien_khach_dua"] and extra == 0:
            paid = amount("khach_tra")
        if None not in (total, paid, change, extra):
            compare("thanh_toan", total, paid + extra - change, "lech_tien_thoi")

    checked_total = any(c["phep"] in ("tong_dong", "thanh_toan") for c in comparisons)
    status = ("CAN_KIEM_TRA" if flags else "KHONG_AP_DUNG" if not applicable
              else "KHOP" if checked_total else "CHUA_DOI_CHIEU")
    return dict(image_id=fields.get("image_id"), loai_bieu_mau=kind, so_chung_tu=number,
                ngay_lap=out_date, tong_tien=total, don_vi_tien=currency, ma_so_thue=tax,
                goc=dict(ngay_lap=raw_date, tong_tien=raw_total, ma_so_thue=raw_tax,
                         mst_tu_ocr=ocr_tax_codes),
                nguon_tong=source, doi_chieu=comparisons, canh_bao=sorted(flags),
                trang_thai=status)


def process(row, ref):
    text = row.get("text") or "\n".join(x["text"] for x in row.get("lines", []))
    fields = dict(row.get("fields", row))
    if ("text" in row or "lines" in row) and "fields" not in row and not any(
        k in row for k in ("tong_tien", "tong", "ngay_lap", "ngay", "loai_bieu_mau", "loai")
    ):
        if __package__:
            from .extract import extract_information
        else:
            from extract import extract_information
        fields.update(extract_information(text))
    if "image_id" in row:
        fields["image_id"] = row["image_id"]
    if row.get("status", "ok") != "ok":
        fields["canh_bao"] = list(fields.get("canh_bao") or []) + ["loi_ocr"]
    return validate_invoice(fields, text, ref)


def summary(rows):
    return {
        "so_ban_ghi": len(rows),
        "ngay_dau_vao": sum(not missing(r["goc"]["ngay_lap"]) for r in rows),
        "ngay_chuan_hoa": sum(r["ngay_lap"] is not None for r in rows),
        "tong_dau_vao": sum(not missing(r["goc"]["tong_tien"]) for r in rows),
        "tong_tu_nhan": sum(r["nguon_tong"] == "nhan_ocr" for r in rows),
        "tong_dau_ra": sum(r["tong_tien"] is not None for r in rows),
        "mst_dung_mau": sum(r["ma_so_thue"] is not None for r in rows),
        "trang_thai": dict(Counter(r["trang_thai"] for r in rows)),
        "canh_bao": dict(Counter(f for r in rows for f in r["canh_bao"])),
        "kiem_tra_thanh_toan": sum(any(c["phep"]=="thanh_toan" for c in r["doi_chieu"]) for r in rows)
    }


def run(src, dst, ref):
    if src.resolve() == dst.resolve():
        raise ValueError("Chọn tệp kết quả khác tệp đầu vào.")
    rows = []
    with src.open(encoding="utf-8-sig") as f:
        for i, line in enumerate(f, 1):
            if line.strip():
                try:
                    rows.append(process(json.loads(line), ref))
                except Exception as exc:
                    raise ValueError(f"Lỗi ở dòng {i} của {src.name}: {exc}") from exc
    dst.parent.mkdir(parents=True, exist_ok=True)
    dst.write_text("".join(json.dumps(x, ensure_ascii=False)+"\n" for x in rows), encoding="utf-8")
    return rows


if __name__ == "__main__":
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("input", type=Path, help="JSONL của mục 2.3.2 hoặc 2.3.3")
    cli.add_argument("-o", "--output", type=Path, default=Path("results/kiem_tra.jsonl"))
    cli.add_argument("--as-of", type=date.fromisoformat, default=date.today(), help="Ngày đối chiếu YYYY-MM-DD")
    args = cli.parse_args()
    report = summary(run(args.input, args.output, args.as_of))
    print(json.dumps(report, ensure_ascii=False, indent=2))
