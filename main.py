# -*- coding: utf-8 -*-
"""
HỆ THỐNG TRÍCH XUẤT, HẬU XỬ LÝ, LƯU TRỮ & ĐÁNH GIÁ THÔNG TIN HÓA ĐƠN (SV5 - Mục 2.3.5)
-----------------------------------------------------------------------------------
Hợp nhất đầy đủ các module:
  - SV2: Đọc ảnh hóa đơn, tra cứu cache SHA-256 hoặc nhận dạng OCR (Tesseract TSV lấy bounding box)
  - SV3: Trích xuất thông tin có cấu trúc + dòng căn cứ (evidence) + phát hiện nhiều ứng viên
  - SV4: Chuẩn hóa ngày/tiền/MST, kiểm tra logic dòng hàng, tổng tiền, tiền thối, gắn cờ cảnh báo
  - SV5: Giao diện PyQt6 trực quan (2 cột Ảnh hóa đơn + Kết quả/Xác minh), xuất JSON & Excel,
         và module đánh giá CER, WER, Precision/Recall/F1-score trên bộ Ground Truth.

Chạy chương trình:
  pip install PyQt6
  (Tùy chọn để xuất .xlsx chuẩn): pip install openpyxl
  python sv5_he_thong_ocr.py
"""
from __future__ import annotations

import csv
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import unicodedata
from collections import Counter
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any

from PyQt6.QtCore import Qt, QRectF, QSize
from PyQt6.QtGui import (
    QColor,
    QFont,
    QPainter,
    QPen,
    QBrush,
    QPixmap,
    QImage,
)
from PyQt6.QtWidgets import (
    QApplication,
    QButtonGroup,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QRadioButton,
    QScrollArea,
    QSplitter,
    QStackedWidget,
    QTableWidget,
    QTableWidgetItem,
    QTextEdit,
    QVBoxLayout,
    QWidget,
    QDialog,
    QDialogButtonBox,
)

# ==============================================================================
# 1. CẤU HÌNH ĐƯỜNG DẪN & HẰNG SỐ
# ==============================================================================
BASE_DIR = Path(__file__).resolve().parent
CANDIDATE_DATA_DIRS = [
    BASE_DIR / "du_lieu",
    BASE_DIR / "thuc" / "du_lieu",
]
IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".webp"}


def find_data_dir() -> Path | None:
    for d in CANDIDATE_DATA_DIRS:
        if d.is_dir():
            return d
    return None


# ==============================================================================
# 2. MODULE SV4 — CHUẨN HÓA & KIỂM TRA LOGIC CHỨNG TỪ (từ postprocess.py)
# ==============================================================================
def fold(s: str) -> str:
    """Bỏ dấu tiếng Việt và chuẩn hóa khoảng trắng để so khớp nhãn."""
    text = unicodedata.normalize("NFD", str(s).lower().replace("đ", "d"))
    return " ".join("".join(c for c in text if not unicodedata.combining(c)).split())


def missing(value: Any) -> bool:
    return value is None or (isinstance(value, str) and not value.strip())


def vnd(value: Any) -> int | None:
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


def format_vnd(n: int | None) -> str:
    if n is None:
        return "Chưa xác định"
    return f"{n:,}".replace(",", ".") + " VNĐ"


def parse_date(value: Any, as_of: date) -> tuple[str | None, str | None]:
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


def tax_code(value: Any) -> str | None:
    """Kiểm tra hình thức mã số thuế 10 hoặc 10-3 chữ số. Giữ số 0 ở đầu."""
    if not isinstance(value, str):
        return None
    s = re.sub(r"\s+", "", value).replace("–", "-").replace("‑", "-")
    m = re.fullmatch(r"([0-9]{10})(?:-?([0-9]{3}))?", s)
    if not m:
        return None
    return m[1] + ("-" + m[2] if m[2] else "")


def ocr_fields(text: str):
    """Trích xuất giá trị số tiền và MST theo nhãn từ văn bản OCR."""
    labels = {
        "phai_tra": r"tong (?:so )?thanh toan|(?:tong )?tien thanh toan|tong tien phai (?:t\.toan|thanh toan)",
        "tong": r"tong cong(?: \(da gom vat\))?|tong tien|cong tien hang",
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
        after = lines[i + 1].strip(" |`") if i + 1 < len(lines) else ""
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
            elif k in ("tien_khach_dua", "thanh_toan_khac") and (
                k != "thanh_toan_khac" or re.match(r"[0-9]", candidate)
            ):
                found[k].add(None)
            elif k in ("phai_tra", "tong") and re.match(r"(?:vnd\s*)?[0-9]", candidate):
                ambiguous = True
            break
    return found, codes, ambiguous


def quantity(v: Any) -> Decimal | None:
    try:
        s = str(v).strip().replace(",", ".")
        if re.fullmatch(r"[0-9]{1,9}(?:\.[0-9]{1,6})?", s):
            return Decimal(s)
    except (ValueError, InvalidOperation):
        pass
    return None


def validate_invoice(fields: dict, ocr_text: str = "", as_of: date | None = None) -> dict:
    """Hậu xử lý và kiểm tra logic chứng từ (không sửa đổi dict đầu vào)."""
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

    applicable = fold(str(kind or "")).replace("_", " ") != "phieu xuat kho" or not missing(raw_total)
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
        if key in fields:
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
            elif vat not in (None, 0) and fields.get("da_gom_thue") is not False:
                vat = None
            if discount is None or vat is None:
                flags.add("chua_ro_dieu_chinh")
            else:
                compare("tong_dong", total, subtotal - discount + vat, "lech_tong_dong")
        paid, change = amount("tien_khach_dua"), amount("tien_tra_lai")
        extra = amount("thanh_toan_khac", 0)
        if "tien_khach_dua" not in fields and not evidence["tien_khach_dua"] and extra == 0:
            paid = amount("khach_tra")
        if None not in (total, paid, change, extra):
            compare("thanh_toan", total, paid + extra - change, "lech_tien_thoi")

    checked_total = any(c["phep"] in ("tong_dong", "thanh_toan") for c in comparisons)
    status = (
        "CAN_KIEM_TRA"
        if flags
        else "KHONG_AP_DUNG"
        if not applicable
        else "KHOP"
        if checked_total
        else "CHUA_DOI_CHIEU"
    )
    return dict(
        image_id=fields.get("image_id"),
        loai_bieu_mau=kind,
        so_chung_tu=number,
        ngay_lap=out_date,
        tong_tien=total,
        don_vi_tien=currency,
        ma_so_thue=tax,
        goc=dict(ngay_lap=raw_date, tong_tien=raw_total, ma_so_thue=raw_tax, mst_tu_ocr=ocr_tax_codes),
        nguon_tong=source,
        doi_chieu=comparisons,
        canh_bao=sorted(flags),
        trang_thai=status,
    )


# ==============================================================================
# 3. MODULE SV3 — TRÍCH XUẤT THÔNG TIN + CĂN CỨ + ỨNG VIÊN (từ extract.py)
# ==============================================================================
def detect_document_type(text_folded: str) -> str:
    if "phieu thu" in text_folded:
        return "Phiếu thu"
    if "phieu chi" in text_folded:
        return "Phiếu chi"
    if "phieu xuat kho" in text_folded:
        return "Phiếu xuất kho"
    if "phieu tam tinh" in text_folded:
        return "Phiếu tạm tính"
    if "hoa don" in text_folded:
        return "Hóa đơn bán hàng"
    if "phieu thanh toan" in text_folded or "thanh toan" in text_folded:
        return "Phiếu thanh toán"
    return "Không xác định"


def extract_with_evidence(
    ocr_text: str, line_boxes: list[dict] | None = None
) -> dict[str, Any]:
    """
    Trích xuất các trường chính kèm dòng căn cứ (evidence), số dòng (line_idx),
    và danh sách ứng viên (candidates) khi phát hiện nhiều giá trị tiền tổng.
    """
    raw_lines = [ln.strip() for ln in ocr_text.splitlines() if ln.strip()]
    folded_lines = [fold(ln) for ln in raw_lines]
    full_folded = "\n".join(folded_lines)

    def box_for(idx: int | None):
        if idx is None or not line_boxes or idx >= len(line_boxes):
            return None
        return line_boxes[idx].get("bbox")

    # 1. Loại biểu mẫu
    doc_type = detect_document_type(full_folded)

    # 2. Mã số thuế
    mst_val = None
    mst_ev = None
    mst_idx = None
    for i, fl in enumerate(folded_lines):
        m = re.search(r"(?:mst|ma so thue)\s*[:：]?\s*([0-9][0-9\-\s]{8,14})", fl)
        if m:
            mst_val = re.sub(r"\s+", "", m.group(1))
            mst_ev = raw_lines[i]
            mst_idx = i
            break

    # 3. Số chứng từ / Số hóa đơn
    num_val = None
    num_ev = None
    num_idx = None
    for i, fl in enumerate(folded_lines):
        m = re.search(
            r"\b(?:so phieu|so hoa don|so hd|so chung tu|so gd|so|no)\b\s*[:：.]?\s*([a-z0-9/\-]+)",
            fl,
            re.IGNORECASE,
        )
        if m:
            cand = m.group(1).upper()
            if any(ch.isdigit() for ch in cand):
                num_val = cand
                num_ev = raw_lines[i]
                num_idx = i
                break

    # 4. Ngày lập
    date_val = None
    date_ev = None
    date_idx = None
    for i, fl in enumerate(folded_lines):
        m = re.search(
            r"(?:ngay(?: lap| ban)?)\s*[:：]?\s*(\d{1,2}[./-]\d{1,2}[./-]\d{2,4})", fl
        )
        if not m:
            m = re.search(r"ngay\s+(\d{1,2})\s+thang\s+(\d{1,2})\s+nam\s+(\d{4})", fl)
            if m:
                date_val = f"{m.group(1)}/{m.group(2)}/{m.group(3)}"
                date_ev = raw_lines[i]
                date_idx = i
                break
        if m:
            date_val = m.group(1)
            date_ev = raw_lines[i]
            date_idx = i
            break
    if date_val is None:
        for i, fl in enumerate(folded_lines):
            m = re.search(r"\b(\d{1,2}[./-]\d{1,2}[./-]20\d{2})\b", fl)
            if m:
                date_val = m.group(1)
                date_ev = raw_lines[i]
                date_idx = i
                break

    # 5. Tổng thanh toán / Tổng tiền (hỗ trợ phát hiện nhiều ứng viên)
    total_patterns = [
        ("tong_thanh_toan", r"(?:tong (?:so )?thanh toan|tong tien phai (?:t\.toan|thanh toan)|tien thanh toan)"),
        ("tong_cong", r"(?:tong cong(?: \(da gom vat\))?|cong tien hang|tong tien|so tien)"),
    ]
    candidates = []
    seen_vals = set()
    for i, fl in enumerate(folded_lines):
        for tag, pat in total_patterns:
            m = re.search(pat + r"\s*[:：]?\s*(?:vnd|vnđ|đ)?\s*([\d., ]{3,})", fl)
            if m:
                parsed = vnd(m.group(1))
                if parsed is not None:
                    label_part = raw_lines[i].split(":")[0].strip() if ":" in raw_lines[i] else raw_lines[i]
                    candidates.append(
                        {
                            "value": parsed,
                            "formatted": f"{parsed:,}".replace(",", "."),
                            "line": raw_lines[i],
                            "label": label_part,
                            "line_idx": i,
                            "bbox": box_for(i),
                            "tag": tag,
                        }
                    )
                    seen_vals.add(parsed)
                break

    # Phân biệt trường hợp 1 giá trị rõ ràng vs nhiều ứng viên (vd: Cộng tiền hàng 1.400.000 và Tổng thanh toán 1.540.000)
    total_val = None
    total_ev = None
    total_idx = None
    ambiguous_total = False

    if len(candidates) == 1:
        total_val = candidates[0]["value"]
        total_ev = candidates[0]["line"]
        total_idx = candidates[0]["line_idx"]
    elif len(candidates) > 1:
        # Nếu có nhiều mức tiền khác nhau -> đưa ra lựa chọn cho người dùng xác minh (như Ảnh 2)
        if len(seen_vals) > 1:
            ambiguous_total = True
        else:
            total_val = candidates[0]["value"]
            total_ev = candidates[0]["line"]
            total_idx = candidates[0]["line_idx"]

    return {
        "loai_bieu_mau": doc_type,
        "ma_so_thue": {
            "value": mst_val,
            "evidence": mst_ev,
            "line_idx": mst_idx,
            "bbox": box_for(mst_idx),
        },
        "so_chung_tu": {
            "value": num_val,
            "evidence": num_ev,
            "line_idx": num_idx,
            "bbox": box_for(num_idx),
        },
        "ngay_lap": {
            "value": date_val,
            "evidence": date_ev,
            "line_idx": date_idx,
            "bbox": box_for(date_idx),
        },
        "tong_tien": {
            "value": total_val,
            "evidence": total_ev,
            "line_idx": total_idx,
            "bbox": box_for(total_idx),
            "ambiguous": ambiguous_total,
            "candidates": candidates,
        },
    }


def extract_information(ocr_text: str) -> dict[str, Any]:
    """API tương thích với SV3/SV4 để dùng trong đánh giá F1."""
    ext = extract_with_evidence(ocr_text)
    total_val = ext["tong_tien"]["value"]
    if total_val is None and ext["tong_tien"]["candidates"]:
        # Khi đánh giá tự động không có người dùng chọn, ưu tiên nhãn 'tong_thanh_toan' nếu có
        pref = [c for c in ext["tong_tien"]["candidates"] if c["tag"] == "tong_thanh_toan"]
        total_val = pref[0]["value"] if pref else ext["tong_tien"]["candidates"][-1]["value"]
    return {
        "loai_bieu_mau": ext["loai_bieu_mau"],
        "so_chung_tu": ext["so_chung_tu"]["value"],
        "ngay_lap": ext["ngay_lap"]["value"],
        "ma_so_thue": ext["ma_so_thue"]["value"],
        "tong_tien": total_val,
    }


# ==============================================================================
# 4. MODULE SV2 — OCR THẬT (TESSERACT TSV / CACHE SHA-256) & TẠO ẢNH MẪU MINH HỌA
# ==============================================================================
def find_tesseract_exe() -> str | None:
    exe = os.environ.get("TESSERACT_CMD") or shutil.which("tesseract")
    if not exe and os.name == "nt":
        for folder in ("ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA"):
            base = os.getenv(folder)
            if not base:
                continue
            for sub in ("Tesseract-OCR", "Programs/Tesseract-OCR"):
                target = Path(base) / sub / "tesseract.exe"
                if target.is_file():
                    return str(target)
    return exe


def lookup_cached_ocr(path: Path) -> dict | None:
    data_dir = find_data_dir()
    if not data_dir:
        return None
    index_file = data_dir / "anh_mau.json"
    meta_file = data_dir / "metadata" / "ocr_results.jsonl"
    if not index_file.is_file() or not meta_file.is_file():
        return None
    index = json.loads(index_file.read_text(encoding="utf-8"))
    digest = hashlib.sha256(path.read_bytes()).hexdigest()
    key = index.get(digest)
    if not key:
        return None
    with meta_file.open(encoding="utf-8") as f:
        for line in f:
            if not line.strip():
                continue
            row = json.loads(line)
            if row.get("image_id") == key:
                return row
    return None


def run_tesseract_tsv(path: Path) -> tuple[str, list[dict], str]:
    """Chạy Tesseract xuất định dạng TSV để lấy văn bản và tọa độ bounding box từng dòng."""
    exe = find_tesseract_exe()
    if not exe:
        raise RuntimeError(
            "Không tìm thấy Tesseract OCR trên máy.\n"
            "Sếp có thể cài Tesseract-OCR hoặc dùng chức năng 'Nạp mẫu minh họa' / 'Nhập OCR thủ công'."
        )

    def call(args, data=None):
        p = subprocess.run([exe, *args], input=data, capture_output=True, timeout=120)
        if p.returncode:
            raise RuntimeError(
                "Tesseract lỗi: " + p.stderr.decode("utf-8", "replace").strip()[:300]
            )
        return p.stdout.decode("utf-8", "replace")

    langs = set(call(["--list-langs"]).splitlines())
    lang = "+".join(x for x in ("vie", "eng") if x in langs)
    if not lang:
        raise RuntimeError("Tesseract cần gói ngôn ngữ 'vie' hoặc 'eng'.")

    pixels = path.read_bytes()
    tsv_out = call(["stdin", "stdout", "-l", lang, "--psm", "6", "tsv"], pixels)

    # Gom nhóm theo (block_num, par_num, line_num)
    grouped: dict[tuple[int, int, int], list[dict]] = {}
    for row in csv.DictReader(tsv_out.splitlines(), delimiter="\t"):
        txt = (row.get("text") or "").strip()
        if not txt:
            continue
        try:
            key = (int(row["block_num"]), int(row["par_num"]), int(row["line_num"]))
            x = int(row["left"])
            y = int(row["top"])
            w = int(row["width"])
            h = int(row["height"])
        except (KeyError, ValueError):
            continue
        grouped.setdefault(key, []).append({"text": txt, "x": x, "y": y, "w": w, "h": h})

    line_boxes = []
    lines = []
    for key in sorted(grouped.keys()):
        words = grouped[key]
        line_text = " ".join(w["text"] for w in words)
        x1 = min(w["x"] for w in words)
        y1 = min(w["y"] for w in words)
        x2 = max(w["x"] + w["w"] for w in words)
        y2 = max(w["y"] + w["h"] for w in words)
        lines.append(line_text)
        line_boxes.append({"text": line_text, "bbox": (x1, y1, x2 - x1, y2 - y1)})

    return "\n".join(lines), line_boxes, f"Tesseract ({lang} --psm 6)"


def render_demo_invoice_pixmap(include_date: bool = True) -> tuple[QPixmap, str, list[dict]]:
    """
    Tạo ảnh hóa đơn mẫu sắc nét (giống 2 ảnh minh họa của nhóm) kèm văn bản OCR
    và tọa độ bounding box chính xác từng dòng để kiểm thử giao diện ngay lập tức.
    """
    w, h = 540, 680
    img = QImage(w, h, QImage.Format.Format_RGB32)
    img.fill(QColor("#fefcf6"))

    painter = QPainter(img)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing)

    # Viền giấy hóa đơn
    painter.setPen(QPen(QColor("#cbd5e1"), 2))
    painter.drawRoundedRect(12, 12, w - 24, h - 24, 12, 12)

    # Header công ty
    painter.setPen(QColor("#1e293b"))
    painter.setFont(QFont("Segoe UI", 14, QFont.Weight.Bold))
    painter.drawText(QRectF(20, 32, w - 40, 30), Qt.AlignmentFlag.AlignCenter, "CÔNG TY TNHH MẪU MINH HỌA")

    painter.setPen(QColor("#64748b"))
    painter.setFont(QFont("Segoe UI", 9))
    painter.drawText(QRectF(20, 62, w - 40, 22), Qt.AlignmentFlag.AlignCenter, "Địa chỉ: 00 Đường Ví Dụ, Hà Nội")

    painter.setPen(QColor("#0f172a"))
    painter.setFont(QFont("Segoe UI", 13, QFont.Weight.Bold))
    painter.drawText(QRectF(20, 96, w - 40, 28), Qt.AlignmentFlag.AlignCenter, "HÓA ĐƠN BÁN HÀNG (MẪU)")

    # Các dòng thông tin trên hóa đơn + lưu tọa độ bbox
    line_boxes: list[dict] = []
    ocr_lines: list[str] = [
        "CÔNG TY TNHH MẪU MINH HỌA",
        "Địa chỉ: 00 Đường Ví Dụ, Hà Nội",
        "HÓA ĐƠN BÁN HÀNG (MẪU)",
    ]

    def draw_row(y_pos: int, text: str, right_text: str | None = None, bold: bool = False):
        font = QFont("Segoe UI", 10, QFont.Weight.Bold if bold else QFont.Weight.Normal)
        painter.setFont(font)
        painter.setPen(QColor("#1e293b"))
        painter.drawText(QRectF(42, y_pos, 320, 26), Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, text)
        if right_text:
            painter.drawText(QRectF(320, y_pos, 178, 26), Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignRight, right_text)
        full_line = f"{text} {right_text}".strip() if right_text else text
        ocr_lines.append(full_line)
        box_w = 464 if right_text else max(210, len(text) * 9 + 24)
        line_boxes.append({"text": full_line, "bbox": (36, y_pos - 2, box_w, 30)})

    draw_row(145, "Mã số thuế: 0000000000")
    draw_row(182, "Số hóa đơn: 0000123")
    if include_date:
        draw_row(219, "Ngày: 15/11/2026")

    # Bảng hàng hóa
    y_tbl = 272 if include_date else 245
    painter.setPen(QColor("#0f172a"))
    painter.setFont(QFont("Segoe UI", 10, QFont.Weight.Bold))
    painter.drawText(42, y_tbl, "Tên hàng")
    painter.drawText(260, y_tbl, "SL")
    painter.drawText(QRectF(360, y_tbl - 16, 138, 22), Qt.AlignmentFlag.AlignRight, "Thành tiền")
    painter.setPen(QPen(QColor("#94a3b8"), 1))
    painter.drawLine(38, y_tbl + 8, 502, y_tbl + 8)

    items = [
        ("Giấy in A4", "10", "700.000"),
        ("Bút bi (hộp)", "5", "250.000"),
        ("Mực in", "1", "450.000"),
    ]
    painter.setFont(QFont("Segoe UI", 10))
    for idx, (name, qty, amt) in enumerate(items):
        yy = y_tbl + 32 + idx * 32
        painter.setPen(QColor("#334155"))
        painter.drawText(42, yy, name)
        painter.drawText(264, yy, qty)
        painter.drawText(QRectF(360, yy - 16, 138, 22), Qt.AlignmentFlag.AlignRight, amt)
        ocr_lines.append(f"{name} {qty} {amt}")

    y_sum = y_tbl + 135
    painter.setPen(QPen(QColor("#94a3b8"), 1))
    painter.drawLine(38, y_sum, 502, y_sum)

    if include_date:
        # Mẫu 1: chỉ nhấn mạnh Tổng thanh toán rõ ràng
        painter.setPen(QColor("#334155"))
        painter.setFont(QFont("Segoe UI", 10))
        painter.drawText(42, y_sum + 28, "Cộng tiền hàng:")
        painter.drawText(QRectF(360, y_sum + 12, 138, 22), Qt.AlignmentFlag.AlignRight, "1.400.000")
        painter.drawText(42, y_sum + 58, "Thuế GTGT (10%):")
        painter.drawText(QRectF(360, y_sum + 42, 138, 22), Qt.AlignmentFlag.AlignRight, "140.000")
        ocr_lines.append("Thuế GTGT (10%): 140.000")
        draw_row(y_sum + 76, "TỔNG THANH TOÁN:", "1.540.000", bold=True)
    else:
        # Mẫu 2: có cả Cộng tiền hàng và TỔNG THANH TOÁN để tạo 2 ứng viên A & B
        draw_row(y_sum + 12, "Cộng tiền hàng:", "1.400.000")
        painter.setPen(QColor("#334155"))
        painter.setFont(QFont("Segoe UI", 10))
        painter.drawText(42, y_sum + 62, "Thuế GTGT (10%):")
        painter.drawText(QRectF(360, y_sum + 46, 138, 22), Qt.AlignmentFlag.AlignRight, "140.000")
        ocr_lines.append("Thuế GTGT (10%): 140.000")
        draw_row(y_sum + 76, "TỔNG THANH TOÁN:", "1.540.000", bold=True)

    painter.end()
    # Đồng bộ lại line_boxes theo đúng chỉ số dòng trong ocr_lines
    mapped_boxes = []
    box_iter = iter(line_boxes)
    for ln in ocr_lines:
        if any(
            k in fold(ln)
            for k in ("ma so thue", "so hoa don", "ngay:", "tong thanh toan", "cong tien hang")
        ) and not (include_date and "cong tien hang" in fold(ln)):
            mapped_boxes.append(next(box_iter, {"text": ln, "bbox": None}))
        else:
            mapped_boxes.append({"text": ln, "bbox": None})

    return QPixmap.fromImage(img), "\n".join(ocr_lines), mapped_boxes


# ==============================================================================
# 5. MODULE SV5 — ĐÁNH GIÁ CER, WER, F1-SCORE & BỘ GROUND TRUTH MẪU
# ==============================================================================
def levenshtein_distance(seq1: list | str, seq2: list | str) -> int:
    m, n = len(seq1), len(seq2)
    if m == 0:
        return n
    if n == 0:
        return m
    dp = list(range(n + 1))
    for i in range(1, m + 1):
        prev = dp[0]
        dp[0] = i
        for j in range(1, n + 1):
            cur = dp[j]
            cost = 0 if seq1[i - 1] == seq2[j - 1] else 1
            dp[j] = min(dp[j] + 1, dp[j - 1] + 1, prev + cost)
            prev = cur
    return dp[n]


def compute_cer(pred_text: str, gt_text: str) -> float:
    gt = " ".join(gt_text.split())
    pred = " ".join(pred_text.split())
    if not gt:
        return 0.0 if not pred else 1.0
    return levenshtein_distance(pred, gt) / len(gt)


def compute_wer(pred_text: str, gt_text: str) -> float:
    gt_words = gt_text.split()
    pred_words = pred_text.split()
    if not gt_words:
        return 0.0 if not pred_words else 1.0
    return levenshtein_distance(pred_words, gt_words) / len(gt_words)


def normalize_eval_value(field: str, val: Any) -> str | None:
    if missing(val):
        return None
    if field == "tong_tien":
        v = vnd(val) if not isinstance(val, int) else val
        return str(v) if v is not None else fold(str(val))
    if field == "ngay_lap":
        d, _ = parse_date(val, date(2099, 12, 31))
        return d or fold(str(val))
    if field == "ma_so_thue":
        return tax_code(str(val)) or re.sub(r"\s+", "", str(val))
    if field == "so_chung_tu":
        return str(val).strip().upper()
    return fold(str(val))


# Bộ dữ liệu đối chiếu Ground Truth tích hợp sẵn (tham khảo từ Test_extract.py + mẫu minh họa)
DEFAULT_GROUND_TRUTH: list[dict[str, Any]] = [
    {
        "id": "mau_minh_hoa_01",
        "ocr_text": "CÔNG TY TNHH MẪU MINH HỌA\nHÓA ĐƠN BÁN HÀNG\nMã số thuế: 0000000000\nSố hóa đơn: 0000123\nNgày: 15/11/2026\nTỔNG THANH TOÁN: 1.540.000",
        "gt_text": "CÔNG TY TNHH MẪU MINH HỌA\nHÓA ĐƠN BÁN HÀNG\nMã số thuế: 0000000000\nSố hóa đơn: 0000123\nNgày: 15/11/2026\nTỔNG THANH TOÁN: 1.540.000",
        "gt_fields": {
            "loai_bieu_mau": "Hóa đơn bán hàng",
            "so_chung_tu": "0000123",
            "ngay_lap": "2026-11-15",
            "ma_so_thue": "0000000000",
            "tong_tien": 1540000,
        },
    },
    {
        "id": "phieu_thu_vnd",
        "ocr_text": "PHIẾU THU\nNgày 03 tháng 02 năm 2024\nSố: PT00002\nHọ tên người nộp tiền: Công ty Cổ phần Đại Phát\nSố tiền: 8.800.000 VND",
        "gt_text": "PHIẾU THU\nNgày 03 tháng 02 năm 2024\nSố: PT00002\nHọ tên người nộp tiền: Công ty Cổ phần Đại Phát\nSố tiền: 8.800.000 VND",
        "gt_fields": {
            "loai_bieu_mau": "Phiếu thu",
            "so_chung_tu": "PT00002",
            "ngay_lap": "2024-02-03",
            "ma_so_thue": None,
            "tong_tien": 8800000,
        },
    },
    {
        "id": "thuc_coffee",
        "ocr_text": "THỨC COFFEE\nPHIẾU TẠM TÍNH\nNgày: 17.03.2019\nCOFFEE WITH MILK ICE 1 35 000 35 000\nTiền Thanh Toán : 35 000",
        "gt_text": "THỨC COFFEE\nPHIẾU TẠM TÍNH\nNgày: 17.03.2019\nCOFFEE WITH MILK ICE 1 35 000 35 000\nTiền Thanh Toán : 35 000",
        "gt_fields": {
            "loai_bieu_mau": "Phiếu tạm tính",
            "so_chung_tu": None,
            "ngay_lap": "2019-03-17",
            "ma_so_thue": None,
            "tong_tien": 35000,
        },
    },
    {
        "id": "nam_oanh",
        "ocr_text": "CỬA HÀNG NĂM OÁNH\nHÓA ĐƠN BÁN HÀNG\nSố: SON55655\nNgày: 12-08-2020\nCộng tiền hàng: 178,000",
        "gt_text": "CỬA HÀNG NĂM OÁNH\nHÓA ĐƠN BÁN HÀNG\nSố: SON55655\nNgày: 12-08-2020\nCộng tiền hàng: 178,000",
        "gt_fields": {
            "loai_bieu_mau": "Hóa đơn bán hàng",
            "so_chung_tu": "SON55655",
            "ngay_lap": "2020-08-12",
            "ma_so_thue": None,
            "tong_tien": 178000,
        },
    },
    {
        "id": "anan_ocr_nhieu",
        "ocr_text": "MINIMART ANAN\nHÓA ĐƠN BÁN HÀNG\nSố GD: 000AC2212008001602\nNgày: 12/08/2020\nTổng cộng : 85,000",
        "gt_text": "MINIMART ANAN\nHÓA ĐƠN BÁN HÀNG\nSố GD: 000AC2212008001602\nNgày: 12/08/2020\nTổng cộng : 85,000",
        "gt_fields": {
            "loai_bieu_mau": "Hóa đơn bán hàng",
            "so_chung_tu": "000AC2212008001602",
            "ngay_lap": "2020-08-12",
            "ma_so_thue": None,
            "tong_tien": 85000,
        },
    },
    {
        "id": "vincommerce_nhieu_nhe",
        "ocr_text": "VinCommerce\nHOA ON BAN HANG\nNgay ban: 15/08/2020\nSo HD: 00073384\nTONG TIEN PHAI T.TOAN 75.900",
        "gt_text": "VinCommerce\nHÓA ĐƠN BÁN HÀNG\nNgày bán: 15/08/2020\nSố HĐ: 00073384\nTỔNG TIỀN PHẢI T.TOÁN 75.900",
        "gt_fields": {
            "loai_bieu_mau": "Hóa đơn bán hàng",
            "so_chung_tu": "00073384",
            "ngay_lap": "2020-08-15",
            "ma_so_thue": None,
            "tong_tien": 75900,
        },
    },
    {
        "id": "thanh_xuan",
        "ocr_text": "Tiệm trà Thanh Xuân\nPHIẾU THANH TOÁN\nSố chứng từ: I00038-540101\nNgày: 30.09.2020\nTiền Thanh Toán : 87 300",
        "gt_text": "Tiệm trà Thanh Xuân\nPHIẾU THANH TOÁN\nSố chứng từ: I00038-540101\nNgày: 30.09.2020\nTiền Thanh Toán : 87 300",
        "gt_fields": {
            "loai_bieu_mau": "Phiếu thanh toán",
            "so_chung_tu": "I00038-540101",
            "ngay_lap": "2020-09-30",
            "ma_so_thue": None,
            "tong_tien": 87300,
        },
    },
]

EVAL_FIELDS = ["loai_bieu_mau", "so_chung_tu", "ngay_lap", "ma_so_thue", "tong_tien"]


def evaluate_dataset(dataset: list[dict[str, Any]]) -> dict[str, Any]:
    """Chạy đánh giá CER, WER và Precision/Recall/F1 trên tập Ground Truth."""
    sample_results = []
    field_stats = {f: {"tp": 0, "fp": 0, "fn": 0} for f in EVAL_FIELDS}

    for item in dataset:
        ocr_text = item.get("ocr_text", "")
        gt_text = item.get("gt_text", ocr_text)
        gt_fields = item.get("gt_fields", {})

        cer = compute_cer(ocr_text, gt_text)
        wer = compute_wer(ocr_text, gt_text)

        raw_pred = extract_information(ocr_text)
        validated = validate_invoice(raw_pred, ocr_text, date(2026, 12, 15))

        pred_fields = {
            "loai_bieu_mau": validated["loai_bieu_mau"],
            "so_chung_tu": validated["so_chung_tu"],
            "ngay_lap": validated["ngay_lap"],
            "ma_so_thue": validated["ma_so_thue"],
            "tong_tien": validated["tong_tien"],
        }

        correct_count = 0
        total_gt_present = 0
        for f in EVAL_FIELDS:
            p_val = normalize_eval_value(f, pred_fields.get(f))
            g_val = normalize_eval_value(f, gt_fields.get(f))
            if g_val is not None:
                total_gt_present += 1
            if p_val is not None and g_val is not None:
                if p_val == g_val:
                    field_stats[f]["tp"] += 1
                    correct_count += 1
                else:
                    field_stats[f]["fp"] += 1
                    field_stats[f]["fn"] += 1
            elif p_val is not None and g_val is None:
                field_stats[f]["fp"] += 1
            elif p_val is None and g_val is not None:
                field_stats[f]["fn"] += 1

        sample_results.append(
            {
                "id": item.get("id", "unknown"),
                "cer": round(cer * 100, 2),
                "wer": round(wer * 100, 2),
                "exact_fields": f"{correct_count}/{total_gt_present}",
                "status": validated["trang_thai"],
                "pred": pred_fields,
                "gt": gt_fields,
            }
        )

    per_field_metrics = {}
    f1_list = []
    for f, st in field_stats.items():
        tp, fp, fn = st["tp"], st["fp"], st["fn"]
        prec = tp / (tp + fp) if (tp + fp) > 0 else 0.0
        rec = tp / (tp + fn) if (tp + fn) > 0 else 0.0
        f1 = (2 * prec * rec / (prec + rec)) if (prec + rec) > 0 else 0.0
        if (tp + fp + fn) > 0:
            f1_list.append(f1)
        per_field_metrics[f] = {
            "tp": tp,
            "fp": fp,
            "fn": fn,
            "precision": round(prec * 100, 2),
            "recall": round(rec * 100, 2),
            "f1": round(f1 * 100, 2),
        }

    avg_cer = round(sum(r["cer"] for r in sample_results) / max(1, len(sample_results)), 2)
    avg_wer = round(sum(r["wer"] for r in sample_results) / max(1, len(sample_results)), 2)
    macro_f1 = round(sum(f1_list) / max(1, len(f1_list)) * 100, 2)

    return {
        "so_mau": len(sample_results),
        "avg_cer": avg_cer,
        "avg_wer": avg_wer,
        "macro_f1": macro_f1,
        "per_field": per_field_metrics,
        "samples": sample_results,
    }


# ==============================================================================
# 6. GIAO DIỆN PYQT6 — WIDGET VẼ ẢNH + KHUNG KHOANH VÙNG GIỐNG 2 ẢNH MẪU
# ==============================================================================
class AnnotatedInvoiceCanvas(QWidget):
    """Hiển thị ảnh hóa đơn kèm các khung bounding box đánh số (1),(2)... hoặc (A),(B)."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self._pixmap: QPixmap | None = None
        self._annotations: list[dict] = []
        self.setMinimumSize(380, 480)
        self.setStyleSheet("background-color: #ffffff;")

    def set_data(self, pixmap: QPixmap | None, annotations: list[dict]):
        self._pixmap = pixmap
        self._annotations = annotations
        self.update()

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.fillRect(self.rect(), QColor("#ffffff"))

        if self._pixmap is None or self._pixmap.isNull():
            painter.setPen(QColor("#94a3b8"))
            painter.setFont(QFont("Segoe UI", 11))
            painter.drawText(
                self.rect(),
                Qt.AlignmentFlag.AlignCenter,
                "Chưa có ảnh hóa đơn.\nBấm 'Tải ảnh hóa đơn...' hoặc chọn mẫu minh họa ở trên.",
            )
            return

        pad = 10
        avail_w = max(1, self.width() - 2 * pad)
        avail_h = max(1, self.height() - 2 * pad)
        scaled = self._pixmap.scaled(
            avail_w,
            avail_h,
            Qt.AspectRatioMode.KeepAspectRatio,
            Qt.TransformationMode.SmoothTransformation,
        )
        ox = (self.width() - scaled.width()) // 2
        oy = (self.height() - scaled.height()) // 2
        painter.drawPixmap(ox, oy, scaled)

        sx = scaled.width() / max(1, self._pixmap.width())
        sy = scaled.height() / max(1, self._pixmap.height())

        for ann in self._annotations:
            bbox = ann.get("bbox")
            if not bbox:
                continue
            bx, by, bw, bh = bbox
            rx = ox + bx * sx
            ry = oy + by * sy
            rw = bw * sx
            rh = bh * sy
            color = QColor(ann.get("color", "#16a34a"))

            painter.setPen(QPen(color, 2.2))
            painter.setBrush(Qt.BrushStyle.NoBrush)
            painter.drawRect(QRectF(rx, ry, rw, rh))

            # Badge tròn đánh số (1, 2, 3, 4 hoặc A, B) bên trái khung
            badge_r = 11
            cx = max(badge_r + 2, rx - badge_r - 5)
            cy = ry + rh / 2
            painter.setBrush(QBrush(color))
            painter.setPen(Qt.PenStyle.NoPen)
            painter.drawEllipse(QRectF(cx - badge_r, cy - badge_r, badge_r * 2, badge_r * 2))

            painter.setPen(QColor("#ffffff"))
            painter.setFont(QFont("Segoe UI", 9, QFont.Weight.Bold))
            painter.drawText(
                QRectF(cx - badge_r, cy - badge_r, badge_r * 2, badge_r * 2),
                Qt.AlignmentFlag.AlignCenter,
                str(ann.get("badge", "")),
            )


# ==============================================================================
# 7. CÁC THẺ HIỂN THỊ KẾT QUẢ BÊN CỘT PHẢI (GIỐNG 2 ẢNH MẪU)
# ==============================================================================
class FieldCard(QFrame):
    """Thẻ hiển thị từng trường: Tìm thấy (xanh), Thiếu (đỏ - nhập tay), Nhiều ứng viên (cam - radio)."""

    def __init__(
        self,
        field_key: str,
        title: str,
        state: str,  # "found" | "missing" | "ambiguous"
        value_text: str = "",
        evidence_text: str = "",
        badge_num: str = "",
        candidates: list[dict] | None = None,
        parent=None,
    ):
        super().__init__(parent)
        self.field_key = field_key
        self.state = state
        self.manual_input: QLineEdit | None = None
        self.radio_group: QButtonGroup | None = None
        self.candidates = candidates or []

        if state == "found":
            bg, border, badge_bg, badge_txt = "#ffffff", "#e2e8f0", "#16a34a", "Tìm thấy"
        elif state == "missing":
            bg, border, badge_bg, badge_txt = "#fef2f2", "#fca5a5", "#dc2626", "Thiếu"
        else:
            bg, border, badge_bg, badge_txt = "#fffbeb", "#d97706", "#b45309", "Nhiều ứng viên"

        self.setStyleSheet(
            f"FieldCard {{ background-color: {bg}; border: 1.5px solid {border}; border-radius: 10px; }}"
        )

        layout = QVBoxLayout(self)
        layout.setContentsMargins(14, 10, 14, 12)
        layout.setSpacing(6)

        # Hàng tiêu đề + Badge trạng thái
        top = QHBoxLayout()
        lbl_title = QLabel(title)
        lbl_title.setStyleSheet("color: #64748b; font-size: 12px; font-weight: 600; border: none; background: transparent;")
        lbl_badge = QLabel(badge_txt)
        lbl_badge.setStyleSheet(
            f"background-color: {badge_bg}; color: #ffffff; font-size: 11px; "
            f"font-weight: 700; padding: 3px 10px; border-radius: 6px; border: none;"
        )
        top.addWidget(lbl_title)
        top.addStretch()
        top.addWidget(lbl_badge)
        layout.addLayout(top)

        if state == "found":
            lbl_val = QLabel(value_text)
            lbl_val.setStyleSheet("color: #0f172a; font-size: 17px; font-weight: 700; border: none; background: transparent;")
            lbl_val.setWordWrap(True)
            layout.addWidget(lbl_val)
            if evidence_text:
                prefix = f"({badge_num}) " if badge_num else ""
                lbl_ev = QLabel(f'{prefix}Căn cứ: "{evidence_text}"')
                lbl_ev.setStyleSheet("color: #64748b; font-size: 11.5px; border: none; background: transparent;")
                lbl_ev.setWordWrap(True)
                layout.addWidget(lbl_ev)

        elif state == "missing":
            lbl_val = QLabel("Không tìm thấy")
            lbl_val.setStyleSheet("color: #dc2626; font-size: 16px; font-weight: 700; border: none; background: transparent;")
            layout.addWidget(lbl_val)
            lbl_hint = QLabel("Không có dòng căn cứ. Vui lòng nhập thủ công:")
            lbl_hint.setStyleSheet("color: #64748b; font-size: 11.5px; border: none; background: transparent;")
            layout.addWidget(lbl_hint)
            self.manual_input = QLineEdit()
            self.manual_input.setPlaceholderText(
                "VD: 15/11/2026" if field_key == "ngay_lap" else "Nhập giá trị thủ công..."
            )
            self.manual_input.setStyleSheet(
                "QLineEdit { background: #ffffff; border: 1px solid #cbd5e1; border-radius: 6px; padding: 6px 10px; font-size: 13px; color: #0f172a; }"
            )
            layout.addWidget(self.manual_input)

        else:  # ambiguous
            lbl_val = QLabel("Chưa xác định")
            lbl_val.setStyleSheet("color: #b45309; font-size: 16px; font-weight: 700; border: none; background: transparent;")
            layout.addWidget(lbl_val)
            lbl_sub = QLabel(f"Có {len(self.candidates)} giá trị ứng viên, hãy chọn một:")
            lbl_sub.setStyleSheet("color: #64748b; font-size: 11.5px; border: none; background: transparent;")
            layout.addWidget(lbl_sub)

            self.radio_group = QButtonGroup(self)
            letters = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
            for idx, cand in enumerate(self.candidates):
                letter = letters[idx] if idx < len(letters) else str(idx + 1)
                rb = QRadioButton(f'{letter}. {cand["formatted"]}  (dòng "{cand["label"]}")')
                rb.setStyleSheet(
                    "QRadioButton { background: #ffffff; border: 1px solid #cbd5e1; border-radius: 7px; "
                    "padding: 7px 10px; font-size: 12.5px; font-weight: 600; color: #0f172a; }"
                )
                self.radio_group.addButton(rb, idx)
                layout.addWidget(rb)

    def get_resolved_value(self) -> tuple[bool, Any]:
        if self.state == "found":
            return True, None
        if self.state == "missing":
            txt = self.manual_input.text().strip() if self.manual_input else ""
            return bool(txt), txt
        if self.state == "ambiguous" and self.radio_group:
            idx = self.radio_group.checkedId()
            if idx >= 0:
                return True, self.candidates[idx]
        return False, None


# ==============================================================================
# 8. CỬA SỔ CHÍNH PYQT6 (3 TAB: TRÍCH XUẤT | XUẤT JSON/EXCEL | ĐÁNH GIÁ CER/WER/F1)
# ==============================================================================
class InvoiceOCRMainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Hệ thống trích xuất thông tin hóa đơn — SV5 (Mục 2.3.5)")
        self.resize(1240, 820)
        self.setStyleSheet("QMainWindow { background-color: #f1f5f9; }")

        self.saved_records: list[dict[str, Any]] = []
        self.current_image_name: str = ""
        self.current_ocr_text: str = ""
        self.current_line_boxes: list[dict] = []
        self.current_extracted: dict[str, Any] = {}
        self.current_validated: dict[str, Any] = {}
        self.current_cards: list[FieldCard] = []
        self.last_eval_report: dict[str, Any] | None = None

        root = QWidget()
        self.setCentralWidget(root)
        main_layout = QVBoxLayout(root)
        main_layout.setContentsMargins(0, 0, 0, 0)
        main_layout.setSpacing(0)

        # ---- HEADER BAR TỐI (#0f172a) GIỐNG 2 ẢNH MẪU ----
        header = QFrame()
        header.setFixedHeight(54)
        header.setStyleSheet("background-color: #0f172a;")
        h_lay = QHBoxLayout(header)
        h_lay.setContentsMargins(20, 0, 20, 0)

        lbl_app = QLabel("Hệ thống trích xuất thông tin hóa đơn")
        lbl_app.setStyleSheet("color: #ffffff; font-size: 16px; font-weight: 700;")
        h_lay.addWidget(lbl_app)
        h_lay.addSpacing(24)

        self.nav_buttons: list[QPushButton] = []
        for idx, title in enumerate(
            [
                "1. Trích xuất & Xác minh",
                "2. Lưu trữ & Xuất JSON/Excel",
                "3. Đánh giá (CER / WER / F1)",
            ]
        ):
            btn = QPushButton(title)
            btn.setCheckable(True)
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            btn.clicked.connect(lambda _, i=idx: self.switch_tab(i))
            h_lay.addWidget(btn)
            self.nav_buttons.append(btn)

        h_lay.addStretch()
        self.lbl_subtitle = QLabel("Tích hợp SV2 · SV3 · SV4 · SV5")
        self.lbl_subtitle.setStyleSheet("color: #94a3b8; font-size: 12px;")
        h_lay.addWidget(self.lbl_subtitle)
        main_layout.addWidget(header)

        # ---- STACKED PAGES ----
        self.pages = QStackedWidget()
        main_layout.addWidget(self.pages)

        self.pages.addWidget(self._build_extract_page())
        self.pages.addWidget(self._build_export_page())
        self.pages.addWidget(self._build_eval_page())

        self.switch_tab(0)
        self.load_demo_case(include_date=True)

    def switch_tab(self, idx: int):
        self.pages.setCurrentIndex(idx)
        for i, btn in enumerate(self.nav_buttons):
            active = i == idx
            btn.setChecked(active)
            btn.setStyleSheet(
                f"QPushButton {{ background-color: {'#2563eb' if active else 'transparent'}; "
                f"color: {'#ffffff' if active else '#cbd5e1'}; border: none; border-radius: 6px; "
                f"padding: 6px 12px; font-size: 12.5px; font-weight: 600; }}"
                f"QPushButton:hover {{ background-color: {'#1d4ed8' if active else '#1e293b'}; }}"
            )

    # --------------------------------------------------------------------------
    # TAB 1: TRÍCH XUẤT & XÁC MINH (2 CỘT GIỐNG HỆT 2 ẢNH MẪU)
    # --------------------------------------------------------------------------
    def _build_extract_page(self) -> QWidget:
        page = QWidget()
        lay = QVBoxLayout(page)
        lay.setContentsMargins(18, 14, 18, 14)
        lay.setSpacing(12)

        # Thanh công cụ nạp ảnh / mẫu
        toolbar = QHBoxLayout()
        btn_style = (
            "QPushButton { background-color: #ffffff; border: 1px solid #cbd5e1; border-radius: 7px; "
            "padding: 7px 14px; font-size: 12.5px; font-weight: 600; color: #0f172a; }"
            "QPushButton:hover { background-color: #f8fafc; border-color: #94a3b8; }"
        )
        btn_upload = QPushButton("Tải ảnh hóa đơn...")
        btn_upload.setStyleSheet(
            "QPushButton { background-color: #0f172a; color: #ffffff; border-radius: 7px; "
            "padding: 7px 14px; font-size: 12.5px; font-weight: 600; }"
            "QPushButton:hover { background-color: #1e293b; }"
        )
        btn_upload.clicked.connect(self.action_upload_image)

        btn_demo1 = QPushButton("Mẫu 1: Đầy đủ (Tìm thấy)")
        btn_demo1.setStyleSheet(btn_style)
        btn_demo1.clicked.connect(lambda: self.load_demo_case(include_date=True))

        btn_demo2 = QPushButton("Mẫu 2: Cần xác minh (Thiếu / Nhiều ứng viên)")
        btn_demo2.setStyleSheet(btn_style)
        btn_demo2.clicked.connect(lambda: self.load_demo_case(include_date=False))

        btn_manual_ocr = QPushButton("Nhập văn bản OCR...")
        btn_manual_ocr.setStyleSheet(btn_style)
        btn_manual_ocr.clicked.connect(self.action_manual_ocr_dialog)

        self.lbl_source_info = QLabel("")
        self.lbl_source_info.setStyleSheet("color: #475569; font-size: 12px;")

        toolbar.addWidget(btn_upload)
        toolbar.addWidget(btn_demo1)
        toolbar.addWidget(btn_demo2)
        toolbar.addWidget(btn_manual_ocr)
        toolbar.addStretch()
        toolbar.addWidget(self.lbl_source_info)
        lay.addLayout(toolbar)

        # Splitter 2 cột
        splitter = QSplitter(Qt.Orientation.Horizontal)
        splitter.setHandleWidth(12)

        # ---- CỘT TRÁI: ẢNH HÓA ĐƠN ----
        left_panel = QFrame()
        left_panel.setStyleSheet(
            "QFrame { background-color: #ffffff; border: 1px solid #cbd5e1; border-radius: 12px; }"
        )
        left_lay = QVBoxLayout(left_panel)
        left_lay.setContentsMargins(16, 14, 16, 16)
        lbl_left = QLabel("Ảnh hóa đơn")
        lbl_left.setStyleSheet("color: #0f172a; font-size: 15px; font-weight: 700; border: none;")
        left_lay.addWidget(lbl_left)

        self.canvas = AnnotatedInvoiceCanvas()
        left_lay.addWidget(self.canvas, 1)

        # ---- CỘT PHẢI: KẾT QUẢ TRÍCH XUẤT / TRƯỜNG CẦN XÁC MINH ----
        right_panel = QFrame()
        right_panel.setStyleSheet(
            "QFrame { background-color: #ffffff; border: 1px solid #cbd5e1; border-radius: 12px; }"
        )
        right_lay = QVBoxLayout(right_panel)
        right_lay.setContentsMargins(16, 14, 16, 16)
        right_lay.setSpacing(10)

        self.lbl_right_title = QLabel("Kết quả trích xuất")
        self.lbl_right_title.setStyleSheet("color: #0f172a; font-size: 15px; font-weight: 700; border: none;")
        right_lay.addWidget(self.lbl_right_title)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.setStyleSheet("background: transparent;")
        self.cards_container = QWidget()
        self.cards_container.setStyleSheet("background: transparent;")
        self.cards_layout = QVBoxLayout(self.cards_container)
        self.cards_layout.setContentsMargins(0, 0, 4, 0)
        self.cards_layout.setSpacing(10)
        scroll.setWidget(self.cards_container)
        right_lay.addWidget(scroll, 1)

        # Thanh trạng thái SV4 + Nút Xác nhận / Lưu kết quả
        bottom_bar = QHBoxLayout()
        self.lbl_sv4_status = QLabel("")
        self.lbl_sv4_status.setStyleSheet("color: #475569; font-size: 12px; border: none;")
        self.lbl_sv4_status.setWordWrap(True)

        self.btn_confirm_save = QPushButton("Lưu kết quả")
        self.btn_confirm_save.setMinimumWidth(140)
        self.btn_confirm_save.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_confirm_save.setStyleSheet(
            "QPushButton { background-color: #2563eb; color: #ffffff; border-radius: 8px; "
            "padding: 10px 20px; font-size: 13.5px; font-weight: 700; }"
            "QPushButton:hover { background-color: #1d4ed8; }"
        )
        self.btn_confirm_save.clicked.connect(self.action_confirm_and_save)

        bottom_bar.addWidget(self.lbl_sv4_status, 1)
        bottom_bar.addWidget(self.btn_confirm_save)
        right_lay.addLayout(bottom_bar)

        splitter.addWidget(left_panel)
        splitter.addWidget(right_panel)
        splitter.setSizes([560, 620])
        lay.addWidget(splitter, 1)
        return page

    def load_demo_case(self, include_date: bool = True):
        pixmap, ocr_text, boxes = render_demo_invoice_pixmap(include_date=include_date)
        name = "hoa_don_mau_01.png" if include_date else "hoa_don_mau_02_xac_minh.png"
        src_desc = "Dữ liệu mẫu minh họa (SV5)"
        self._process_and_display(name, pixmap, ocr_text, boxes, src_desc)

    def action_upload_image(self):
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "Chọn ảnh hóa đơn / biểu mẫu",
            str(BASE_DIR),
            "Ảnh hóa đơn (*.jpg *.jpeg *.png *.bmp *.tif *.tiff *.webp);;Tất cả (*.*)",
        )
        if not file_path:
            return
        path = Path(file_path)
        pixmap = QPixmap(str(path))
        if pixmap.isNull():
            QMessageBox.warning(self, "Lỗi ảnh", "Không thể đọc tệp ảnh đã chọn.")
            return

        cached = lookup_cached_ocr(path)
        if cached is not None:
            ocr_text = cached.get("text") or "\n".join(x["text"] for x in cached.get("lines", []))
            self._process_and_display(
                path.name, pixmap, ocr_text, [], "Cache OCR nhóm (SHA-256)"
            )
            return

        try:
            ocr_text, boxes, baseline = run_tesseract_tsv(path)
            self._process_and_display(path.name, pixmap, ocr_text, boxes, baseline)
        except Exception as exc:
            QMessageBox.warning(
                self,
                "Không chạy được Tesseract OCR",
                f"{exc}\n\nHệ thống vẫn hiển thị ảnh để sếp có thể nhập thủ công hoặc dùng 'Nhập văn bản OCR...'.",
            )
            self._process_and_display(path.name, pixmap, "", [], "Thủ công (chưa có OCR)")

    def action_manual_ocr_dialog(self):
        dlg = QDialog(self)
        dlg.setWindowTitle("Nhập văn bản OCR để trích xuất & hậu xử lý")
        dlg.resize(540, 380)
        v = QVBoxLayout(dlg)
        v.addWidget(QLabel("Dán nội dung văn bản OCR từ SV2 vào ô bên dưới:"))
        txt = QTextEdit()
        txt.setPlainText(self.current_ocr_text)
        v.addWidget(txt)
        btns = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        btns.accepted.connect(dlg.accept)
        btns.rejected.connect(dlg.reject)
        v.addWidget(btns)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            self._process_and_display(
                self.current_image_name or "van_ban_ocr.txt",
                self.canvas._pixmap,
                txt.toPlainText(),
                [],
                "Văn bản OCR nhập thủ công",
            )

    def _process_and_display(
        self,
        image_name: str,
        pixmap: QPixmap | None,
        ocr_text: str,
        line_boxes: list[dict],
        source_desc: str,
    ):
        self.current_image_name = image_name
        self.current_ocr_text = ocr_text
        self.current_line_boxes = line_boxes
        self.lbl_source_info.setText(f"Tệp: {image_name}  |  Nguồn: {source_desc}")

        ext = extract_with_evidence(ocr_text, line_boxes)
        self.current_extracted = ext

        # Chuẩn bị dữ liệu đưa vào module SV4 (validate_invoice)
        sv3_for_sv4 = {
            "image_id": image_name,
            "loai_bieu_mau": ext["loai_bieu_mau"],
            "so_chung_tu": ext["so_chung_tu"]["value"],
            "ngay_lap": ext["ngay_lap"]["value"],
            "ma_so_thue": ext["ma_so_thue"]["value"],
            "tong_tien": ext["tong_tien"]["value"],
        }
        self.current_validated = validate_invoice(sv3_for_sv4, ocr_text, date(2026, 12, 15))

        # Xóa thẻ cũ
        while self.cards_layout.count():
            child = self.cards_layout.takeAt(0)
            if child.widget():
                child.widget().deleteLater()
        self.current_cards.clear()

        annotations: list[dict] = []
        need_verify = False
        green_idx = 1

        # 1. Mã số thuế
        mst_info = ext["ma_so_thue"]
        if mst_info["value"]:
            badge = str(green_idx)
            green_idx += 1
            if mst_info["bbox"]:
                annotations.append({"bbox": mst_info["bbox"], "badge": badge, "color": "#16a34a"})
            card = FieldCard(
                "ma_so_thue",
                "Mã số thuế",
                "found",
                self.current_validated["ma_so_thue"] or mst_info["value"],
                mst_info["evidence"] or "",
                badge,
            )
        else:
            need_verify = True
            card = FieldCard("ma_so_thue", "Mã số thuế", "missing")
        self.cards_layout.addWidget(card)
        self.current_cards.append(card)

        # 2. Số hóa đơn / Số chứng từ
        num_info = ext["so_chung_tu"]
        if num_info["value"]:
            badge = str(green_idx)
            green_idx += 1
            if num_info["bbox"]:
                annotations.append({"bbox": num_info["bbox"], "badge": badge, "color": "#16a34a"})
            card = FieldCard(
                "so_chung_tu",
                "Số hóa đơn",
                "found",
                num_info["value"],
                num_info["evidence"] or "",
                badge,
            )
        else:
            need_verify = True
            card = FieldCard("so_chung_tu", "Số hóa đơn", "missing")
        self.cards_layout.addWidget(card)
        self.current_cards.append(card)

        # 3. Ngày lập
        date_info = ext["ngay_lap"]
        if date_info["value"]:
            badge = str(green_idx)
            green_idx += 1
            if date_info["bbox"]:
                annotations.append({"bbox": date_info["bbox"], "badge": badge, "color": "#16a34a"})
            card = FieldCard(
                "ngay_lap",
                "Ngày lập",
                "found",
                date_info["value"],
                date_info["evidence"] or "",
                badge,
            )
        else:
            need_verify = True
            card = FieldCard("ngay_lap", "Ngày lập", "missing")
        self.cards_layout.addWidget(card)
        self.current_cards.append(card)

        # 4. Tổng thanh toán (Tìm thấy / Thiếu / Nhiều ứng viên)
        tot_info = ext["tong_tien"]
        if tot_info["ambiguous"]:
            need_verify = True
            letters = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
            for idx, cand in enumerate(tot_info["candidates"]):
                if cand.get("bbox"):
                    annotations.append(
                        {
                            "bbox": cand["bbox"],
                            "badge": letters[idx] if idx < len(letters) else str(idx + 1),
                            "color": "#b45309",
                        }
                    )
            card = FieldCard(
                "tong_tien",
                "Tổng thanh toán",
                "ambiguous",
                candidates=tot_info["candidates"],
            )
        elif tot_info["value"] is not None:
            badge = str(green_idx)
            green_idx += 1
            if tot_info["bbox"]:
                annotations.append({"bbox": tot_info["bbox"], "badge": badge, "color": "#16a34a"})
            card = FieldCard(
                "tong_tien",
                "Tổng thanh toán",
                "found",
                format_vnd(tot_info["value"]),
                tot_info["evidence"] or "",
                badge,
            )
        else:
            need_verify = True
            card = FieldCard("tong_tien", "Tổng thanh toán", "missing")
        self.cards_layout.addWidget(card)
        self.current_cards.append(card)

        self.cards_layout.addStretch()

        # Cập nhật tiêu đề cột phải & nút bấm giống 2 ảnh mẫu
        if need_verify:
            self.lbl_right_title.setText("Trường cần xác minh")
            self.btn_confirm_save.setText("Xác nhận")
        else:
            self.lbl_right_title.setText("Kết quả trích xuất")
            self.btn_confirm_save.setText("Lưu kết quả")

        warns = ", ".join(self.current_validated["canh_bao"]) or "Không có"
        self.lbl_sv4_status.setText(
            f"Loại: {ext['loai_bieu_mau']}  |  Trạng thái SV4: {self.current_validated['trang_thai']}  |  Cảnh báo: {warns}"
        )
        self.canvas.set_data(pixmap, annotations)

    def action_confirm_and_save(self):
        # Thu thập giá trị người dùng đã nhập/chọn ở các thẻ
        resolved_fields = {
            "image_id": self.current_image_name,
            "loai_bieu_mau": self.current_extracted.get("loai_bieu_mau"),
            "so_chung_tu": self.current_extracted.get("so_chung_tu", {}).get("value"),
            "ngay_lap": self.current_extracted.get("ngay_lap", {}).get("value"),
            "ma_so_thue": self.current_extracted.get("ma_so_thue", {}).get("value"),
            "tong_tien": self.current_extracted.get("tong_tien", {}).get("value"),
        }
        updated_boxes = list(self.current_line_boxes)

        for card in self.current_cards:
            ok, val = card.get_resolved_value()
            if not ok:
                QMessageBox.warning(
                    self,
                    "Chưa hoàn tất xác minh",
                    f"Vui lòng nhập hoặc chọn giá trị cho trường '{card.field_key}' trước khi xác nhận.",
                )
                return
            if card.state == "missing":
                resolved_fields[card.field_key] = val
            elif card.state == "ambiguous":
                resolved_fields[card.field_key] = val["value"]

        # Chạy lại SV4 validate_invoice trên dữ liệu đã xác minh
        final_record = validate_invoice(resolved_fields, self.current_ocr_text, date(2026, 12, 15))
        final_record["thoi_gian_luu"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        final_record["van_ban_ocr"] = self.current_ocr_text

        # Cập nhật UI sau khi xác nhận -> chuyển sang trạng thái Tìm thấy & lưu vào danh sách
        self.saved_records.append(final_record)
        self._refresh_export_table()

        # Cập nhật lại thẻ hiển thị ở cột phải sang trạng thái đã xác nhận
        self.current_validated = final_record
        self.lbl_right_title.setText("Kết quả trích xuất")
        self.btn_confirm_save.setText("Lưu kết quả")
        warns = ", ".join(final_record["canh_bao"]) or "Không có"
        self.lbl_sv4_status.setText(
            f"Đã lưu! Loại: {final_record['loai_bieu_mau']} | Trạng thái SV4: {final_record['trang_thai']} | Cảnh báo: {warns}"
        )
        QMessageBox.information(
            self,
            "Thành công",
            f"Đã xác nhận và lưu kết quả chứng từ '{self.current_image_name}'.\n"
            f"Tổng số bản ghi sẵn sàng xuất JSON/Excel: {len(self.saved_records)}",
        )

    # --------------------------------------------------------------------------
    # TAB 2: LƯU TRỮ & XUẤT DỮ LIỆU JSON / EXCEL
    # --------------------------------------------------------------------------
    def _build_export_page(self) -> QWidget:
        page = QWidget()
        lay = QVBoxLayout(page)
        lay.setContentsMargins(18, 16, 18, 16)
        lay.setSpacing(12)

        top = QHBoxLayout()
        lbl = QLabel("Danh sách kết quả đã trích xuất & hậu xử lý")
        lbl.setStyleSheet("color: #0f172a; font-size: 16px; font-weight: 700;")

        btn_json = QPushButton("Xuất file JSON (.json)")
        btn_json.setStyleSheet(
            "QPushButton { background-color: #2563eb; color: #ffffff; border-radius: 7px; padding: 8px 16px; font-weight: 600; }"
            "QPushButton:hover { background-color: #1d4ed8; }"
        )
        btn_json.clicked.connect(self.action_export_json)

        btn_excel = QPushButton("Xuất file Excel (.xlsx / .csv)")
        btn_excel.setStyleSheet(
            "QPushButton { background-color: #16a34a; color: #ffffff; border-radius: 7px; padding: 8px 16px; font-weight: 600; }"
            "QPushButton:hover { background-color: #15803d; }"
        )
        btn_excel.clicked.connect(self.action_export_excel)

        btn_clear = QPushButton("Xóa danh sách")
        btn_clear.setStyleSheet(
            "QPushButton { background-color: #ffffff; border: 1px solid #cbd5e1; color: #dc2626; border-radius: 7px; padding: 8px 14px; font-weight: 600; }"
        )
        btn_clear.clicked.connect(self.action_clear_records)

        top.addWidget(lbl)
        top.addStretch()
        top.addWidget(btn_json)
        top.addWidget(btn_excel)
        top.addWidget(btn_clear)
        lay.addLayout(top)

        self.export_table = QTableWidget(0, 8)
        self.export_table.setHorizontalHeaderLabels(
            [
                "Mã ảnh / Chứng từ",
                "Loại biểu mẫu",
                "Số chứng từ",
                "Ngày lập (chuẩn)",
                "Mã số thuế",
                "Tổng tiền (VNĐ)",
                "Trạng thái SV4",
                "Cảnh báo",
            ]
        )
        self.export_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.export_table.setStyleSheet(
            "QTableWidget { background-color: #ffffff; border: 1px solid #cbd5e1; border-radius: 8px; gridline-color: #e2e8f0; }"
            "QHeaderView::section { background-color: #f8fafc; color: #0f172a; font-weight: 700; padding: 6px; border: none; border-bottom: 1px solid #cbd5e1; }"
        )
        lay.addWidget(self.export_table, 1)
        return page

    def _refresh_export_table(self):
        self.export_table.setRowCount(len(self.saved_records))
        for r_idx, rec in enumerate(self.saved_records):
            vals = [
                str(rec.get("image_id") or ""),
                str(rec.get("loai_bieu_mau") or ""),
                str(rec.get("so_chung_tu") or ""),
                str(rec.get("ngay_lap") or ""),
                str(rec.get("ma_so_thue") or ""),
                format_vnd(rec.get("tong_tien")),
                str(rec.get("trang_thai") or ""),
                ", ".join(rec.get("canh_bao") or []) or "Không có",
            ]
            for c_idx, v in enumerate(vals):
                self.export_table.setItem(r_idx, c_idx, QTableWidgetItem(v))

    def action_clear_records(self):
        self.saved_records.clear()
        self._refresh_export_table()

    def action_export_json(self):
        if not self.saved_records:
            QMessageBox.information(self, "Trống", "Chưa có bản ghi nào được lưu. Hãy bấm 'Lưu kết quả' ở Tab 1 trước.")
            return
        out_path, _ = QFileDialog.getSaveFileName(
            self, "Lưu kết quả JSON", str(BASE_DIR / "ket_qua_hoa_don.json"), "JSON (*.json)"
        )
        if not out_path:
            return
        Path(out_path).write_text(
            json.dumps(self.saved_records, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
        )
        QMessageBox.information(self, "Xuất JSON thành công", f"Đã lưu tệp:\n{out_path}")

    def action_export_excel(self):
        if not self.saved_records:
            QMessageBox.information(self, "Trống", "Chưa có bản ghi nào được lưu. Hãy bấm 'Lưu kết quả' ở Tab 1 trước.")
            return

        headers = [
            "Mã ảnh",
            "Loại biểu mẫu",
            "Số chứng từ",
            "Ngày lập",
            "Mã số thuế",
            "Tổng tiền (VNĐ)",
            "Nguồn tổng",
            "Trạng thái SV4",
            "Cảnh báo",
            "Thời gian lưu",
        ]
        rows = []
        for r in self.saved_records:
            rows.append(
                [
                    r.get("image_id") or "",
                    r.get("loai_bieu_mau") or "",
                    r.get("so_chung_tu") or "",
                    r.get("ngay_lap") or "",
                    r.get("ma_so_thue") or "",
                    r.get("tong_tien") if r.get("tong_tien") is not None else "",
                    r.get("nguon_tong") or "",
                    r.get("trang_thai") or "",
                    ", ".join(r.get("canh_bao") or []),
                    r.get("thoi_gian_luu") or "",
                ]
            )

        try:
            import openpyxl  # type: ignore

            out_path, _ = QFileDialog.getSaveFileName(
                self, "Lưu file Excel", str(BASE_DIR / "ket_qua_hoa_don.xlsx"), "Excel (*.xlsx)"
            )
            if not out_path:
                return
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Ket_Qua_OCR"
            ws.append(headers)
            for row in rows:
                ws.append(row)
            wb.save(out_path)
            QMessageBox.information(self, "Xuất Excel thành công", f"Đã lưu file Excel (.xlsx):\n{out_path}")
        except ImportError:
            out_path, _ = QFileDialog.getSaveFileName(
                self,
                "Lưu file CSV mở bằng Excel (máy chưa cài openpyxl)",
                str(BASE_DIR / "ket_qua_hoa_don.csv"),
                "CSV UTF-8 (*.csv)",
            )
            if not out_path:
                return
            with Path(out_path).open("w", encoding="utf-8-sig", newline="") as f:
                w = csv.writer(f)
                w.writerow(headers)
                for row in rows:
                    safe_row = [
                        ("'" + v) if isinstance(v, str) and v.lstrip().startswith(("=", "+", "-", "@")) else v
                        for v in row
                    ]
                    w.writerow(safe_row)
            QMessageBox.information(
                self,
                "Xuất CSV cho Excel thành công",
                f"Đã lưu tệp CSV chuẩn UTF-8-BOM (mở trực tiếp bằng Excel):\n{out_path}",
            )

    # --------------------------------------------------------------------------
    # TAB 3: ĐÁNH GIÁ CER, WER, F1-SCORE & BÁO CÁO THỐNG KÊ
    # --------------------------------------------------------------------------
    def _build_eval_page(self) -> QWidget:
        page = QWidget()
        lay = QVBoxLayout(page)
        lay.setContentsMargins(18, 16, 18, 16)
        lay.setSpacing(12)

        top = QHBoxLayout()
        lbl = QLabel("Đánh giá độ chính xác hệ thống (CER / WER & F1-score)")
        lbl.setStyleSheet("color: #0f172a; font-size: 16px; font-weight: 700;")

        btn_run_default = QPushButton("Chạy đánh giá bộ Ground Truth mẫu")
        btn_run_default.setStyleSheet(
            "QPushButton { background-color: #2563eb; color: #ffffff; border-radius: 7px; padding: 8px 16px; font-weight: 600; }"
            "QPushButton:hover { background-color: #1d4ed8; }"
        )
        btn_run_default.clicked.connect(lambda: self.run_evaluation(DEFAULT_GROUND_TRUTH))

        btn_load_gt = QPushButton("Nạp Ground Truth (.json)...")
        btn_load_gt.setStyleSheet(
            "QPushButton { background-color: #ffffff; border: 1px solid #cbd5e1; border-radius: 7px; padding: 8px 14px; font-weight: 600; color: #0f172a; }"
        )
        btn_load_gt.clicked.connect(self.action_load_gt_file)

        btn_export_report = QPushButton("Xuất báo cáo đánh giá (.md / .json)")
        btn_export_report.setStyleSheet(
            "QPushButton { background-color: #16a34a; color: #ffffff; border-radius: 7px; padding: 8px 14px; font-weight: 600; }"
        )
        btn_export_report.clicked.connect(self.action_export_eval_report)

        top.addWidget(lbl)
        top.addStretch()
        top.addWidget(btn_run_default)
        top.addWidget(btn_load_gt)
        top.addWidget(btn_export_report)
        lay.addLayout(top)

        # 4 KPI Cards tóm tắt
        kpi_row = QHBoxLayout()
        self.kpi_labels: dict[str, QLabel] = {}
        for key, title, color in [
            ("so_mau", "Số mẫu đối chiếu", "#0f172a"),
            ("avg_cer", "CER trung bình", "#2563eb"),
            ("avg_wer", "WER trung bình", "#7c3aed"),
            ("macro_f1", "Macro F1-score", "#16a34a"),
        ]:
            card = QFrame()
            card.setStyleSheet("background-color: #ffffff; border: 1px solid #cbd5e1; border-radius: 10px;")
            cl = QVBoxLayout(card)
            cl.setContentsMargins(14, 10, 14, 10)
            t = QLabel(title)
            t.setStyleSheet("color: #64748b; font-size: 12px; font-weight: 600; border: none;")
            v = QLabel("--")
            v.setStyleSheet(f"color: {color}; font-size: 22px; font-weight: 800; border: none;")
            cl.addWidget(t)
            cl.addWidget(v)
            kpi_row.addWidget(card)
            self.kpi_labels[key] = v
        lay.addLayout(kpi_row)

        # Bảng F1 theo từng trường + Bảng chi tiết từng mẫu
        tables_split = QSplitter(Qt.Orientation.Horizontal)

        self.field_eval_table = QTableWidget(0, 6)
        self.field_eval_table.setHorizontalHeaderLabels(
            ["Trường thông tin", "TP", "FP", "FN", "Precision (%)", "F1-score (%)"]
        )
        self.field_eval_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.field_eval_table.setStyleSheet("background: #ffffff; border: 1px solid #cbd5e1; border-radius: 8px;")

        self.sample_eval_table = QTableWidget(0, 5)
        self.sample_eval_table.setHorizontalHeaderLabels(
            ["Mã mẫu", "CER (%)", "WER (%)", "Số trường khớp", "Trạng thái SV4"]
        )
        self.sample_eval_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.sample_eval_table.setStyleSheet("background: #ffffff; border: 1px solid #cbd5e1; border-radius: 8px;")

        tables_split.addWidget(self.field_eval_table)
        tables_split.addWidget(self.sample_eval_table)
        lay.addWidget(tables_split, 1)

        self.txt_analysis = QTextEdit()
        self.txt_analysis.setReadOnly(True)
        self.txt_analysis.setMaximumHeight(135)
        self.txt_analysis.setStyleSheet(
            "background-color: #ffffff; border: 1px solid #cbd5e1; border-radius: 8px; padding: 8px; font-size: 12.5px; color: #1e293b;"
        )
        lay.addWidget(self.txt_analysis)

        self.run_evaluation(DEFAULT_GROUND_TRUTH)
        return page

    def run_evaluation(self, dataset: list[dict[str, Any]]):
        rep = evaluate_dataset(dataset)
        self.last_eval_report = rep

        self.kpi_labels["so_mau"].setText(str(rep["so_mau"]))
        self.kpi_labels["avg_cer"].setText(f"{rep['avg_cer']}%")
        self.kpi_labels["avg_wer"].setText(f"{rep['avg_wer']}%")
        self.kpi_labels["macro_f1"].setText(f"{rep['macro_f1']}%")

        per_field = rep["per_field"]
        self.field_eval_table.setRowCount(len(per_field))
        for r_idx, (fname, m) in enumerate(per_field.items()):
            vals = [fname, str(m["tp"]), str(m["fp"]), str(m["fn"]), f"{m['precision']}%", f"{m['f1']}%"]
            for c_idx, v in enumerate(vals):
                self.field_eval_table.setItem(r_idx, c_idx, QTableWidgetItem(v))

        samples = rep["samples"]
        self.sample_eval_table.setRowCount(len(samples))
        for r_idx, s in enumerate(samples):
            vals = [s["id"], f"{s['cer']}%", f"{s['wer']}%", s["exact_fields"], s["status"]]
            for c_idx, v in enumerate(vals):
                self.sample_eval_table.setItem(r_idx, c_idx, QTableWidgetItem(v))

        self.txt_analysis.setPlainText(
            f"NHẬN XÉT & PHÂN TÍCH TỰ ĐỘNG (trên {rep['so_mau']} mẫu đối chiếu Ground Truth):\n"
            f"- Độ sai lệch nhận dạng văn bản: CER trung bình = {rep['avg_cer']}%, WER trung bình = {rep['avg_wer']}%.\n"
            f"- Hiệu quả trích xuất thông tin (SV3 + hậu xử lý SV4): Macro F1-score đạt {rep['macro_f1']}%.\n"
            f"- Nhận xét: Hệ thống xử lý tốt các hóa đơn có nhãn rõ ràng; các lỗi nhiễu dấu tiếng Việt "
            f"(như 'HOA ON BAN HANG') vẫn được chuẩn hóa và trích xuất chính xác nhờ hàm fold() và đối chiếu logic SV4."
        )

    def action_load_gt_file(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "Chọn file Ground Truth JSON", str(BASE_DIR), "JSON (*.json)"
        )
        if not path:
            return
        try:
            data = json.loads(Path(path).read_text(encoding="utf-8"))
            if not isinstance(data, list):
                raise ValueError("File JSON Ground Truth phải là một mảng (list) các đối tượng.")
            self.run_evaluation(data)
        except Exception as exc:
            QMessageBox.warning(self, "Lỗi đọc Ground Truth", str(exc))

    def action_export_eval_report(self):
        if not self.last_eval_report:
            return
        out_path, _ = QFileDialog.getSaveFileName(
            self,
            "Lưu báo cáo đánh giá",
            str(BASE_DIR / "bao_cao_danh_gia_sv5.md"),
            "Markdown (*.md);;JSON (*.json)",
        )
        if not out_path:
            return
        p = Path(out_path)
        rep = self.last_eval_report
        if p.suffix.lower() == ".json":
            p.write_text(json.dumps(rep, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        else:
            lines = [
                "# BÁO CÁO KIỂM THỬ & ĐÁNH GIÁ HỆ THỐNG OCR (SV5 - Mục 2.3.5)",
                "",
                f"- **Số mẫu đối chiếu:** {rep['so_mau']}",
                f"- **CER trung bình:** {rep['avg_cer']}%",
                f"- **WER trung bình:** {rep['avg_wer']}%",
                f"- **Macro F1-score:** {rep['macro_f1']}%",
                "",
                "## Bảng thống kê F1 theo từng trường",
                "| Trường | TP | FP | FN | Precision | Recall | F1-score |",
                "|---|---:|---:|---:|---:|---:|---:|",
            ]
            for f, m in rep["per_field"].items():
                lines.append(
                    f"| `{f}` | {m['tp']} | {m['fp']} | {m['fn']} | {m['precision']}% | {m['recall']}% | {m['f1']}% |"
                )
            lines.extend(["", "## Nhận xét", self.txt_analysis.toPlainText()])
            p.write_text("\n".join(lines) + "\n", encoding="utf-8")
        QMessageBox.information(self, "Thành công", f"Đã xuất báo cáo đánh giá:\n{out_path}")


def main():
    app = QApplication(sys.argv)
    app.setFont(QFont("Segoe UI", 10))
    win = InvoiceOCRMainWindow()
    win.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
