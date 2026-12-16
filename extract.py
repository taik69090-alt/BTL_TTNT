import re
import json
import unicodedata


def remove_accents(text):
    text = unicodedata.normalize("NFD", text)
    text = "".join(c for c in text if unicodedata.category(c) != "Mn")
    return text.replace("đ", "d").replace("Đ", "D")


def clean_text(text):
    text = text.replace("\r", "\n")
    text = re.sub(r'[ \t]+', ' ', text)
    return remove_accents(text).strip()


def detect_document_type(text):
    t = text.lower()
    if "phieu thu" in t:
        return "Phiếu thu"
    if "phieu chi" in t:
        return "Phiếu chi"
    if "phieu xuat kho" in t:
        return "Phiếu xuất kho"
    if "hoa don" in t:
        return "Hóa đơn"
    if "thanh toan" in t:
        return "Phiếu thanh toán"
    return "Không xác định"


def extract_document_number(text):
    pattern = r'\b(?:So phieu|So hoa don|So chung tu|So|No)\b\s*[:：.]?\s*([A-Za-z0-9/-]+)'
    m = re.search(pattern, text, re.IGNORECASE)
    return m.group(1) if m else None


def extract_date(text):
    # Ưu tiên ngày có nhãn "Ngay", sau đó mới tìm ngày bất kỳ
    m = re.search(r'Ngay\s*[:：]?\s*(\d{1,2}[/-]\d{1,2}[/-]\d{2,4})', text, re.IGNORECASE)
    if m:
        return m.group(1)
    m = re.search(r'\b\d{1,2}[/-]\d{1,2}[/-]\d{2,4}\b', text)
    return m.group() if m else None


def extract_total(text):
    pattern = r'(?:Tong tien|Tong cong|Cong tien hang|So tien)\s*[:：]?\s*([\d.,]+)'
    m = re.search(pattern, text, re.IGNORECASE)
    if m:
        digits = re.sub(r'[.,]', '', m.group(1))
        return int(digits) if digits else None
    return None


def extract_information(ocr_text):
    text = clean_text(ocr_text)
    return {
        "loai_bieu_mau": detect_document_type(text),
        "so_chung_tu": extract_document_number(text),
        "ngay_lap": extract_date(text),
        "tong_tien": extract_total(text),
    }


if __name__ == "__main__":
    ocr_text = """
    HOA DON BAN HANG
    So: HD001
    Ngay: 12/08/2026
    Ten hang: Dien thoai
    So luong: 2
    Don gia: 5000000
    Tong tien: 10000000
    """
    print(json.dumps(extract_information(ocr_text), ensure_ascii=False, indent=4))