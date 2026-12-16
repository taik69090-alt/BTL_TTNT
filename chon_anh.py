"""Chọn hóa đơn để chạy trích xuất và hậu xử lý. Dùng OCR của nhóm cho ảnh khớp mã SHA-256."""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
from datetime import date, datetime
from pathlib import Path
from scripts.postprocess import process, fold

BASE = Path(__file__).resolve().parent
SAMPLES = BASE / 'anh_mau'
DATA = BASE / 'du_lieu'
EXT = {'.jpg', '.jpeg', '.png', '.bmp', '.tif', '.tiff', '.webp'}


def choose():
    try:
        import tkinter as tk
        from tkinter.filedialog import askopenfilename
        root = tk.Tk()
        root.withdraw()
        try:
            name = askopenfilename(parent=root, title='Chọn một ảnh hóa đơn',
                                   initialdir=str(SAMPLES),
                                   filetypes=[('Ảnh hóa đơn', ' '.join('*'+s for s in sorted(EXT))),
                                              ('Tất cả', '*.*')])
        finally:
            root.destroy()
    except (RuntimeError, ImportError, OSError):
        name = input("Dán đường dẫn tới ảnh hoặc nhấn Enter để thoát: ").strip().strip('"')
    except Exception as err:
        if type(err).__name__ != 'TclError':
            raise
        name = input("Nhập đường dẫn ảnh: ").strip().strip('"')
    return Path(name) if name else None


def cached(path):
    index = json.loads((DATA / 'anh_mau.json').read_text(encoding='utf-8'))
    digest = hashlib.sha256(path.read_bytes()).hexdigest()
    key = index.get(digest)
    if not key:
        return None
    with (DATA / 'metadata' / 'ocr_results.jsonl').open(encoding='utf-8') as f:
        for line in f:
            row = json.loads(line)
            if row['image_id'] == key:
                return row
    return None


def new_ocr(path):
    exe = os.environ.get('TESSERACT_CMD') or shutil.which('tesseract')
    if not exe and os.name == 'nt':
        for folder in ('ProgramFiles','ProgramFiles(x86)','LOCALAPPDATA'):
            if not os.getenv(folder):
                continue
            for sub in ('Tesseract-OCR', 'Programs/Tesseract-OCR'):
                target = Path(os.environ[folder]) / sub / 'tesseract.exe'
                if target.is_file():
                    exe = str(target)
                    break
    if not exe:
        raise RuntimeError('Ảnh mới cần Tesseract OCR. Xem HUONG_DAN.txt hoặc chạy py chon_anh.py --mau để thử các ảnh kèm theo.')
    def call(args, data=None):
        p = subprocess.run([exe, *args], input=data, capture_output=True,timeout=120)
        if p.returncode:
            raise RuntimeError('Tesseract không đọc được ảnh. '+p.stderr.decode('utf-8','replace').strip()[:400])
        return p.stdout.decode('utf-8','replace').strip()
    languages = set(call(['--list-langs']).splitlines())
    lang = '+'.join(x for x in ('vie','eng') if x in languages)
    if not lang:
        raise RuntimeError('Tesseract cần dữ liệu ngôn ngữ vie hoặc eng.')
    if 'vie' not in languages:
        print('Lưu ý: Tesseract chỉ có eng cho lần chạy này. Có thể nhận sai chữ tiếng Việt.')
    pixels = path.read_bytes()
    def attempt(mode):
        raw = call(['stdin','stdout','-l',lang,'--psm',mode],pixels)
        lines = []
        for line in raw.splitlines():
            # Sửa riêng biến thể của nhãn. Không thay chữ số trong giá trị.
            norm = fold(line)
            if re.match(r"^tong tien phat t[.]toan\b", norm):
                line = re.sub(r"^tong tien phat t[.]toan", "tong tien phai t.toan", norm)
            lines.append(line)
        row = dict(image_id=path.name, text="\n".join(lines), text_original=raw,
                   baseline=f"tesseract {lang} --psm {mode}", status="ok" if raw else "empty")
        result = process(row, date.today())
        # Chọn cách đọc có nhiều trường và bằng chứng đối chiếu hơn.
        score = (int(result['tong_tien'] is not None)*3 +
                 int(result['ngay_lap'] is not None) + int(result['ma_so_thue'] is not None) +
                 2*int(bool(result['doi_chieu'])) + int(bool(raw)))
        return score, row
    best = attempt('6')
    if best[0] < 6:
        best = max(best,attempt('11'),key=lambda x: x[0])
    return best[1]


def money(n):
    return 'Chưa xác định' if n is None else f"{n:,}".replace(',','.')+' đ'


def check_image(path, force=False, ref=None, output=None):
    path = path.expanduser().resolve()
    if not path.is_file() or path.suffix.lower() not in EXT:
        raise ValueError('Hãy chọn tệp ảnh JPG, PNG, BMP, TIFF hoặc WebP tồn tại trên máy.')
    print('\nẢnh được chọn:',path.name,flush=True)
    record = None if force else cached(path)
    if record is not None:
        origin = 'Văn bản OCR mục 2.3.2, ảnh trùng khớp theo SHA-256'
        when = ref or date(2026,12,15)
    else:
        print('Đang chạy Tesseract trên ảnh...',flush=True)
        record = new_ocr(path)
        origin = 'OCR trực tiếp bằng '+record['baseline']
        when = ref or date.today()
    row = process(record,when)
    print('Nguồn:',origin)
    print('Ngày lập:',row['ngay_lap'] or 'Chưa xác định')
    print('Tổng tiền:',money(row['tong_tien']))
    print('Mã số thuế:',row['ma_so_thue'] or 'Chưa xác định')
    for c in row["doi_chieu"]:
        print('Đối chiếu:',money(c['doi_chieu']), ' | Chênh lệch:',money(c['chenh_lech']))
    print('Trạng thái:',row['trang_thai'])
    print('Cảnh báo:',', '.join(row['canh_bao']) or 'Không có')
    folder = output or BASE/'results'/'anh_da_chon'/datetime.now().strftime('%Y%m%d_%H%M%S_%f')
    folder.mkdir(parents=True,exist_ok=True)
    detail = dict(tep_anh=path.name,nguon=origin,ngay_doi_chieu=when.isoformat(),
                  van_ban_ocr=record.get('text_original',record['text']),ket_qua=row)
    if detail['van_ban_ocr'] != record['text']:
        detail['van_ban_sau_chuan_nhan'] = record['text']
    result_file = folder/(path.stem+'.json')
    result_file.write_text(json.dumps(detail,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
    print('Đã lưu:',result_file)
    return row


def main():
    cli=argparse.ArgumentParser(description=__doc__)
    args_group=cli.add_mutually_exclusive_group()
    args_group.add_argument('anh',type=Path,nargs='?',help='Đường dẫn đến một ảnh')
    args_group.add_argument('--mau',action='store_true',help='Chạy các ảnh mẫu, bỏ qua cửa sổ chọn ảnh')
    cli.add_argument('--ocr-moi',action='store_true',help='Buộc nhận dạng lại bằng Tesseract')
    cli.add_argument('--as-of',type=date.fromisoformat,help='Mốc so sánh ngày YYYY-MM-DD')
    args=cli.parse_args()
    paths = sorted(SAMPLES.glob('*.jpg')) if args.mau else [args.anh or choose()]
    if not paths or paths[0] is None:
        print('Chưa chọn ảnh.')
        return 0
    out=BASE/'results'/'anh_da_chon'/datetime.now().strftime('%Y%m%d_%H%M%S_%f')
    for path in paths:
        try:
            check_image(path,args.ocr_moi,args.as_of,out)
        except (OSError,ValueError,RuntimeError,subprocess.TimeoutExpired) as exc:
            print('Không thể xử lý:',exc, file=sys.stderr)
            return 1
    return 0


if __name__=='__main__':
    sys.exit(main())
