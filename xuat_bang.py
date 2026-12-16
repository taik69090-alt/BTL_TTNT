"""Xuất bảng đọc nhanh từ kết quả của mục 2.3.4, dùng được với Excel."""
from pathlib import Path
import json
import csv
import argparse

BASE = Path(__file__).resolve().parents[1]


def csv_value(v):
    if v is None:
        return ''
    if isinstance(v, str) and v.lstrip().startswith(('=', '+', '-', '@')):
        return "'"+v
    return v


def export(src,dst):
    if src.resolve()==dst.resolve():
        raise ValueError('Chọn tệp đầu ra khác tệp đầu vào.')
    dst.parent.mkdir(parents=True,exist_ok=True)
    with src.open(encoding='utf-8-sig') as inp, dst.open('w',encoding='utf-8-sig',newline='') as out:
        w=csv.writer(out)
        w.writerow(['Mã ảnh','Ngày từ SV3','Ngày chuẩn','Tổng từ SV3 (đ)','Tổng sau xử lý (đ)',
                    'Nguồn tổng','Mã số thuế','Trạng thái','Cảnh báo','Đối chiếu và độ lệch (đ)'])
        for line in inp:
            if not line.strip():
                continue
            r=json.loads(line)
            checks=' / '.join(f"{c['phep']} {c['ghi_nhan']} - {c['doi_chieu']} = {c['chenh_lech']}" for c in r['doi_chieu'])
            data=[r['image_id'],r['goc']['ngay_lap'],r['ngay_lap'],r['goc']['tong_tien'],
                  r['tong_tien'],r['nguon_tong'],r['ma_so_thue'],r['trang_thai'],
                  ', '.join(r['canh_bao']),checks]
            w.writerow([csv_value(v) for v in data])


if __name__=='__main__':
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument("nguon",type=Path,nargs='?',default=BASE/'results'/'kiem_tra_193.jsonl')
    cli.add_argument('-o',type=Path,default=BASE/'results'/'chi_tiet_193.csv')
    args=cli.parse_args()
    export(args.nguon,args.o)
    print("Đã ghi",args.o)
