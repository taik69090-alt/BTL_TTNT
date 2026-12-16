"""Chạy lại thí nghiệm mục 2.3.4 từ TTNTn12.zip hoặc thư mục OCR_Invoice_Project."""
import argparse
import json
import re
import shutil
from contextlib import contextmanager
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

if __package__:
    from .postprocess import fold, run, summary, validate_invoice
else:
    from postprocess import fold, run, summary, validate_invoice

BASE = Path(__file__).resolve().parents[1]
OCR = "metadata/ocr_results.jsonl"
LABELS = "dataset/raw/sroie/annotations.jsonl"


@contextmanager
def source(path):
    if path.is_dir():
        yield path / OCR, path / LABELS
        return
    # Không giải nén ảnh, môi trường ảo hoặc chương trình trong tệp ZIP.
    with ZipFile(path) as z, TemporaryDirectory() as temp:
        out = []
        for name in (OCR, LABELS):
            matches = [p for p in z.namelist() if p==name or p.endswith("/"+name)]
            if len(matches)!=1:
                raise ValueError(f"Cần đúng một tệp {name}, tìm thấy {len(matches)}.")
            target = Path(temp) / Path(name).name
            with z.open(matches[0]) as reader, target.open("wb") as writer:
                shutil.copyfileobj(reader, writer)
            out.append(target)
        yield tuple(out)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("du_an", nargs="?", default=BASE/"du_lieu", type=Path, help="TTNTn12.zip hoặc đường dẫn đến OCR_Invoice_Project")
    parser.add_argument("--as-of", type=date.fromisoformat, default=date(2026,12,15))
    parser.add_argument("--out", type=Path, default=BASE/"results"/"chay_lai")
    args = parser.parse_args()
    with source(args.du_an) as (ocr, labels):
        with ocr.open(encoding="utf-8-sig") as file:
            data = [json.loads(s) for s in file if s.strip()]
        ids = {r["image_id"] for r in data}
        if not data or len(ids) != len(data):
            raise ValueError("Thiếu dữ liệu OCR hoặc trùng mã ảnh.")
        # Dữ liệu tham chiếu chỉ dùng sau khi thu được kết quả.
        rows = run(ocr, args.out/"kiem_tra.jsonl", args.as_of)
        report = summary(rows)
        label_ids, with_tax, accepted = set(), set(), set()
        with labels.open(encoding="utf-8-sig") as file:
            for s in file:
                if not s.strip():
                    continue
                truth = json.loads(s)
                key = Path(truth["image"]).name
                if key not in ids or truth.get("split")!="test":
                    continue
                label_ids.add(key)
                labels_mst = [cell["text"] for cell in truth["ocr"]
                              if re.search(r"\b(?:mst|ma so thue)\b", fold(cell["text"]))]
                if labels_mst:
                    with_tax.add(key)
                    # Kiểm tra riêng trên nhãn gốc, không ghi ngược vào kết quả OCR.
                    probed = validate_invoice({}, "\n".join(labels_mst), args.as_of)
                    if probed["ma_so_thue"] is not None:
                        accepted.add(key)
        report.update(ngay_doi_chieu=args.as_of.isoformat(),
                      cau_hinh=sorted({r.get("baseline", "") for r in data}),
                      so_anh_thuoc_tap_test=len(label_ids),
                      so_anh_co_nhan_mst_tham_chieu=len(with_tax),
                      so_anh_doc_duoc_mst_khi_thu_rieng_nhan_goc=len(accepted),
                      anh_co_nhan_mst_tham_chieu=sorted(with_tax),
                      so_anh_khop_tien_nhung_thieu_ngay=sum(
                          "thieu_ngay" in row["canh_bao"] and any(
                              c["phep"]=="thanh_toan" and c["chenh_lech"]==0 for c in row["doi_chieu"]
                          ) for row in rows))
        text = json.dumps(report,indent=2,ensure_ascii=False)
        (args.out/"thong_ke.json").write_text(text+"\n",encoding="utf-8")
        print(text)


if __name__=="__main__":
    main()
