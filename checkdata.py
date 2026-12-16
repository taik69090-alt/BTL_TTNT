from pathlib import Path
import sys

# Đường dẫn dữ liệu, tính từ thư mục dự án để không phụ thuộc terminal hiện tại
PROJECT_DIR = Path(__file__).resolve().parents[1]
IMAGE_DIR = PROJECT_DIR / "dataset/raw/sroie/images"
ANNOTATION_FILE = PROJECT_DIR / "dataset/raw/sroie/annotations.jsonl"

sys.stdout.reconfigure(errors="backslashreplace")

# Kiểm tra thư mục ảnh
if not IMAGE_DIR.exists():
    print("Khong tim thay thu muc anh:", IMAGE_DIR)
    raise SystemExit

# Thống kê ảnh
image_files = [
    file for file in IMAGE_DIR.iterdir()
    if file.is_file() and file.suffix.lower() in [".jpg", ".jpeg"]
]

print("===== THONG KE DU LIEU ANH =====")
print("Tong so anh JPG:", len(image_files))

# Kiểm tra file annotation
print("\n===== KIEM TRA ANNOTATION =====")

if ANNOTATION_FILE.exists():
    print("Tim thay file:", ANNOTATION_FILE.name)
    print("Dung luong:", ANNOTATION_FILE.stat().st_size, "bytes")

    # Đọc thử nội dung, chưa phân tích cấu trúc
    content = ANNOTATION_FILE.read_text(
        encoding="utf-8-sig",
        errors="replace"
    )

    lines = content.splitlines()

    print("Tong so dong:", len(lines))
    print("\n===== 30 DONG DAU TIEN =====")

    for line in lines[:30]:
        print(line)
else:
    print("Khong tim thay file annotation!")
    print("Hay sua lai duong dan ANNOTATION_FILE.")