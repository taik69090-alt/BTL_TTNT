"""Chạy từ thư mục SV4_2.3.4 bằng python -m unittest discover -s scripts -v"""
import json
import unittest
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory

if __package__:
    from .postprocess import vnd, tax_code, parse_date, validate_invoice, process, run
else:
    from postprocess import vnd, tax_code, parse_date, validate_invoice, process, run

REF = date(2026, 12, 15)
ROOT = Path(__file__).resolve().parents[1]


def check(text="", **kwargs):
    fields = {"ngay_lap": "10/8/2020", "tong_tien": 100000, **kwargs}
    return validate_invoice(fields, text, REF)


class Money(unittest.TestCase):
    def test_vnd(self):
        for x in ("1 200 000", "1,200,000", "1.200.000 đ", "VND 1200000", 1200000):
            self.assertEqual(vnd(x), 1200000)

    def test_invalid_amount(self):
        for x in ("7 97.000đ", "1.200,000", "12,34", "-500", True, "178,OOO", "600.00 USD"):
            self.assertIsNone(vnd(x))

    def test_missing_vs_zero(self):
        self.assertIn("thieu_tong_tien", check(tong_tien=None)["canh_bao"])
        self.assertEqual(check(tong_tien=0)["canh_bao"], ["tong_bang_0"])

    def test_usd(self):
        r = check(tong_tien="600,00", don_vi_tien="USD")
        self.assertEqual(r["canh_bao"], ["ngoai_pham_vi_vnd"])
        self.assertEqual(r["goc"]["tong_tien"], "600,00")

    def test_warehouse(self):
        self.assertEqual(check(loai_bieu_mau="Phiếu xuất kho", tong_tien=None)["trang_thai"], "KHONG_AP_DUNG")

    def test_total_with_vat(self):
        self.assertEqual(check("Tổng cộng (đã gồm VAT): 114,800", tong_tien=None)["tong_tien"],114800)

    def test_split_total(self):
        self.assertEqual(check("Tổng thanh toán\n35 000đ", tong_tien=None)["tong_tien"], 35000)

    def test_ambiguous(self):
        r = check("Tổng cộng: 7 97.000đ\nTổng số thanh toán: 97.000đ", tong_tien=7)
        self.assertEqual(r["tong_tien"],7)
        self.assertIn("lech_nhan_tong",r["canh_bao"])
        self.assertEqual(r["doi_chieu"][0]["chenh_lech"],-96993)

    def test_two_sources(self):
        r = check("Tổng cộng: 10.000\nTổng tiền: 20.000", tong_tien=None)
        self.assertIn("nhieu_tong_tien",r["canh_bao"])
        self.assertIsNone(r["tong_tien"])

    def test_payment(self):
        self.assertEqual(check(tien_khach_dua=120000,tien_tra_lai=20000)["trang_thai"],"KHOP")

    def test_vinid(self):
        r = check("Tiền mặt 39.900\nVinID 3.000\nTiền trả lại 0",tong_tien=42900)
        self.assertEqual(r["trang_thai"],"KHOP")

    def test_bad_change(self):
        r = check(tien_khach_dua=120000, tien_tra_lai=2500,tong_tien=114800)
        self.assertEqual(r["doi_chieu"][0]["chenh_lech"],-2700)
        self.assertIn("lech_tien_thoi",r["canh_bao"])

    def test_missing_change(self):
        self.assertEqual(check(tien_khach_dua=100000)["trang_thai"], "CHUA_DOI_CHIEU")

    def test_unknown_cash(self):
        r = check("TIEN KHACH TRA 100.000\nTIEN MAT .000. 4\nTIEN TRA LAI 5.000")
        self.assertFalse(r["doi_chieu"])
        self.assertIn("sai_tien_khach_dua", r["canh_bao"])


class Items(unittest.TestCase):
    def setUp(self):
        self.items = [dict(so_luong="1,25",don_gia="80.000",thanh_tien=100000)]

    def test_discount_and_tax(self):
        r=check(mat_hang=self.items,du_dong_hang=True,chiet_khau=10000,tien_thue=9000,da_gom_thue=False,tong_tien=99000)
        self.assertEqual(r["trang_thai"],"KHOP")

    def test_tax_included(self):
        r=check(mat_hang=self.items,du_dong_hang=True,tien_thue=9000,da_gom_thue=True)
        self.assertEqual(r["trang_thai"],"KHOP")

    def test_unknown_vat_basis(self):
        r=check(mat_hang=self.items,du_dong_hang=True,tien_thue=9000)
        self.assertIn("chua_ro_dieu_chinh",r["canh_bao"])

    def test_partial_lines(self):
        r=check(mat_hang=self.items,du_dong_hang=False,tong_tien=300000)
        self.assertEqual(r["trang_thai"],"CHUA_DOI_CHIEU")

    def test_wrong_item(self):
        self.items[0]["thanh_tien"]=110000
        r=check(mat_hang=self.items,du_dong_hang=True)
        self.assertEqual(r["canh_bao"],["lech_dong_hang","lech_tong_dong"])

    def test_missing_line_amount(self):
        del self.items[0]["thanh_tien"]
        r=check(mat_hang=self.items,du_dong_hang=True)
        self.assertIn("thieu_thanh_tien",r["canh_bao"])
        self.assertFalse(r["doi_chieu"])


class Dates(unittest.TestCase):
    def test_formats(self):
        for s in ["9/8/2020","09.08.2020","9-8-2020","2020-08-09","Ngày 09 tháng 8 năm 2020"]:
            self.assertEqual(parse_date(s,REF),("2020-08-09",None))

    def test_bad_calendar(self):
        for s in ("46/08/2020","31/04/2020","29/02/2023"):
            self.assertEqual(parse_date(s,REF),(None,"ngay_sai"))

    def test_leap(self):
        self.assertEqual(parse_date("29/2/2024",REF),("2024-02-29",None))

    def test_future(self):
        self.assertEqual(parse_date("15/08/2030",REF),("2030-08-15","ngay_tuong_lai"))

    def test_missing(self):
        self.assertEqual(parse_date(None,REF),(None,"thieu_ngay"))

    def test_year_length(self):
        self.assertEqual(parse_date("17/08/202",REF),(None,"sai_dinh_dang_ngay"))


class TaxCodes(unittest.TestCase):
    def test_leading_zero(self):
        self.assertEqual(tax_code("0309129418"),"0309129418")

    def test_branch(self):
        for s in ("0309129418-115","0309129418115","0309129418 - 115"):
            self.assertEqual(tax_code(s),"0309129418-115")

    def test_bad_code(self):
        for x in ("03091294I8-115","123456789","123456789012","1234567890-1","0309129418-1155",1234567890):
            self.assertIsNone(tax_code(x))

    def test_optional(self):
        self.assertEqual(check("SĐT: 0123456789")["canh_bao"],[])
        self.assertIsNone(check("8700062791")["ma_so_thue"])

    def test_required(self):
        self.assertEqual(check(bat_buoc_mst=True)["canh_bao"],["thieu_mst"])

    def test_label(self):
        self.assertEqual(check("Mã số thuế: 0309129418-115")["ma_so_thue"],"0309129418-115")

    def test_conflict(self):
        r=check("MST: 5700662791",ma_so_thue="0309129418")
        self.assertIn("mst_khong_thong_nhat",r["canh_bao"])
        self.assertIsNone(r["ma_so_thue"])


class Integration(unittest.TestCase):
    def test_sv3(self):
        r=process({"text":"HÓA ĐƠN\nNgày: 3/2/2024\nTổng tiền: 8.800.000"},REF)
        self.assertEqual((r["ngay_lap"],r["tong_tien"]),("2024-02-03",8800000))

    def test_sv3_aliases(self):
        r=process({"loai":"phieu_thu","ngay":"2020-10-01","tong":42000,"so":"PT123","canh_bao":["x"]},REF)
        self.assertEqual((r["so_chung_tu"],r["canh_bao"]),("PT123",["x"]))

    def test_jsonl(self):
        with TemporaryDirectory() as tmp:
            out=Path(tmp)/"ket_qua.jsonl"
            rows=run(ROOT/"examples"/"mau.jsonl",out,REF)
            self.assertEqual(rows,[json.loads(line) for line in out.read_text(encoding="utf-8").splitlines()])
            self.assertEqual(rows[0]["trang_thai"],"KHOP")
            self.assertIn("lech_tong_dong",rows[1]["canh_bao"])
            self.assertEqual(rows[-1]["canh_bao"],["ngay_sai"])

    def test_no_overwrite(self):
        with self.assertRaises(ValueError):
            run(Path("same"), Path("same"), REF)


if __name__=="__main__":
    unittest.main()
