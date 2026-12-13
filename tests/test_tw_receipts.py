"""python3 -m unittest discover -s skills/tw-receipts/tests"""
import json, os, sys, tempfile, unittest, zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "scripts"))
from taxid import valid
import extract, build

INBOX = os.path.join(HERE, "..", "fixtures", "inbox")


class TaxId(unittest.TestCase):
    def test_official_examples(self):
        # 財政部範例：舊制 04595257；新制（只被 5 整除）04595252；第 7 碼為 7：10458575、10458574、新制 10458570
        for t in ("04595257", "04595252", "10458575", "10458574", "10458570", "22099131"):
            self.assertTrue(valid(t), t)

    def test_invalid(self):
        for t in ("04595258", "12345678", "41403728", "1234567", "abcdefgh", "", None):
            self.assertFalse(valid(t), t)


class Carrier(unittest.TestCase):
    def test_new_order_with_header(self):
        text = ("表頭=M|載具自訂名稱|載具號碼|發票日期|商店統編|商店店名|發票號碼|總金額|發票狀態|\n明細=D|發票號碼|小計|品項名稱|\n"
                "M|手機條碼|/AB12C3D|20261202|73960310|巷口咖啡|QK31200415|130|開立|\nD|QK31200415|65.00|熱拿鐵|\nD|QK31200415|65.00|熱拿鐵|\n")
        [r] = extract.parse_carrier_pipe(text, "a.csv")
        self.assertEqual((r["date"], r["seller_id"], r["store"], r["invoice_no"], r["amount"], r["status"], r["items"]),
                         ("2026-12-02", "73960310", "巷口咖啡", "QK31200415", 130, "開立", "熱拿鐵、熱拿鐵"))

    def test_old_order_without_header(self):
        [r] = extract.parse_carrier_pipe("M|開立|ZZ00000050|20130111|97162640|新北市第1000號門市|手機條碼|/WYY+.,HG|97\n"
                                         "D|ZZ00000050|42.00|拿鐵熱咖啡(中)\n", "b.csv")
        self.assertEqual((r["invoice_no"], r["date"], r["amount"], r["status"], r["items"]),
                         ("ZZ00000050", "2013-01-11", 97, "開立", "拿鐵熱咖啡(中)"))

    def test_big5_file(self):
        with tempfile.NamedTemporaryFile("wb", suffix=".csv", delete=False) as f:
            f.write("M|手機條碼|/X|20261201|73960310|巷口咖啡|QK00000001|50|開立\n".encode("cp950"))
        try:
            self.assertEqual(extract.parse_csv(f.name)[0]["store"], "巷口咖啡")
        finally:
            os.unlink(f.name)

    def test_comma_table(self):
        rows = extract.parse_carrier_table("發票日期,商店名稱,發票號碼,金額\n2026/12/03,好飽便當,QK31200877,95\n", "c.csv")
        self.assertEqual((rows[0]["date"], rows[0]["amount"]), ("2026-12-03", 95))

    def test_roc_date(self):
        self.assertEqual(extract.norm_date("1151205"), "2026-12-05")
        self.assertEqual(extract.norm_date("115/12/05"), "2026-12-05")


class Classify(unittest.TestCase):
    def rows(self, *rs):
        return build.classify([dict(r) for r in rs], "78220482")

    def test_kinds(self):
        corp, gen, bad_seller, void, other_buyer = self.rows(
            {"date": "2026-12-01", "store": "光華電腦", "seller_id": "17874421", "buyer_id": "78220482", "invoice_no": "RT-1", "amount": 1280},
            {"date": "2026-12-02", "store": "巷口咖啡", "seller_id": "73960310", "invoice_no": "QK1", "amount": 130},
            {"date": "2026-12-03", "store": "斗大文具", "seller_id": "41403728", "buyer_id": "78220482", "invoice_no": "RV1", "amount": 345},
            {"date": "2026-12-04", "store": "鄰里超市", "invoice_no": "RB1", "amount": 216, "status": "作廢"},
            {"date": "2026-12-05", "store": "別人公司", "buyer_id": "04595257", "invoice_no": "RB2", "amount": 10},
        )
        self.assertEqual([r["kind"] for r in (corp, gen, bad_seller, void, other_buyer)],
                         ["corporate", "general", "manual", "manual", "manual"])
        self.assertTrue(bad_seller["counted"])
        self.assertFalse(void["counted"])
        self.assertEqual((corp["category"], gen["category"]), ("設備", "餐費"))

    def test_duplicate_keeps_buyer_id(self):
        csv_row, photo = self.rows({"date": "2026-12-01", "invoice_no": "RT40028816", "amount": 1280, "source": "載具CSV"},
                                   {"date": "2026-12-01", "invoice_no": "RT-40028816", "amount": 1280, "buyer_id": "78220482"})
        self.assertEqual((photo["kind"], photo["counted"], csv_row["counted"]), ("corporate", True, False))

    def test_duplicate_not_counted(self):
        a, b = self.rows({"date": "2026-12-01", "invoice_no": "AB-12345678", "amount": 100},
                         {"date": "2026-12-01", "invoice_no": "AB12345678", "amount": 100})
        self.assertTrue(a["counted"])
        self.assertFalse(b["counted"])


class EndToEnd(unittest.TestCase):
    def test_fixtures(self):
        import contextlib, io
        with contextlib.redirect_stdout(io.StringIO()) as out:
            sys.argv = ["extract.py", INBOX]
            extract.main()
        ex = json.loads(out.getvalue())
        got = {r["invoice_no"]: r for r in ex["rows"]}
        self.assertEqual(len(ex["images"]), 3)
        self.assertEqual(got["RU-21550307"]["amount"], 1050)  # PDF
        self.assertEqual(got["RU-21550307"]["buyer_id"], "78220482")
        self.assertEqual(got["RB70112233"]["status"], "作廢")
        rows = build.classify(ex["rows"], "78220482")
        s = build.summarize(rows)
        self.assertEqual((s["total"], s["corporate"]), (2000 + 1050, 1050))
        with tempfile.TemporaryDirectory() as d:
            build.build_xlsx(f"{d}/x.xlsx", rows, s)
            build.build_html(f"{d}/s.html", rows, s, "阿班工作室", "78220482", "2026 年 12 月", "x.xlsx")
            with zipfile.ZipFile(f"{d}/x.xlsx") as z:
                self.assertEqual(len([n for n in z.namelist() if n.startswith("xl/worksheets/")]), 4)
                import xml.dom.minidom
                for n in z.namelist():
                    if n.endswith(".xml") or n.endswith(".rels"):
                        xml.dom.minidom.parseString(z.read(n))  # 每個 XML 都要合法
            self.assertIn(">3,050<", open(f"{d}/s.html", encoding="utf-8").read())


if __name__ == "__main__":
    unittest.main()
