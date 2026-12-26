import os, shutil, sys, tempfile, unittest
from datetime import date
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from core import Store
import breakage, reports

TEMPLATE = os.path.join(os.path.dirname(__file__), "..", "template.xlsx")


class BreakageTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        p = os.path.join(self.tmp, "x.xlsx")
        shutil.copy(TEMPLATE, p)
        self.s = Store(p)
        self.s.add_item("A1", "كاسة", "أدوات", "قطعة", 100, 1000, 5, carton=12)
        self.s.add_item("B1", "صحن", "أدوات", "قطعة", 50, 2500, 5)

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def bal(self):
        return {i["name"]: i["balance"] for i in self.s.all()["items"]}

    def test_saves_lines_but_does_not_touch_stock(self):
        n = breakage.add(self.s, date.today(), "المطبخ", "غسيل", [{"item": "كاسة", "qty": 2, "unit": "كارتون"}, {"item": "صحن", "qty": 3}])
        self.assertEqual(n, 2)
        d = self.s.all()
        self.assertEqual(self.bal(), {"كاسة": 100, "صحن": 50})            # الرصيد ما تغيّر
        self.assertEqual(d["moves"], [])                                   # وما تسجل حركة
        self.assertEqual([(b["item"], b["qty"], b["dept"], b["price"], b["value"]) for b in d["breakage"]],
                         [("كاسة", 24, "المطبخ", 1000, 24000), ("صحن", 3, "المطبخ", 2500, 7500)])

    def test_price_is_kept_at_record_time(self):
        breakage.add(self.s, date.today(), "البار", "", [{"item": "صحن", "qty": 2}])
        self.s.update_item("B1", "أدوات", "قطعة", 9000, 5)
        self.assertEqual(self.s.all()["breakage"][0]["price"], 2500)

    def test_bad_input_saves_nothing(self):
        for dept, lines in (("المطبخ", []), ("المطبخ", [{"item": "صحن", "qty": 0}]),
                            ("المطبخ", [{"item": "صحن", "qty": 1}, {"item": "ما موجود", "qty": 1}])):
            with self.assertRaises(ValueError):
                breakage.add(self.s, date.today(), dept, "", lines)
        self.assertEqual(self.s.all()["breakage"], [])

    def test_edit_changes_qty_date_note_but_keeps_saved_price(self):
        breakage.add(self.s, date.today(), "", "", [{"item": "كاسة", "qty": 1}])
        row = self.s.all()["breakage"][0]["row"]
        self.s.update_item("A1", "أدوات", "قطعة", 9000, 5, carton=12)
        breakage.update(self.s, row, date(2026, 1, 5), 2, "كارتون", "عدّلت")
        b = self.s.all()["breakage"][0]
        self.assertEqual((b["qty"], b["price"], b["value"], b["note"], str(b["date"])), (24, 1000, 24000, "عدّلت", "2026-01-05"))
        self.assertEqual(self.bal()["كاسة"], 100)
        for bad in (dict(row=row, qty=0), dict(row=99, qty=1)):
            with self.assertRaises(ValueError):
                breakage.update(self.s, bad["row"], date.today(), bad["qty"], "قطعة", "")

    def test_batches_reopen_edit_and_delete(self):
        breakage.add(self.s, date.today(), "", "الأولى", [{"item": "كاسة", "qty": 1}, {"item": "صحن", "qty": 2}])
        breakage.add(self.s, date.today(), "", "الثانية", [{"item": "صحن", "qty": 5}])
        rows = self.s.all()["breakage"]
        self.assertEqual([r["batch"] for r in rows], ["BK-0001", "BK-0001", "BK-0002"])
        self.s.update_item("B1", "أدوات", "قطعة", 9000, 5)                # السعر تغيّر بعد التسجيل
        first = [r for r in rows if r["batch"] == "BK-0001"]
        breakage.replace_batch(self.s, "BK-0001", date(2026, 2, 1), "بعد المراجعة", [
            {"row": first[0]["row"], "item": "كاسة", "qty": 2, "unit": "كارتون"},          # يعدّل الكاسة: 24 قطعة بسعرها المحفوظ
            {"item": "صحن", "qty": 1},                                                      # سطر جديد بالسعر الحالي 9000
        ])                                                                                 # والصحن القديم (2) انشال
        d = self.s.all()["breakage"]
        b1 = [r for r in d if r["batch"] == "BK-0001"]
        self.assertEqual(sorted((r["item"], r["qty"], r["price"], str(r["date"]), r["note"]) for r in b1),
                         sorted([("كاسة", 24, 1000, "2026-02-01", "بعد المراجعة"), ("صحن", 1, 9000, "2026-02-01", "بعد المراجعة")]))
        self.assertEqual([r["qty"] for r in d if r["batch"] == "BK-0002"], [5])            # الدفعة الثانية ما تأثرت
        with self.assertRaises(ValueError):
            breakage.replace_batch(self.s, "BK-0001", date.today(), "", [])
        with self.assertRaises(ValueError):
            breakage.replace_batch(self.s, "BK-9999", date.today(), "", [{"item": "صحن", "qty": 1}])
        breakage.delete_batch(self.s, "BK-0001")
        self.assertEqual([r["batch"] for r in self.s.all()["breakage"]], ["BK-0002"])
        self.assertEqual(self.bal(), {"كاسة": 100, "صحن": 50})

    def test_old_records_without_batch_get_a_date_batch(self):
        import openpyxl
        breakage.add(self.s, date(2026, 3, 3), "", "", [{"item": "صحن", "qty": 2}])
        wb = openpyxl.load_workbook(self.s.path)
        wb["تكسير_الأقسام"].cell(5, 9).value = None                       # تسجيل من نسخة قديمة
        wb.save(self.s.path)
        r = self.s.all()["breakage"][0]
        self.assertEqual(r["batch"], "OLD-2026-03-03")
        breakage.replace_batch(self.s, "OLD-2026-03-03", date(2026, 3, 4), "", [{"row": r["row"], "item": "صحن", "qty": 3}])
        self.assertEqual([(x["qty"], x["batch"]) for x in self.s.all()["breakage"]], [(3, "OLD-2026-03-03")])

    def test_template_images_are_locked_into_their_cells(self):
        import io
        from openpyxl import load_workbook
        from PIL import Image
        png = os.path.join(self.tmp, "a.png")
        Image.new("RGB", (90, 40), (180, 120, 60)).save(png)
        ws = load_workbook(io.BytesIO(breakage.template(self.s.items(), {"A1": png, "B1": png}))).active
        self.assertEqual(len(ws._images), 2)
        for im, row in zip(sorted(ws._images, key=lambda i: i.anchor._from.row), (1, 2)):
            self.assertEqual(type(im.anchor).__name__, "TwoCellAnchor")
            self.assertEqual((im.anchor._from.row, im.anchor.to.row, im.anchor._from.col, im.anchor.to.col), (row, row, 3, 3))   # كل صورة جوّا خلية صفها (عمود الصورة الرابع)
        self.assertFalse(ws.protection.sheet)                                 # بدون حماية: يكدر يحذف الصفوف
        self.assertEqual([c.value for c in ws[1][:7]], ["الكود", "المادة", "الاستخدام", "صورة", "الكمية المتكسرة", "الوحدة", "ملاحظة"])

    def test_delete_keeps_the_rest(self):
        breakage.add(self.s, date.today(), "المطبخ", "", [{"item": "كاسة", "qty": 1}, {"item": "صحن", "qty": 2}, {"item": "كاسة", "qty": 3}])
        rows = [b["row"] for b in self.s.all()["breakage"]]
        breakage.delete(self.s, rows[1])
        left = self.s.all()["breakage"]
        self.assertEqual([(b["item"], b["qty"], b["value"]) for b in left], [("كاسة", 1, 1000), ("كاسة", 3, 3000)])
        with self.assertRaises(ValueError):
            breakage.delete(self.s, 99)

    def test_report_has_prices_and_totals(self):
        breakage.add(self.s, date.today(), "", "x", [{"item": "كاسة", "qty": 4}, {"item": "صحن", "qty": 2}])
        breakage.add(self.s, date.today(), "", "", [{"item": "كاسة", "qty": 1}])
        r = reports.build("breakage", self.s.all())
        cards = {c["label"]: c["value"] for c in r["cards"]}
        self.assertEqual(cards["إجمالي القطع المتكسرة"], 7)
        self.assertEqual(cards["قيمة التكسير (دينار)"], 5 * 1000 + 2 * 2500)
        by_item = r["tables"][0]["rows"]
        self.assertEqual((by_item[0][1], by_item[0][3], by_item[0][4]), ("كاسة", 1000, 5000))
        self.assertEqual(len(r["tables"]), 2)
        self.assertEqual(len(r["tables"][1]["rows"]), 3)
        self.assertEqual(reports.build("breakage", self.s.all(), "2000-01-01", "2000-01-31")["cards"][1]["value"], 0)
        self.assertTrue(reports.build_xlsx(r, "مطعم")[:2] == b"PK")

    def test_excel_report_carries_item_pictures(self):
        import io
        from openpyxl import load_workbook
        from PIL import Image
        png = os.path.join(self.tmp, "a1.png")
        Image.new("RGB", (80, 60), (200, 120, 60)).save(png)
        breakage.add(self.s, date.today(), "", "", [{"item": "كاسة", "qty": 2}, {"item": "صحن", "qty": 1}])
        r = reports.build("breakage", self.s.all())
        wb = load_workbook(io.BytesIO(reports.build_xlsx(r, "مطعم", None, {"A1": png})))
        ws = wb.active
        self.assertEqual(len(ws._images), 2)                               # صورة الكاسة بالجدولين (حسب المادة + التفاصيل)
        heads = [c.value for row in ws.iter_rows() for c in row if c.value == "صورة"]
        self.assertEqual(len(heads), 2)
        # بدون صور ما يضيف عمود
        wb2 = load_workbook(io.BytesIO(reports.build_xlsx(r, "مطعم")))
        self.assertEqual(len(wb2.active._images), 0)
        self.assertFalse([c.value for row in wb2.active.iter_rows() for c in row if c.value == "صورة"])

    def _fill(self, rows):
        import io
        from openpyxl import load_workbook
        wb = load_workbook(io.BytesIO(breakage.template(self.s.items())))
        ws = wb.active
        for r in range(2, ws.max_row + 1):
            code = ws.cell(r, 1).value
            if code in rows:
                q, u = rows[code]
                ws.cell(r, 5, q)
                if u:
                    ws.cell(r, 6, u)
        out = io.BytesIO()
        wb.save(out)
        return out.getvalue()

    def test_template_has_usage_column(self):
        import io
        from openpyxl import load_workbook
        self.s.update_item("A1", "أدوات", "قطعة", 1000, 5, carton=12, usage="تقديم المشروبات")
        ws = load_workbook(io.BytesIO(breakage.template(self.s.items()))).active
        self.assertEqual((ws["C1"].value, ws["C2"].value, ws["C3"].value), ("الاستخدام", "تقديم المشروبات", None))
        p = breakage.parse(self._fill({"A1": (1, "")}), self.s.items())               # والاستيراد يتعرف على الأعمدة بعد إضافته
        self.assertEqual((p["counts"]["ok"], p["rows"][0]["code"]), (1, "A1"))

    def test_template_lists_all_items_and_import_takes_only_broken_ones(self):
        import io
        from openpyxl import load_workbook
        ws = load_workbook(io.BytesIO(breakage.template(self.s.items()))).active
        self.assertEqual([ws.cell(r, 1).value for r in range(2, 4)], ["A1", "B1"])
        p = breakage.parse(self._fill({"A1": (2, "كارتون")}), self.s.items())
        self.assertEqual(p["counts"], {"ok": 1, "error": 0, "skip": 1, "pieces": 24, "value": 24000})   # صحن بدون كسر ينتخطى
        r = p["rows"][0]
        self.assertEqual((r["code"], r["name"], r["qty"], r["unit"], r["price"]), ("A1", "كاسة", 2, "كارتون", 1000))

    def test_import_errors_are_reported_not_saved(self):
        import io
        from openpyxl import load_workbook
        wb = load_workbook(io.BytesIO(breakage.template(self.s.items())))
        ws = wb.active
        ws["E2"], ws["E3"] = "abc", 2
        ws["F3"] = "كارتون"                                              # الصحن ما إله كارتون
        ws.cell(4, 1, "ZZ9"); ws.cell(4, 5, 1)                           # مادة مجهولة
        out = io.BytesIO(); wb.save(out)
        p = breakage.parse(out.getvalue(), self.s.items())
        self.assertEqual([r["status"] for r in p["rows"]], ["error", "error", "error"])
        self.assertEqual(p["counts"]["ok"], 0)

    def test_matching_by_name_and_foreign_headers(self):
        import io
        from openpyxl import Workbook
        wb = Workbook(); ws = wb.active
        ws.append(["جرد فرع"]); ws.append([])
        ws.append(["اسم المادة", "الكسر"]); ws.append(["كاسة", 3]); ws.append(["صحن", None]); ws.append(["صحن", 0])
        out = io.BytesIO(); wb.save(out)
        p = breakage.parse(out.getvalue(), self.s.items())
        self.assertEqual((p["counts"]["ok"], p["counts"]["skip"], p["rows"][0]["code"]), (1, 2, "A1"))
        with self.assertRaises(ValueError):
            Wb = Workbook(); Wb.active.append(["x", "y"]); o = io.BytesIO(); Wb.save(o); breakage.parse(o.getvalue(), self.s.items())

    def test_old_file_without_the_sheet_is_upgraded(self):
        import openpyxl
        wb = openpyxl.load_workbook(self.s.path)
        del wb["تكسير_الأقسام"]
        wb.save(self.s.path)
        self.assertEqual(self.s.all()["breakage"], [])


if __name__ == "__main__":
    unittest.main()
