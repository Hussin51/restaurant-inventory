import os, shutil, sys, tempfile, unittest
from datetime import date, timedelta
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from core import Store
import storage

TEMPLATE = os.path.join(os.path.dirname(__file__), "..", "template.xlsx")
DUE = (date.today() + timedelta(days=5)).isoformat()


class InvoiceEditTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        d = storage.Data(self.tmp)
        d.ensure(TEMPLATE)
        self.s = Store(d.xlsx)
        self.s.add_item("PL-001", "صحن", "صحون وكاسات", "قطعة", 100, 1500, 20, carton=60)
        self.s.add_item("CT-001", "ملعقة", "أدوات مائدة", "قطعة", 50, 250, 10)
        self.s.add_supplier("مورد", "0770")

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def bal(self):
        return {i["code"]: i["balance"] for i in self.s.all()["items"]}

    def loan(self, lines, to="المطبخ"):
        return self.s.add_invoice(dict(type="إعارة", to=to, due=DUE, lines=lines))

    def test_fix_a_wrong_item_in_a_loan(self):
        no = self.loan([dict(code="PL-001", qty=10), dict(code="CT-001", qty=5)])
        self.assertEqual(self.bal(), {"PL-001": 90, "CT-001": 45})
        got = self.s.update_invoice(no, dict(type="إعارة", to="البار", due=DUE, note="صححت",
                                              lines=[dict(code="CT-001", qty=8), dict(code="PL-001", unit="كارتون", qty=1)]))
        self.assertEqual(got, no)                                               # نفس الرقم
        d = self.s.all()
        self.assertEqual(self.bal(), {"PL-001": 100 - 60, "CT-001": 50 - 8})    # الأرصدة تعيد حسابها من الجديد
        inv = [v for v in d["invoices"] if v["no"] == no]
        self.assertEqual(len(inv), 1)
        self.assertEqual((inv[0]["to"], inv[0]["note"], len(inv[0]["lines"])), ("البار", "صححت", 2))
        self.assertEqual(len([m for m in d["moves"] if m["type"] == "إعارة"]), 2)      # حركات قديمة ما بقت
        self.assertEqual(d["loans"][0]["to"] if "to" in d["loans"][0] else d["loans"][0].get("dept"), "البار")

    def test_failed_edit_leaves_everything_as_it_was(self):
        no = self.loan([dict(code="PL-001", qty=10)])
        before = self.bal()
        for bad in (dict(to="قسم مجهول", due=DUE, lines=[dict(code="PL-001", qty=1)]),
                    dict(to="المطبخ", due=DUE, lines=[dict(code="ZZ", qty=1)]),
                    dict(to="المطبخ", due=DUE, lines=[])):
            with self.assertRaises(ValueError):
                self.s.update_invoice(no, dict(type="إعارة", **bad))
        self.assertEqual(self.bal(), before)
        inv = [v for v in self.s.all()["invoices"] if v["no"] == no][0]
        self.assertEqual((inv["to"], inv["lines"][0]["qty"]), ("المطبخ", 10))
        with self.assertRaises(ValueError):
            self.s.update_invoice("LON-9999", dict(type="إعارة", to="المطبخ", due=DUE, lines=[dict(code="PL-001", qty=1)]))

    def test_edit_keeps_other_invoices_and_the_type(self):
        a = self.loan([dict(code="CT-001", qty=1)])
        b = self.loan([dict(code="CT-001", qty=2)], to="البار")
        self.s.update_invoice(a, dict(type="شراء", to="المطبخ", due=DUE, lines=[dict(code="CT-001", qty=4)]))      # النوع يتجاهل: يبقى إعارة
        inv = {v["no"]: v for v in self.s.all()["invoices"]}
        self.assertEqual((inv[a]["type"], inv[a]["lines"][0]["qty"], inv[b]["lines"][0]["qty"]), ("إعارة", 4, 2))
        self.assertEqual(self.bal()["CT-001"], 50 - 4 - 2)

    def test_purchase_edit_changes_price_and_total(self):
        no = self.s.add_invoice(dict(type="شراء", party="مورد", lines=[dict(code="CT-001", qty=10, price=100)]))
        self.s.update_invoice(no, dict(type="شراء", party="مورد", discount=50, lines=[dict(code="CT-001", qty=10, price=200)]))
        v = [x for x in self.s.all()["invoices"] if x["no"] == no][0]
        self.assertEqual((v["gross"], v["discount"], v["total"]), (2000, 50, 1950))
        self.assertEqual(self.bal()["CT-001"], 60)


if __name__ == "__main__":
    unittest.main()
