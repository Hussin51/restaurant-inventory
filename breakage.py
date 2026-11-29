"""تكسير الأقسام: تسجيل مواد متكسرة (اسم المادة والكمية والقسم) لأجل التقرير فقط.
ما يأثر على رصيد المخزن ولا الأقسام. ينكتب بورقة مستقلة بنفس ملف الإكسل، وسعر القطعة ينحفظ وقت التسجيل."""
from datetime import date

import core
from core import CUR_USD, _pos, _s, _t, _d, _first_empty, _make_sheet, _style_row, norm_currency

BK = "تكسير_الأقسام"
B0 = 5
COLS = ["التاريخ", "الكود", "المادة", "الكمية (قطعة)", "القسم (اختياري)", "ملاحظات", "سعر القطعة (دينار)", "القيمة (دينار)", "رقم التسجيل"]


def ensure_schema(wb):
    if BK not in wb.sheetnames:
        _make_sheet(wb, BK, "تكسير (للتقرير فقط، ما ينقص من المخزن)", COLS, [14, 12, 28, 14, 20, 30, 18, 18, 14])
    else:
        ws = wb[BK]
        if ws.cell(4, 9).value != COLS[8]:                     # ملف قديم: عمود رقم التسجيل
            from core import _HDR_FONT, _HDR_FILL, _BD, _CTR
            c = ws.cell(4, 9, COLS[8])
            c.font, c.fill, c.border, c.alignment = _HDR_FONT, _HDR_FILL, _BD, _CTR
            ws.column_dimensions["I"].width = 14


def read(wb):
    ws = wb[BK]
    out, r = [], B0
    while ws.cell(r, 2).value not in (None, ""):
        qty = core._num(ws.cell(r, 4).value)
        price = core._num(ws.cell(r, 7).value)
        dt = _d(ws.cell(r, 1).value)
        out.append(dict(row=r, date=dt, code=_s(ws.cell(r, 2).value), item=_s(ws.cell(r, 3).value), qty=qty,
                        dept=_s(ws.cell(r, 5).value), note=_s(ws.cell(r, 6).value), price=price, value=qty * price,
                        batch=_s(ws.cell(r, 9).value) or f"OLD-{str(dt)[:10]}"))
        r += 1
    return out


def add(store, d, dept, note, lines, batch=None):
    dept = _t(dept)
    wb = store._open()
    iws = wb[core.ITEMS_SHEET]
    rate = store._rate(wb)
    prepared = []
    for l in lines or []:
        item = _t(l.get("item"))
        if not item and not l.get("qty"):
            continue
        qty = _pos(l.get("qty"), "الكمية", strict=True)
        row = store._item_row(wb, name=item)
        if row is None:
            raise ValueError(f"المادة «{item}» غير موجودة")
        qty = qty * store._factor(wb, row, l.get("unit") or "قطعة")
        price = core._num(iws.cell(row, 6).value)
        if norm_currency(iws.cell(row, 18).value) == CUR_USD:
            price *= rate
        prepared.append((iws.cell(row, 1).value, iws.cell(row, 2).value, int(qty) if qty == int(qty) else qty, _t(l.get("note")), price))
    if not prepared:
        raise ValueError("ضيف مادة وحدة على الأقل")
    ws = wb[BK]
    batch = batch or _next_batch(ws)
    for code, name, qty, n, price in prepared:
        _append(ws, d, code, name, qty, dept, n or _t(note), price, batch)
    store._save(wb)
    return len(prepared)


def _next_batch(ws):
    mx, r = 0, B0
    while ws.cell(r, 2).value not in (None, ""):
        v = _s(ws.cell(r, 9).value)
        if v.startswith("BK-") and v[3:].isdigit():
            mx = max(mx, int(v[3:]))
        r += 1
    return f"BK-{mx + 1:04d}"


def _append(ws, d, code, name, qty, dept, note, price, batch):
    r = _first_empty(ws, 2, B0)
    ws.cell(r, 1, d).number_format = "yyyy-mm-dd"
    for c, v in ((2, code), (3, name), (4, qty), (5, dept or None), (6, note or None), (7, price), (9, batch)):
        ws.cell(r, c, v)
    ws.cell(r, 8, f"=D{r}*G{r}").number_format = "#,##0"
    ws.cell(r, 7).number_format = "#,##0"
    _style_row(ws, r, 9, formula_cols=(8,))


def _remove_rows(ws, rows):
    """يحذف صفوف ويلمّ الجدول (الصفوف متتالية)."""
    cols = (1, 2, 3, 4, 5, 6, 7, 9)
    data, r = [], B0
    while ws.cell(r, 2).value not in (None, ""):
        data.append((r, [ws.cell(r, c).value for c in cols]))
        r += 1
    kept = [v for rr, v in data if rr not in rows]
    for i in range(len(data)):
        rr = B0 + i
        if i < len(kept):
            for c, v in zip(cols, kept[i]):
                ws.cell(rr, c).value = v
            ws.cell(rr, 8).value = f"=D{rr}*G{rr}"
        else:
            for c in range(1, 10):
                ws.cell(rr, c).value = None


def _batch_rows(ws, batch):
    out, r = [], B0
    while ws.cell(r, 2).value not in (None, ""):
        b = _s(ws.cell(r, 9).value) or f"OLD-{str(_d(ws.cell(r, 1).value))[:10]}"
        if b == batch:
            out.append(r)
        r += 1
    return out


def _pieces(store, wb, name, qty, unit):
    qty = _pos(qty, "الكمية", strict=True)
    ir = store._item_row(wb, name=name)
    if ir is None:
        if (unit or "قطعة") != "قطعة":
            raise ValueError("المادة محذوفة من البرنامج، عدّل الكمية بالقطعة")
        pcs = qty
    else:
        pcs = qty * store._factor(wb, ir, unit or "قطعة")
    return int(pcs) if pcs == int(pcs) else pcs


def replace_batch(store, batch, d, note, lines):
    """يفتح تسجيل تكسير قديم ويعدّله كله: كل سطر إما موجود (row: يحتفظ بسعره المحفوظ) أو جديد (بالسعر الحالي). السطور المحذوفة تنشال."""
    wb = store._open()
    ws = wb[BK]
    rows = set(_batch_rows(ws, batch))
    if not rows:
        raise ValueError("تسجيل التكسير غير موجود")
    iws = wb[core.ITEMS_SHEET]
    rate = store._rate(wb)
    keep, new = {}, []
    for l in lines or []:
        item = _t(l.get("item"))
        if not item and not l.get("qty"):
            continue
        row = l.get("row")
        if row and int(row) in rows:
            name = _s(ws.cell(int(row), 3).value)
            keep[int(row)] = (_pieces(store, wb, name, l.get("qty"), l.get("unit")))
        else:
            ir = store._item_row(wb, name=item)
            if ir is None:
                raise ValueError(f"المادة «{item}» غير موجودة")
            price = core._num(iws.cell(ir, 6).value)
            if norm_currency(iws.cell(ir, 18).value) == CUR_USD:
                price *= rate
            new.append((iws.cell(ir, 1).value, iws.cell(ir, 2).value, _pieces(store, wb, item, l.get("qty"), l.get("unit")), price))
    if not keep and not new:
        raise ValueError("ضيف مادة وحدة على الأقل (أو احذف التسجيل كله)")
    for r, pcs in keep.items():
        ws.cell(r, 4).value = pcs
        ws.cell(r, 1).value = d
        ws.cell(r, 1).number_format = "yyyy-mm-dd"
        ws.cell(r, 6).value = _t(note) or None
        ws.cell(r, 9).value = batch
    _remove_rows(ws, rows - set(keep))
    for code, name, pcs, price in new:
        _append(ws, d, code, name, pcs, "", _t(note), price, batch)
    store._save(wb)


def delete_batch(store, batch):
    wb = store._open()
    ws = wb[BK]
    rows = set(_batch_rows(ws, batch))
    if not rows:
        raise ValueError("تسجيل التكسير غير موجود")
    _remove_rows(ws, rows)
    store._save(wb)


def update(store, row, d, qty, unit, note):
    """تعديل تسجيل تكسير (الكمية والتاريخ والملاحظة). سعر القطعة المحفوظ ما يتغير."""
    wb = store._open()
    ws = wb[BK]
    if row < B0 or ws.cell(row, 2).value in (None, ""):
        raise ValueError("التسجيل غير موجود")
    qty = _pos(qty, "الكمية", strict=True)
    ir = store._item_row(wb, name=_s(ws.cell(row, 3).value))
    if ir is None:                                       # المادة انحذفت: نعدّل بالقطعة بس
        if (unit or "قطعة") != "قطعة":
            raise ValueError("المادة محذوفة من البرنامج، عدّل الكمية بالقطعة")
        pcs = qty
    else:
        pcs = qty * store._factor(wb, ir, unit or "قطعة")
    ws.cell(row, 4).value = int(pcs) if pcs == int(pcs) else pcs
    ws.cell(row, 1).value = d
    ws.cell(row, 1).number_format = "yyyy-mm-dd"
    ws.cell(row, 6).value = _t(note) or None
    store._save(wb)


def delete(store, row):
    wb = store._open()
    ws = wb[BK]
    if row < B0 or ws.cell(row, 2).value in (None, ""):
        raise ValueError("التسجيل غير موجود")
    _remove_rows(ws, {row})
    store._save(wb)


# ---------------------------------------------------------------- قالب الجرد والاستيراد
_ALIASES = {
    "code": ["الكود", "كود", "كود المادة", "رمز", "رقم المادة", "code", "item code", "sku"],
    "name": ["المادة", "اسم المادة", "الاسم", "الوصف", "البيان", "name", "item", "item name", "description"],
    "qty": ["الكمية المتكسرة", "المتكسر", "الكسر", "التكسير", "كمية الكسر", "الكمية", "العدد", "broken", "breakage", "qty", "quantity"],
    "unit": ["الوحدة", "unit"],
    "note": ["ملاحظة", "ملاحظات", "note", "notes"],
}


def _norm(s):
    import importer
    return importer._norm(s)


def template(items, images=None):
    """قالب إكسل لمن يسوي الجرد: كل المواد (الكود والاسم والصورة جنب الاسم) وعمود فاضي للكمية المتكسرة.
    الصور مثبّتة جوّا خلاياها، والورقة محمية من الترتيب فقط (يكدر يكتب ويحذف صفوف المواد اللي ما يحتاجها)."""
    import io
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill, Protection
    import xlimg
    wb = Workbook()
    ws = wb.active
    ws.title = "التكسير"
    ws.sheet_view.rightToLeft = True
    heads = ["الكود", "المادة", "صورة", "الكمية المتكسرة", "الوحدة", "ملاحظة"]
    widths = [14, 36, 16, 18, 12, 28]
    for j, (h, w) in enumerate(zip(heads, widths), 1):
        c = ws.cell(1, j, h)
        c.font, c.fill, c.alignment = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F4E78"), Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[c.column_letter].width = w
    ws.row_dimensions[1].height = 24
    ws["H1"] = "اكتب الكمية المتكسرة بس للمواد اللي فيها كسر، والباقي اتركه فاضي أو احذف صفه. الوحدة اختيارية (قطعة أو شد أو كارتون، الافتراضي قطعة). لا ترتّب الصفوف."
    ws["H1"].font = Font(italic=True, color="777777")
    ws.freeze_panes = "A2"
    rows = sorted(items, key=lambda x: (x.get("cat") or "", x["code"]))
    for i, it in enumerate(rows, 2):
        for j, v in ((1, it["code"]), (2, it["name"])):
            c = ws.cell(i, j, v)
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=(j == 2))
        for j in (1, 2, 3, 4, 5, 6):
            c = ws.cell(i, j)
            if j >= 4:
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=(j == 6))
            c.protection = Protection(locked=False)          # كل الخلايا مفتوحة عشان يكدر يحذف الصفوف (المحمي بس الترتيب)
        ws.cell(i, 4).fill = PatternFill("solid", fgColor="FFF2CC")
        ws.row_dimensions[i].height = 60
        p = (images or {}).get(it["code"])
        im = xlimg.load(p) if p else None
        if im:
            xlimg.place(ws, im, i, 3, widths[2], 60)
    ws.auto_filter.ref = f"A1:F{len(rows) + 1}"
    ws.protection.sheet = True                  # بدون كلمة سر (يكدر يفك الحماية إذا يريد)
    ws.protection.sort = True                   # ممنوع الترتيب (يخرّب مكان الصور)
    ws.protection.insertRows = True             # ممنوع إدراج صفوف
    ws.protection.deleteRows = False            # حذف صف مادة (مع صورتها) مسموح
    ws.protection.autoFilter = False            # البحث/الفلترة مسموح
    ws.protection.formatColumns = False
    ws.protection.formatRows = False
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def parse(raw, items):
    """يقرأ ملف الجرد (إكسل): ياخذ بس السطور اللي فيها كمية متكسرة أكبر من صفر. يرجّع {rows, counts}. ما يغيّر شي."""
    import io
    from openpyxl import load_workbook
    try:
        wb = load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
    except Exception:
        raise ValueError("هذا مو ملف إكسل (.xlsx) صحيح")
    ws = wb[wb.sheetnames[0]]
    rows = list(ws.iter_rows(values_only=True))
    al = {k: [_norm(a) for a in v] for k, v in _ALIASES.items()}
    hdr, cols = None, {}
    for i, row in enumerate(rows[:20]):
        found = {}
        for j, c in enumerate(row):
            n = _norm(c)
            if not n:
                continue
            for k, names in al.items():
                if k not in found and (n in names or (k == "qty" and any(n.startswith(a) for a in names[:5]))):
                    found[k] = j
                    break
        if "qty" in found and ("code" in found or "name" in found):
            hdr, cols = i, found
            break
    if hdr is None:
        raise ValueError("ما لقيت أعمدة «الكود/المادة» و«الكمية المتكسرة» بالملف. استخدم قالب الجرد من زر «تحميل قالب الجرد»")
    by_code = {i["code"].casefold(): i for i in items}
    by_name = {i["name"].casefold(): i for i in items}
    out, skipped = [], 0
    for i, row in enumerate(rows[hdr + 1:], hdr + 2):
        def get(k):
            j = cols.get(k)
            return row[j] if j is not None and j < len(row) else None
        code, name = _t(_s(get("code"))), _t(_s(get("name")))
        if not code and not name:
            continue
        qraw = get("qty")
        if qraw is None or str(qraw).strip() == "":
            skipped += 1
            continue
        try:
            q = float(str(qraw).replace(",", "").strip())
        except ValueError:
            out.append(dict(row=i, code=code, name=name, qty=0, unit="قطعة", price=0, value=0, note="", status="error", message=f"الكمية «{qraw}» مو رقم"))
            continue
        if q == 0:
            skipped += 1
            continue
        it = by_code.get(code.casefold()) if code else None
        it = it or (by_name.get(name.casefold()) if name else None)
        unit = _t(_s(get("unit"))) or "قطعة"
        msg = ""
        if it is None:
            msg = "المادة غير موجودة بالبرنامج"
        elif q < 0:
            msg = "الكمية سالبة"
        elif unit not in core.UNITS:
            msg = "الوحدة لازم قطعة أو شد أو كارتون"
        else:
            f = (it.get("carton") if unit == "كارتون" else it.get("shad") if unit == "شد" else 1) or 0
            if f < 1:
                msg = f"المادة ما إلها {unit} محدد"
        pcs = q * ((it.get("carton") if unit == "كارتون" else it.get("shad") if unit == "شد" else 1) or 0) if it else 0
        price = (it or {}).get("price_iqd") or 0
        out.append(dict(row=i, code=(it or {}).get("code", code), name=(it or {}).get("name", name), qty=q, unit=unit, pieces=pcs, price=price,
                        value=pcs * price, note=_t(_s(get("note"))), status="error" if msg else "ok", message=msg))
    counts = {"ok": sum(1 for r in out if r["status"] == "ok"), "error": sum(1 for r in out if r["status"] == "error"), "skip": skipped}
    counts["pieces"] = sum(r["pieces"] for r in out if r["status"] == "ok")
    counts["value"] = sum(r["value"] for r in out if r["status"] == "ok")
    return {"rows": out, "counts": counts}
