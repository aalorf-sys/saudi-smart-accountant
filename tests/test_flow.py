#!/usr/bin/env python3
"""اختبار شامل ببيانات وهمية: بناء الدفاتر، الترحيل، التكرار، الضريبة، القوائم، التقارير، QR.
python tests/test_flow.py [مجلد المخرجات]      (يحتاج LibreOffice لحساب المعادلات)
"""
import base64, datetime as dt, json, os, subprocess as sp, sys, tempfile
from openpyxl import load_workbook
R = os.path.dirname(os.path.dirname(os.path.abspath(__file__))); S = R + "/scripts"; sys.path.insert(0, S)
from book import Book, tafqeet, num; from post_entry import run; import check_invoice as ci
O = sys.argv[1] if len(sys.argv) > 1 else tempfile.mkdtemp(); os.makedirs(O, exist_ok=True); T = dt.date(2026, 12, 24); n = 0
def ok(c, m):
    global n; n += 1
    if not c: raise SystemExit("✘ " + m)
def sh(*a, good=True):
    p = sp.run([sys.executable, *a], capture_output=True, text=True); ok((p.returncode == 0) == good, " ".join(a) + "\n" + p.stdout[-600:] + p.stderr[-900:]); return p.stdout + p.stderr
def apply(path, w):
    wb = load_workbook(path)
    for x in w:
        sh_, rg = x["range"].replace("'", "").split("!"); r0 = int(rg.split(":")[0][1:]); ws = wb[sh_]
        for i, row in enumerate(x["values"]):
            for j, v in enumerate(row, 1):
                if v is None: continue
                if isinstance(v, str) and v[:1] == "'": v = v[1:]
                elif isinstance(v, str) and len(v) == 10 and v[4:5] == "-": v = dt.date.fromisoformat(v)
                ws.cell(r0 + i, j).value = v if v != "" else None
    wb.save(path)
def calc(path):
    sp.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir", O + "/calc", path], capture_output=True, check=True); return load_workbook(O + "/calc/" + os.path.basename(path), data_only=True)
def find(ws, t, c=2):
    for r in ws.iter_rows(max_row=160):
        if r[0].value == t: return num(r[c-1].value)
    raise SystemExit("بند غير موجود " + t)
def e(date, legs, desc, party="", **k): return dict(date=date, desc=desc, party=party, lines=[dict(code=c, dr=d, cr=r) for c, d, r in legs], prepared_by="المُعدّ (تجريبي)", **k)
def demo(entity, cash, rev, exp, eq):
    L = [e("2026-01-01", [(cash, 120000, 0), (eq, 0, 120000)], "رصيد افتتاحي", kind="افتتاحي")]
    for m in range(1, 13):
        L.append(e(f"2026-{m:02d}-05", [(cash, 30000 + 1500 * m, 0), (rev, 0, 30000 + 1500 * m)], "إيراد الشهر", "دافع تجريبي", pay="تحويل بنكي"))
        if m < 12 or True: L.append(e(f"2026-{m:02d}-20", [(exp, 21000 + 700 * m, 0), (cash, 0, 21000 + 700 * m)], "مصروف الشهر", "مورد تجريبي", pay="تحويل بنكي", approved_by="المعتمد (تجريبي)"))
    return L
CASES = dict(association=(11101, 31201, 41203, 23101), foundation=(11101, 321, 421, 221), waqf=(13101, 31303, 43104, 23103), family=(11101, 31205, 42201, 23101), company=(1101, 4102, 5210, 3101))
for ent, (cash, rev, exp, eq) in CASES.items():
    p = f"{O}/{ent}.xlsx"; sh(S + "/build_ledger.py", "--entity", ent, "--name", "جهة تجريبية (بيانات وهمية)", "--year", "2026", "--out", p)
    L = demo(ent, cash, rev, exp, eq)
    if ent == "association": L += [
        e("2026-10-08", [(11101, 40000, 0), (31102, 0, 40000)], "تبرع مشروط لبرنامج تعليمي", "متبرع تجريبي 01", pay="تحويل بنكي", cc="برنامج تعليمي"),
        e("2026-11-12", [(42102, 18000, 0), (11101, 0, 18000)], "صرف من التبرع المشروط", "مورد تجريبي 02", pay="تحويل بنكي", cc="برنامج تعليمي", approved_by="المعتمد (تجريبي)"),
        e("2026-12-02", [(12110, 9500, 0), (11101, 0, 9500)], "أجهزة حاسب", "مورد تجريبي 03", pay="تحويل بنكي"),
        e("2026-12-10", [(41202, 3450, 0), (21302, 0, 3450)], "صيانة تكييف آجلة", "مورد تجريبي 04", pay="آجل")]
    r = run(Book(p), L, T); ok(all(x["status"] == "مرحّل" for x in r["results"]), f"{ent}: {[x for x in r['results'] if x['status']!='مرحّل']}"); apply(p, r["writes"])
    wb = calc(p); bad = [(w.title, c.coordinate, c.value) for w in wb for row in w.iter_rows() for c in row if isinstance(c.value, str) and (c.value.startswith("#") or "✘" in c.value)]
    ok(not bad, f"{ent}: أخطاء {bad[:5]}")
    act = wb["قائمة الدخل" if ent == "company" else "قائمة الأنشطة"]; last = act.max_column
    sys.stdout.write(f"{ent}: ")
    sh(S + "/reports.py", "--book", p, "--period", "2026", "--vs", "none", "--out", f"{O}/{ent}.docx", "--json", f"{O}/{ent}.json"); j = json.load(open(f"{O}/{ent}.json"))["current"]
    ok(find(act, "إجمالي الإيرادات", last) == num(j["rev"]) and find(act, "إجمالي المصروفات", last) == num(j["exp"]), f"{ent}: التقرير لا يطابق القائمة")
    ok(find(wb["قائمة التدفقات النقدية"], "نقد آخر الفترة") == num(j["close"]) and find(wb["قائمة التدفقات النقدية"], "نقد أول الفترة") == num(j["open"]) == 120000, f"{ent}: النقد لا يطابق"); print("متوازن ومطابق", j["rev"], j["exp"], j["close"])
A = f"{O}/association.xlsx"; B = lambda: Book(A)
inv = dict(type="فاتورة ضريبية", party="شركة تجريبية للتوريد", vat_no="300000000000003", doc_no="INV-0045", date="2026-12-15", net=1000, vat=150, total=1150, desc="قرطاسية", buyer_name="جهة تجريبية", buyer_match=True, qr=True, file_id="F1", link="https://example.com/1", source="درايف")
X = lambda d=inv, legs=None, **k: dict(doc=d, lines=legs or [dict(code=41201, dr=d["total"]), dict(code=11101, cr=d["total"])], pay="تحويل بنكي", prepared_by="أ", approved_by="ب", **k)
one = lambda it, b=None: run(b or B(), [it], T)["results"][0]
ok(one(X())["status"] == "مرحّل", "فاتورة سليمة لم تُرحَّل")
r = run(B(), [X(), X()], T)["results"]; ok(r[1]["status"] == "معلّق" and "عولج" in " ".join(r[1]["ask"]), "التكرار في الدفعة نفسها لم يُكشف")
apply(A, run(B(), [X()], T)["writes"]); ok("مكرر" in " ".join(one(X({**inv, "file_id": "F2"}))["ask"]), "التكرار بملف آخر لم يُكشف")
ok(one(X({**inv, "doc_no": "N2", "file_id": "F3"}))["status"] == "معلّق", "الطرف والتاريخ والمبلغ نفسها"); d2 = {**inv, "doc_no": "N9", "file_id": "F9", "date": "2026-12-16"}
ok(one(X(d2, [dict(code=41201, dr=1150), dict(code=11101, cr=1100)]))["status"] == "مرفوض", "قيد غير متوازن")
ok(one(X(d2, [dict(code=99999, dr=1150), dict(code=11101, cr=1150)]))["status"] == "مرفوض", "رمز غير موجود")
ok("غير مسجلة" in " ".join(one(X(d2, [dict(code=41201, dr=1000), dict(code=11405, dr=150), dict(code=11101, cr=1150)]))["stop"]), "خصم ضريبة لغير مسجل")
b = B(); b.set["حالة ضريبة القيمة المضافة"] = "مسجل - خصم كامل"; v3 = [dict(code=41201, dr=1000), dict(code=11405, dr=150), dict(code=11101, cr=1150)]
ok(one(X({**d2, "buyer_vat": "311111111111113"}, v3), b)["status"] == "مرحّل" and one(X({**d2, "vat_no": "123"}, v3), b)["status"] == "مرفوض", "شروط خصم المدخلات")
ok("سالب" in " ".join(one(X({**d2, "net": 1e6, "vat": 15e4, "total": 115e4}))["ask"]), "تجاوز الرصيد"); ok(one(X({**d2, "date": "2027-02-01"}))["status"] == "مرفوض", "سنة لاحقة")
b = B(); b.set["مقفل حتى تاريخ"] = dt.date(2026, 12, 20); ok("مقفلة" in " ".join(one(X(d2), b)["stop"]), "الفترة المقفلة")
b = B(); b.set["حد المراجعة قبل الترحيل"] = 500; ok(one(X(d2), b)["status"] == "معلّق" and one(X(d2, confirmed=["limit"]), b)["status"] == "مرحّل", "حد المراجعة")
ok(any("لا يساوي" in x for x in ci.check({**inv, "total": 1200}, {})[1]) and any("1000" in x for x in ci.check({**inv, "type": "فاتورة ضريبية مبسطة"}, {})[1]), "الفحص النظامي")
w = run(B(), [dict(doc={**d2, "file_id": "P1"}, questions=["ما الغرض؟"])], T); apply(A, w["writes"]); ok(w["results"][0]["status"] == "معلّق" and B().reg[-1]["status"] == "معلّق", "التعليق")
w = run(B(), [X({**d2, "file_id": "P1"}, resolve=B().reg[-1]["no"])], T); ok(w["results"][0]["status"] == "مرحّل" and w["writes"][1]["range"].endswith(str(B().next_reg - 1)), "استكمال المعلّق في سطره")
tlv = base64.b64encode(b"".join(bytes([i, len(s.encode())]) + s.encode() for i, s in enumerate(["شركة تجريبية", "300000000000003", "2026-12-15T10:00:00Z", "1150.00", "150.00"], 1))).decode()
try:
    import cv2; q = cv2.QRCodeEncoder.create().encode(tlv); q = cv2.copyMakeBorder(cv2.resize(q, None, fx=6, fy=6, interpolation=0), 40, 40, 40, 40, cv2.BORDER_CONSTANT, value=255); cv2.imwrite(O + "/qr.png", q); g = ci.read_qr(O + "/qr.png")
    ok(g and g["total"] == "1150.00" and g["seller"] == "شركة تجريبية", "قراءة QR"); ok(any("QR" in x for x in ci.check({**inv, "qr": g, "total": 1250, "net": 1086.96, "vat": 163.04}, {})[1]), "مطابقة QR")
except ImportError: print("تخطي اختبار QR: مكتبة cv2 غير مثبتة")
ok(tafqeet(15250.75) == "فقط خمسة عشر ألفًا ومئتان وخمسون ريالًا سعوديًا وخمس وسبعون هللة لا غير", "التفقيط")
json.dump({"الرقم": "PO-1", "المبلغ": 100, "سطور": [[41201, "س", "", 100, 0], [11101, "ص", "", 0, 90]]}, open(O + "/bad.json", "w")); sh(S + "/forms.py", "--form", "payment_order", "--data", O + "/bad.json", "--out", O + "/bad.docx", good=False)
sh(S + "/forms.py", "--form", "all", "--blank", "--out", O + "/forms.docx")
for t, vs in (("2026-12", "prev"), ("2026-Q4", "prev"), ("2026-Q4", "2026-Q2"), ("2026-12", "yoy"), ("2026-11-01:2026-12-15", "prev")): sh(S + "/reports.py", "--book", A, "--period", t, "--vs", vs, "--out", f"{O}/rep-{t.replace(':','_')}-{vs}.docx")
print(f"✔ نجحت {n} فحوص — المخرجات في {O}")
