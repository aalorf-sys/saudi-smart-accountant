"""الفحص النظامي للفاتورة، وقراءة رمز QR وفق ترميز هيئة الزكاة (TLV).
python check_invoice.py qr صورة.png     |    python check_invoice.py check doc.json
"""
import base64, json, re, sys
from decimal import Decimal
from book import num, date, money
TAGS = {1: "seller", 2: "vat_no", 3: "time", 4: "total", 5: "vat"}
def parse_qr(s):
    try: b = base64.b64decode(s, validate=True)
    except Exception: return None
    out, i = {}, 0
    while i + 2 <= len(b):
        t, n = b[i], b[i+1]
        if t in TAGS: out[TAGS[t]] = b[i+2:i+2+n].decode("utf-8", "replace")
        i += 2 + n
    return out if {"vat_no", "total"} <= set(out) else None
def read_qr(path):
    import cv2
    im = cv2.imread(path)
    if im is None: raise SystemExit("تعذّر فتح الصورة؛ حوّل PDF إلى صورة أولًا: pdftoppm -r 200 -png")
    det = cv2.QRCodeDetector()
    for k in (1, 2, 3):
        ok, txt, *_ = det.detectAndDecodeMulti(cv2.resize(im, None, fx=k, fy=k, interpolation=cv2.INTER_CUBIC))
        for t in (txt if ok else []):
            if t: return parse_qr(t) or {"raw": t}
    return None
def valid_vat(v): return bool(re.fullmatch(r"3\d{13}3", re.sub(r"\s", "", str(v or ""))))
def check(d, st):
    """يعيد (الضريبة قابلة للاعتماد مستنديًا؟، الملاحظات). d مستند، st إعدادات الجهة."""
    n = []; net, vat, tot = num(d.get("net")), num(d.get("vat")), num(d.get("total"))
    rate = Decimal(str(st.get("نسبة ضريبة القيمة المضافة") or "0.15")); dtype = d.get("type", "")
    if vat:
        if net and abs(net + vat - tot) > Decimal("0.05"): n.append(f"الإجمالي {money(tot)} لا يساوي الصافي مع الضريبة {money(net+vat)}")
        taxable = num(d.get("taxable")) or net
        if taxable and abs(taxable * rate - vat) > Decimal("0.10"): n.append(f"الضريبة {money(vat)} لا تطابق {rate*100:.0f}% من الخاضع {money(taxable)}")
        if not valid_vat(d.get("vat_no")): n.append("رقم المورد الضريبي مفقود أو غير صحيح (15 رقمًا يبدأ وينتهي بـ3)")
        if not d.get("qr"): n.append("لا يوجد رمز QR مقروء")
        if "ضريبية" not in dtype: n.append("المستند يحمل ضريبة وليس بعنوان فاتورة ضريبية")
        if "ضريبية" in dtype and "مبسطة" not in dtype:
            if not d.get("buyer_name"): n.append("اسم المشتري غير موجود")
            elif d.get("buyer_match") is False: n.append("الفاتورة ليست باسم الجهة")
            if str(st.get("حالة ضريبة القيمة المضافة", "")).startswith("مسجل") and not d.get("buyer_vat"): n.append("رقم الجهة الضريبي غير مذكور في الفاتورة")
        if "مبسطة" in dtype and (net or tot) >= 1000: n.append("فاتورة مبسطة لتوريد بلغ 1000 ريال؛ اطلب فاتورة ضريبية باسم الجهة")
    for k, lab in (("doc_no", "رقم المستند"), ("date", "تاريخ المستند"), ("party", "اسم المورد"), ("desc", "وصف السلعة أو الخدمة")):
        if not d.get(k): n.append(f"{lab} غير موجود")
    q = d.get("qr") if isinstance(d.get("qr"), dict) else None
    if q and "total" in q:
        if abs(num(q["total"]) - tot) > Decimal("0.05"): n.append(f"إجمالي QR {q['total']} يخالف المكتوب {money(tot)}")
        if vat and "vat" in q and abs(num(q["vat"]) - vat) > Decimal("0.05"): n.append(f"ضريبة QR {q['vat']} تخالف المكتوب {money(vat)}")
        if d.get("vat_no") and q["vat_no"] != re.sub(r"\s", "", str(d["vat_no"])): n.append("الرقم الضريبي في QR يخالف المكتوب")
    return not n, n
if __name__ == "__main__":
    if sys.argv[1] == "qr": print(json.dumps(read_qr(sys.argv[2]), ensure_ascii=False))
    else:
        ok, n = check(json.load(open(sys.argv[2], encoding="utf-8")), {}); print("سليم" if ok else "\n".join(n))
