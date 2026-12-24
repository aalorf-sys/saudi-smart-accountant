"""قراءة ملف الدفاتر، وأدوات مشتركة: الأرقام والتواريخ والتفقيط."""
import base64, datetime as dt, json, re, sys, tempfile
from decimal import Decimal, ROUND_HALF_UP
from openpyxl import load_workbook

AR = str.maketrans("٠١٢٣٤٥٦٧٨٩٫", "0123456789.")
def num(v):
    if v in (None, "", "-"): return Decimal(0)
    if isinstance(v, (int, float, Decimal)): return Decimal(str(v)).quantize(Decimal("0.01"), ROUND_HALF_UP)
    s = str(v).translate(AR).replace(",", "").replace("٬", "").strip()
    neg = s.startswith("(") and s.endswith(")")
    s = re.sub(r"[^\d.\-]", "", s)
    d = Decimal(s or 0).quantize(Decimal("0.01"), ROUND_HALF_UP)
    return -d if neg else d
def date(v):
    if v in (None, ""): return None
    if isinstance(v, dt.datetime): return v.date()
    if isinstance(v, dt.date): return v
    s = str(v).translate(AR).strip()
    m = re.fullmatch(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})", s)
    if m: return dt.date(*map(int, m.groups()))
    raise ValueError(f"تاريخ غير واضح «{v}»: اكتبه yyyy-mm-dd")
def money(d): d = num(d); return f"({-d:,.2f})" if d < 0 else f"{d:,.2f}"
def code(v):
    s = str(v).strip()
    return s[:-2] if s.endswith(".0") else s

def drive_bytes(path):
    """يفك محتوى base64 من نتيجة أداة درايف المحفوظة في ملف JSON."""
    best = ""
    def walk(o):
        nonlocal best
        if isinstance(o, str):
            if o[:1] in "{[":
                try: return walk(json.loads(o))
                except ValueError: pass
            if len(o) > len(best) and re.fullmatch(r"[A-Za-z0-9+/_=\-\s]+", o[:2000]): best = o
        elif isinstance(o, dict): [walk(x) for x in o.values()]
        elif isinstance(o, list): [walk(x) for x in o]
    walk(open(path, encoding="utf-8").read())
    if not best: raise SystemExit("لم أجد محتوى base64 في الملف")
    b = re.sub(r"\s", "", best).replace("-", "+").replace("_", "/")
    return base64.b64decode(b + "=" * (-len(b) % 4))

class Book:
    def __init__(s, path):
        if open(path, "rb").read(2) != b"PK":
            t = tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False); t.write(drive_bytes(path)); t.close(); path = t.name
        wb = load_workbook(path, data_only=True)
        s.set = {str(r[0]).strip(): r[1] for r in wb["الإعدادات"].iter_rows(min_row=5, max_col=2, values_only=True) if r[0]}
        s.coa = {code(r[0]): dict(name=r[1], cat=r[2], line=r[3], nature=r[4], cls=r[5], cf=r[6])
                 for r in wb["دليل الحسابات"].iter_rows(min_row=5, max_row=154, max_col=7, values_only=True) if r[0] not in (None, "")}
        s.j, s.next_row = [], 5
        for i, r in enumerate(wb["دفتر اليومية"].iter_rows(min_row=5, max_col=17, values_only=True), 5):
            if r[0] in (None, "") and r[2] in (None, ""): continue
            s.next_row = i + 1
            s.j.append(dict(row=i, no=int(num(r[0])), date=date(r[1]), code=code(r[2]), dr=num(r[4]), cr=num(r[5]), desc=r[6] or "", party=r[7] or "",
                doc=str(r[8] or ""), dtype=r[9] or "", pay=r[10] or "", cc=r[11] or "", link=r[12] or "", by=r[13] or "", ok=r[14] or "", kind=r[15] or "عادي", note=r[16] or ""))
        s.last_row = wb["دفتر اليومية"].max_row
        s.reg, s.next_reg = [], 5
        for i, r in enumerate(wb["سجل المستندات"].iter_rows(min_row=5, max_col=18, values_only=True), 5):
            if r[0] in (None, ""): continue
            s.next_reg = i + 1
            s.reg.append(dict(no=r[0], file=str(r[3] or ""), party=r[5] or "", doc=str(r[7] or ""), total=num(r[11]), status=r[13] or "", entry=r[14], fp=str(r[16] or ""), note=r[17] or ""))
        s.budget = {code(r[0]): num(r[3]) for r in wb["الموازنة"].iter_rows(min_row=5, max_col=4, values_only=True) if r[0] not in (None, "") and r[3] not in (None, "")} if "الموازنة" in wb.sheetnames else {}
        if not s.budget and "الموازنة" in wb.sheetnames:   # معادلات لم تُحسب بعد: رتّب بالدليل
            fl = [c for c, a in s.coa.items() if a["cat"] in ("إيرادات", "مصروفات")]
            for c, r in zip(fl, wb["الموازنة"].iter_rows(min_row=5, max_col=4, values_only=True)):
                if r[3] not in (None, ""): s.budget[c] = num(r[3])
    @property
    def company(s): return s.set.get("نوع الجهة") == "منشأة تجارية"
    def bal(s, c, upto): return sum((x["dr"] - x["cr"] for x in s.j if x["code"] == c and x["date"] <= upto), Decimal(0))

# ---------- التفقيط
O = ["", "واحد", "اثنان", "ثلاثة", "أربعة", "خمسة", "ستة", "سبعة", "ثمانية", "تسعة", "عشرة"]
OF = ["", "واحدة", "اثنتان", "ثلاث", "أربع", "خمس", "ست", "سبع", "ثماني", "تسع", "عشر"]
TN = ["", "", "عشرون", "ثلاثون", "أربعون", "خمسون", "ستون", "سبعون", "ثمانون", "تسعون"]
HN = ["", "مئة", "مئتان", "ثلاثمئة", "أربعمئة", "خمسمئة", "ستمئة", "سبعمئة", "ثمانمئة", "تسعمئة"]
def _sub(n, fem=False):
    p, u = [], n % 100; one = OF if fem else O
    if n >= 100: p.append(HN[n // 100])
    if 0 < u <= 10: p.append(one[u])
    elif u == 11: p.append("إحدى عشرة" if fem else "أحد عشر")
    elif u == 12: p.append("اثنتا عشرة" if fem else "اثنا عشر")
    elif 12 < u < 20: p.append(one[u - 10] + (" عشرة" if fem else " عشر"))
    elif u >= 20: p.append((one[u % 10] + " و" if u % 10 else "") + TN[u // 10])
    return " و".join(p)
def _drop(s):  # حذف النون والتنوين عند الإضافة
    for a, b in (("مئتان", "مئتا"), ("ألفان", "ألفا"), ("مليونان", "مليونا"), ("ملياران", "مليارا"), ("ألفًا", "ألف"), ("مليونًا", "مليون"), ("مليارًا", "مليار")):
        if s.endswith(a): return s[:-len(a)] + b
    return s
def words_int(n):
    if n == 0: return "صفر"
    out = []
    for v, s1, s2, pl, acc in ((10**9, "مليار", "ملياران", "مليارات", "مليارًا"), (10**6, "مليون", "مليونان", "ملايين", "مليونًا"), (1000, "ألف", "ألفان", "آلاف", "ألفًا")):
        q, n = divmod(n, v)
        if not q: continue
        if q == 1: out.append(s1)
        elif q == 2: out.append(s2)
        else:
            u = q % 100
            out.append(_drop(_sub(q)) + " " + (pl if 3 <= u <= 10 else acc if u >= 11 else s1))
    if n: out.append(_sub(n))
    return " و".join(out)
def tafqeet(v):
    v = num(v)
    if v < 0: raise ValueError("المبلغ سالب")
    r, h = int(v), int((v - int(v)) * 100); parts = []
    if r == 1: parts.append("ريال سعودي واحد")
    elif r == 2: parts.append("ريالان سعوديان")
    elif r:
        u = r % 100; w = words_int(r)
        parts.append((w + " ريالات سعودية") if 3 <= u <= 10 else (_drop(w) + " ريالًا سعوديًا") if u >= 11 else (_drop(w) + " ريال سعودي"))
    if h == 1: parts.append("هللة واحدة")
    elif h == 2: parts.append("هللتان")
    elif h: parts.append(_sub(h, True) + (" هللات" if h <= 10 else " هللة"))
    return "فقط " + (" و".join(parts) or "صفر ريال سعودي") + " لا غير"

if __name__ == "__main__":
    if sys.argv[1] == "decode": open(sys.argv[3], "wb").write(drive_bytes(sys.argv[2])); print(sys.argv[3])
    elif sys.argv[1] == "words": print(tafqeet(sys.argv[2]))
    elif sys.argv[1] == "info":
        b = Book(sys.argv[2]); print(json.dumps(dict(settings={k: str(v) for k, v in b.set.items() if v is not None}, journal_next_row=b.next_row, register_next_row=b.next_reg,
            processed_files=[r["file"] for r in b.reg if r["file"]], pending=[dict(no=r["no"], party=r["party"], total=str(r["total"]), note=r["note"]) for r in b.reg if r["status"] == "معلّق"],
            accounts={c: f'{v["name"]} | {v["cat"]} | {v["cls"]}' for c, v in b.coa.items()}), ensure_ascii=False, indent=1))
