#!/usr/bin/env python3
"""تقرير مالي محسوب من الدفاتر.
python reports.py --book book.xlsx --period 2027-03 --vs prev --brand brand.json --out r.docx [--notes n.json] [--json r.json]
الفترة: 2027-03 شهر | 2027-Q1 ربع | 2027 سنة | 2027-01-01:2027-02-15 مدة.  --vs: prev السابقة، yoy المماثلة من العام السابق، none، أو فترة بالصيغة نفسها.
"""
import argparse, calendar, datetime as dt, json, re
from collections import defaultdict
from decimal import Decimal
from book import Book, money, num, date
from docx_ar import Doc, brand, bar, tint, AL
from docx.shared import Cm, Pt
MN = "يناير فبراير مارس أبريل مايو يونيو يوليو أغسطس سبتمبر أكتوبر نوفمبر ديسمبر".split(); QN = ["الأول","الثاني","الثالث","الرابع"]; Z = Decimal(0)
def per(t):
    if ":" in t: a, b = map(date, t.split(":")); return a, b, f"من {a} إلى {b}", "مدة"
    m = re.fullmatch(r"(\d{4})(?:-(?:Q([1-4])|(\d{2})))?", t)
    if not m: raise SystemExit("صيغة الفترة غير صحيحة")
    y = int(m[1])
    if m[2]: q = int(m[2]); return dt.date(y, q*3-2, 1), dt.date(y, q*3, calendar.monthrange(y, q*3)[1]), f"الربع {QN[q-1]} {y}", "ربع"
    if m[3]: k = int(m[3]); return dt.date(y, k, 1), dt.date(y, k, calendar.monthrange(y, k)[1]), f"{MN[k-1]} {y}", "شهر"
    return dt.date(y, 1, 1), dt.date(y, 12, 31), f"السنة {y}", "سنة"
def other(t, vs):
    if vs == "none": return None
    if vs not in ("prev", "yoy"): return per(vs)
    k = per(t)[3]; y = int(t[:4])
    if vs == "yoy" and k != "مدة": return per(f"{y-1}{t[4:]}")
    if k == "سنة": return per(str(y-1))
    if k == "ربع": q = int(t[-1]); return per(f"{y}-Q{q-1}" if q > 1 else f"{y-1}-Q4")
    if k == "شهر": m = int(t[-2:]); return per(f"{y}-{m-1:02d}" if m > 1 else f"{y-1}-12")
    a, b = per(t)[:2]; n = (b - a).days + 1; return per(f"{a-dt.timedelta(n)}:{a-dt.timedelta(1)}")
def calc(b, a, z):
    r = dict(acc=defaultdict(lambda: Z), line=defaultdict(lambda: Z), cls=defaultdict(lambda: Z), cf=defaultdict(lambda: Z), rev=Z, exp=Z)
    cash = {c for c, v in b.coa.items() if v["cf"] == "نقد"}; has = {x["no"] for x in b.j if x["code"] in cash}
    r["open"] = sum((b.bal(c, a - dt.timedelta(1)) for c in cash), Z); r["close"] = sum((b.bal(c, z) for c in cash), Z)
    r["open"] += sum((x["dr"] - x["cr"] for x in b.j if x["code"] in cash and x["kind"] == "افتتاحي" and a <= x["date"] <= z), Z)
    for x in b.j:
        if not a <= x["date"] <= z: continue
        v = b.coa[x["code"]]; m = x["cr"] - x["dr"]
        if x["no"] in has and x["code"] not in cash and x["kind"] != "افتتاحي": r["cf"][v["cf"]] += m
        if v["cat"] in ("إيرادات", "مصروفات") and x["kind"] != "إقفال":
            m = m if v["cat"] == "إيرادات" else -m; k = "rev" if v["cat"] == "إيرادات" else "exp"
            r[k] += m; r["acc"][x["code"]] += m; r["line"][(v["cat"], v["line"])] += m; r["cls"][(v["cat"], v["cls"])] += m
    r["net"] = r["rev"] - r["exp"]
    pos = defaultdict(lambda: Z)
    for x in b.j:
        if x["date"] <= z: v = b.coa[x["code"]]; pos["نتيجة" if v["cat"] in ("إيرادات","مصروفات") else v["cat"]] += x["dr"] - x["cr"]
    r["pos"] = pos; return r
pc = lambda x, y: "—" if y == 0 else f"{float((x-y)/abs(y))*100:+.1f}%"
def data_check(b):
    e = []; t = defaultdict(lambda: Z)
    for x in b.j:
        t[x["no"]] += x["dr"] - x["cr"]
        if x["date"] is None: e.append(f"القيد {x['no']} بلا تاريخ")
        if x["code"] not in b.coa: e.append(f"القيد {x['no']}: الرمز {x['code']} غير موجود")
    return e + [f"القيد {k} غير متوازن بفرق {money(v)}" for k, v in t.items() if v]

def main():
    p = argparse.ArgumentParser(); [p.add_argument(x) for x in ("--brand", "--notes", "--json")]
    p.add_argument("--book", required=True); p.add_argument("--period", required=True); p.add_argument("--vs", default="prev"); p.add_argument("--out", required=True); a = p.parse_args()
    b = Book(a.book); err = data_check(b)
    if err: raise SystemExit("لا يصدر تقرير من دفاتر غير سليمة:\n" + "\n".join(err))
    P, V = per(a.period), other(a.period, a.vs); cur = calc(b, *P[:2]); old = calc(b, *V[:2]) if V else None; notes = json.load(open(a.notes, encoding="utf-8")) if a.notes else {}
    first = min((x["date"] for x in b.j), default=None)
    if V and (first is None or V[1] < first): old, gapnote = None, f"لا توجد في هذه الدفاتر بيانات لفترة المقارنة ({V[2]})، فلم تُعرض مقارنة."
    else: gapnote = ""
    br = brand(a.brand); br["name"] = br["name"] if a.brand else b.set["اسم الجهة"]
    kind = {"شهر":"التقرير المالي الشهري","ربع":"التقرير المالي الربعي","سنة":"التقرير المالي السنوي","مدة":"التقرير المالي"}[P[3]]
    D = Doc(br, kind); D.h(kind, 1); D.text(f"{P[2]}" + (f"، مقارنةً بـ{V[2]}" if old else ""), size=12, color="5F6B72")
    if gapnote: D.text(gapnote, size=10, color="9A5B00")
    net = "صافي الربح (الخسارة)" if b.company else "الفائض (العجز)"
    if notes.get("الخلاصة"): D.h("الخلاصة"); [D.text(x) for x in notes["الخلاصة"]]
    D.h("المؤشرات الرئيسة"); R = [("إجمالي الإيرادات","rev"),("إجمالي المصروفات","exp"),(net,"net"),("النقد أول الفترة","open"),("النقد آخر الفترة","close")]
    if old: D.table([["المؤشر", P[2], V[2], "الفرق", "التغير"]] + [[l, money(cur[k]), money(old[k]), money(cur[k]-old[k]), pc(cur[k], old[k])] for l, k in R], [4.6,3.6,3.6,3.2,2], nums=(1,2,3,4), bold_rows=(3,5))
    else: D.table([["المؤشر", P[2]]] + [[l, money(cur[k])] for l, k in R], [9,8], nums=(1,), bold_rows=(3,5))
    for cat, k, t in (("إيرادات","rev","الإيرادات حسب المصدر"),("مصروفات","exp","المصروفات حسب الوظيفة")):
        ks = sorted({x for r in (cur, old) if r for x, v in r["line"].items() if x[0] == cat and v}, key=lambda x: -cur["line"][x]); D.h(t)
        if not ks: D.text("لا توجد حركة في الفترة.", size=10); continue
        mx = max([abs(cur["line"][x]) for x in ks] + ([abs(old["line"][x]) for x in ks] if old else []))
        def cell(x):
            def f(c):
                q = D.par(c, first=True); q.paragraph_format.space_after = Pt(0); q.add_run().add_picture(bar(cur["line"][x], mx, br["primary"]), width=Cm(3.6))
                if old: q = D.par(c); q.paragraph_format.space_after = Pt(0); q.add_run().add_picture(bar(old["line"][x], mx, tint(br["accent"], .25), h=20), width=Cm(3.6))
            return f
        if old: D.table([["البند","المقارنة",P[2],V[2],"التغير"]] + [[x[1], cell(x), money(cur["line"][x]), money(old["line"][x]), pc(cur["line"][x], old["line"][x])] for x in ks] + [["الإجمالي","",money(cur[k]),money(old[k]),pc(cur[k],old[k])]], [4.0,3.9,3.6,3.6,2], nums=(2,3,4), bold_rows=(-1,), pad=40)
        else: D.table([["البند","الحجم",P[2],"النسبة"]] + [[x[1], cell(x), money(cur["line"][x]), f"{float(cur['line'][x]/cur[k])*100:.1f}%" if cur[k] else "—"] for x in ks] + [["الإجمالي","",money(cur[k]),"100%" if cur[k] else "—"]], [5,4.2,4,2.5], nums=(2,3), bold_rows=(-1,), pad=40)
    if old: q = D.text(f"الشريط العلوي: {P[2]}، والسفلي: {V[2]}.", size=9, color="6B757B")
    if not b.company:
        D.h("النتيجة حسب نوع القيد"); cl = [c for c in ("غير مقيد","مقيد","أوقاف") if any(cur["cls"][(t, c)] for t in ("إيرادات","مصروفات"))]
        if cl: D.table([["النوع","الإيرادات","المصروفات","التغير في صافي الأصول"]] + [[c, money(cur["cls"][("إيرادات",c)]), money(cur["cls"][("مصروفات",c)]), money(cur["cls"][("إيرادات",c)]-cur["cls"][("مصروفات",c)])] for c in cl], [4,4,4,5], nums=(1,2,3))
        for c in cl:
            left = sum((x["cr"]-x["dr"] for x in b.j if x["date"] <= P[1] and c in ("مقيد",) and b.coa[x["code"]]["cls"] == c and b.coa[x["code"]]["cat"] in ("إيرادات","مصروفات","صافي الأصول")), Z)
            if c == "مقيد": D.text(f"الرصيد المقيد المتبقي للصرف في أغراضه حتى نهاية الفترة: {money(left)} ريال." + (" الرصيد سالب، وهذا يعني صرفًا مقيدًا يتجاوز ما ورد له؛ يلزم بيانه." if left < 0 else ""), size=10)
    D.h("التدفقات النقدية"); D.table([["النشاط", P[2]] + ([V[2]] if old else [])] + [[f"صافي النشاط ال{t}", money(cur["cf"][t])] + ([money(old["cf"][t])] if old else []) for t in ("تشغيلي","استثماري","تمويلي")] + [["صافي التغير في النقد", money(cur["close"]-cur["open"])] + ([money(old["close"]-old["open"])] if old else [])], [7,5] + ([5] if old else []), nums=(1,2), bold_rows=(-1,))
    ps = cur["pos"]; ast = sum((ps[c] for c in ("أصول متداولة","أصول غير متداولة","أصول أوقاف")), Z); lb = -sum((ps[c] for c in ("التزامات متداولة","التزامات غير متداولة")), Z); eq = -ps["صافي الأصول"] - ps["نتيجة"]; assert ast == lb + eq
    D.h(f"المركز المالي كما في {P[1]}"); D.table([["الأصول","الالتزامات","حقوق الملكية" if b.company else "صافي الأصول"], [money(ast), money(lb), money(eq)]], [1,1,1], nums=(0,1,2), size=11, bold_rows=(1,))
    if b.budget:
        fy0 = date(b.set["بداية السنة المالية"]); y = calc(b, fy0, P[1]); D.h("تنفيذ الموازنة من بداية السنة")
        D.table([["الحساب","اعتماد السنة","الفعلي","المتبقي","التنفيذ"]] + [[b.coa[c]["name"], money(v), money(y["acc"][c]), money(v-y["acc"][c]), f"{float(y['acc'][c]/v)*100:.1f}%" if v else "—"] for c, v in b.budget.items() if v], [6.4,3.1,3.1,3.1,1.8], nums=(1,2,3,4))
    inp = [x for x in b.j if P[0] <= x["date"] <= P[1]]; na = {x["no"] for x in inp if x["ok"].startswith("ناقص")}; nl = {x["no"] for x in inp if not x["link"] and x["kind"] == "عادي"}; pend = [r for r in b.reg if r["status"] == "معلّق"]
    ls = lambda s: "، ".join(map(str, sorted(s)[:12])) + (" وغيرها" if len(s) > 12 else "") if s else "لا يوجد"
    D.h("سلامة السجلات"); D.table([["الفحص","العدد","التفصيل"],["القيود المسجلة في الفترة", len({x["no"] for x in inp}), "جميعها متوازنة"],["قيود صرف ينقصها ذكر المعتمد", len(na), ls(na)],["قيود بلا رابط مستند", len(nl), ls(nl)],["مستندات معلّقة حاليًا", len(pend), ls({r["no"] for r in pend})]], [6.5,2,9], nums=(1,))
    for k in ("تحليل الفروق","مخاطر وملاحظات","قرارات مطلوبة"):
        if notes.get(k): D.h(k); [D.text("•  " + x) for x in notes[k]]
    D.gap(6); D.text("تقرير إداري غير مراجع، مستخرج من دفاتر الجهة. القوائم السنوية يعتمدها مراجع حسابات مرخص.", size=9, color="6B757B")
    D.signs(["المُعدّ","المسؤول المالي","صاحب الصلاحية"]); D.save(a.out)
    if a.json:
        f = lambda r: dict({k: str(r[k]) for k in ("rev","exp","net","open","close")}, lines={x[1]: str(v) for x, v in r["line"].items()}, accounts={b.coa[c]["name"]: str(v) for c, v in r["acc"].items()})
        json.dump(dict(period=P[2], current=f(cur), versus=V[2] if old else None, previous=f(old) if old else None, unapproved=sorted(na), undocumented=sorted(nl)), open(a.json, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
main()
