#!/usr/bin/env python3
"""يبني ملف الدفاتر (xlsx) لجهة واحدة ليُرفع إلى قوقل شيت.
python build_ledger.py --entity association --name "اسم الجهة" --year 2027 --out ledger.xlsx [--primary 1F4E5F]
"""
import argparse, datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
import coa as K

ap = argparse.ArgumentParser()
ap.add_argument("--entity", choices=K.PROFILES, required=True); ap.add_argument("--name", required=True)
ap.add_argument("--year", type=int, required=True); ap.add_argument("--out", required=True)
ap.add_argument("--primary", default="1F4E5F"); ap.add_argument("--rows", type=int, default=2000)
a = ap.parse_args()
kind, fn = K.PROFILES[a.entity]; rows = fn(); company = a.entity == "company"
PRI = a.primary.lstrip("#"); F = "Arial"; LAST = 4 + a.rows; CMAX = 154
NUM = '#,##0.00;(#,##0.00);"-"'; DATE = "yyyy-mm-dd"; PCT = '0.0%;(0.0%);"-"'
S, J, COA, TB = "'الإعدادات'", "'دفتر اليومية'", "'دليل الحسابات'", "'ميزان المراجعة'"
thin = Side(style="thin", color="D5DCE0"); box = Border(left=thin, right=thin, top=thin, bottom=thin)
fill = lambda c: PatternFill("solid", fgColor=c)
wb = Workbook(); wb.remove(wb.active)

def sheet(name, title, sub, widths, head=None, hr=4):
    ws = wb.create_sheet(name); ws.sheet_view.rightToLeft = True; ws.sheet_view.showGridLines = False
    for i, w in enumerate(widths, 1): ws.column_dimensions[L(i)].width = w
    ws["A1"] = title; ws["A1"].font = Font(name=F, size=15, bold=True, color=PRI)
    ws["A2"] = sub; ws["A2"].font = Font(name=F, size=10, color="5F6B72")
    if head:
        for i, h in enumerate(head, 1): hdr(ws.cell(hr, i, h))
        ws.row_dimensions[hr].height = 32; ws.freeze_panes = ws.cell(hr+1, 1)
    return ws
def hdr(c):
    c.font = Font(name=F, size=10, bold=True, color="FFFFFF"); c.fill = fill(PRI); c.border = box
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
def put(ws, ref, v, fmt=None, bold=False, inp=False, bg=None, color=None):
    c = ws[ref]; c.value = v; c.border = box
    c.font = Font(name=F, size=10, bold=bold, color=color or ("0000FF" if inp else "000000"))
    c.alignment = Alignment(vertical="center", wrap_text=True)
    if fmt: c.number_format = fmt
    if inp: c.fill = fill("FFFBE6")
    if bg: c.fill = fill(bg)
    return c
def dv(ws, rng, items):
    d = DataValidation(type="list", formula1='"' + ",".join(items) + '"', allow_blank=True); ws.add_data_validation(d); d.add(rng)

# ---------- الإعدادات
ws = sheet("الإعدادات", f"دفاتر {a.name}", "الخلايا الصفراء مُدخلات. لا تغيّر أسماء البنود في العمود A؛ فالمهارة تقرأ بها.", [36, 40, 62])
for i, h in enumerate(["البند", "القيمة", "ملاحظة"], 1): hdr(ws.cell(4, i, h))
SET = [("اسم الجهة", a.name, ""), ("نوع الجهة", kind, "جمعية أهلية / مؤسسة أهلية / وقف / صندوق عائلي / منشأة تجارية"),
 ("رقم الترخيص أو السجل", None, "يظهر في رأس النماذج"), ("الرقم الضريبي", None, "15 رقمًا يبدأ وينتهي بالرقم 3"),
 ("حالة ضريبة القيمة المضافة", "غير مسجل", "غير مسجل / مسجل - خصم كامل / مسجل - خصم نسبي"),
 ("نسبة الخصم النسبي", 1, "تُستخدم عند الخصم النسبي فقط، ويحددها المختص الضريبي"),
 ("نسبة ضريبة القيمة المضافة", 0.15, "النسبة الأساسية"),
 ("بداية السنة المالية", dt.date(a.year,1,1), ""), ("نهاية السنة المالية", dt.date(a.year,12,31), ""),
 ("مقفل حتى تاريخ", None, "لا يُرحَّل قيد بتاريخ يساويه أو يسبقه"),
 ("بداية فترة التقرير", dt.date(a.year,1,1), "تتحكم في الميزان والقوائم"), ("نهاية فترة التقرير", dt.date(a.year,12,31), "تتحكم في الميزان والقوائم"),
 ("حد رسملة الأصول", None, "من اللائحة المالية؛ ما بلغه يُسجَّل أصلًا"), ("حد المراجعة قبل الترحيل", None, "اختياري: ما تجاوزه لا يُرحَّل حتى توافق"),
 ("مجلد الوارد", None, "رابط درايف: توضع فيه الفواتير الجديدة"), ("مجلد الأرشيف", None, "رابط درايف: تُنقل إليه بعد الترحيل"),
 ("مجلد المعلّق", None, "رابط درايف: ما يحتاج قرارًا"), ("مُعدّ القيود", None, "الاسم والصفة"), ("المسؤول المالي", None, "الاسم والصفة"),
 ("صاحب صلاحية الصرف", None, "الاسم والصفة وفق مصفوفة الصلاحيات"), ("المفوّض الثاني بالتوقيع", None, "الاسم والصفة")]
ROW = {}
for i, (k, v, n) in enumerate(SET, 5):
    ROW[k] = i; put(ws, f"A{i}", k, bold=True); put(ws, f"C{i}", n, color="5F6B72")
    put(ws, f"B{i}", v, inp=True, fmt=DATE if ("تاريخ" in k or "السنة" in k or "فترة" in k) else ("0%" if "نسبة" in k else ("#,##0" if k.startswith("حد ") else None)))
    ws[f"B{i}"].alignment = Alignment(horizontal="right", wrap_text=True)
dv(ws, f"B{ROW['نوع الجهة']}", [v[0] for v in K.PROFILES.values()])
dv(ws, f"B{ROW['حالة ضريبة القيمة المضافة']}", ["غير مسجل", "مسجل - خصم كامل", "مسجل - خصم نسبي"])
cset = lambda k: f"{S}!$B${ROW[k]}"
FROM, TO = cset("بداية فترة التقرير"), cset("نهاية فترة التقرير")
r0 = 5 + len(SET) + 1
for i, h in enumerate(["فحص السلامة", "النتيجة", "المعنى"], 1): hdr(ws.cell(r0, i, h))
Jr = lambda c: f"{J}!${c}$5:${c}${LAST}"
CHK = [("توازن اليومية", f'=IF(ABS(SUM({Jr("E")})-SUM({Jr("F")}))<0.005,"✔ متوازن","✘ فرق "&TEXT(SUM({Jr("E")})-SUM({Jr("F")}),"0.00"))', "مجموع المدين يساوي مجموع الدائن"),
 ("قيود غير متوازنة", f'=IF(COUNTIF({Jr("R")},"✘*")=0,"✔ لا يوجد","✘ "&COUNTIF({Jr("R")},"✘*")&" سطر")', "توازن كل قيد على حدة وصحة رموزه"),
 ("توازن المركز المالي", "=IF(ABS('قائمة المركز المالي'!B100)<0.005,\"✔ متوازن\",\"✘ فرق \"&TEXT('قائمة المركز المالي'!B100,\"0.00\"))", "الأصول تساوي الالتزامات مع صافي الأصول أو حقوق الملكية"),
 ("مطابقة التدفقات", "=IF(ABS('قائمة التدفقات النقدية'!B20)<0.005,\"✔ مطابق\",\"✘ فرق \"&TEXT('قائمة التدفقات النقدية'!B20,\"0.00\"))", "نقد آخر الفترة في القائمة يساوي رصيد الحسابات النقدية"),
 ("صرف دون اعتماد", f'=IF(COUNTIF({Jr("O")},"ناقص*")=0,"✔ لا يوجد","⚠ "&COUNTIF({Jr("O")},"ناقص*")&" سطر")', "قيود سُجلت ولم يُذكر من اعتمد صرفها"),
 ("مستندات معلّقة", "=IF(COUNTIF('سجل المستندات'!$N$5:$N$1004,\"معلّق\")=0,\"✔ لا يوجد\",\"⚠ \"&COUNTIF('سجل المستندات'!$N$5:$N$1004,\"معلّق\")&\" مستند\")", "تنتظر قرارًا أو بيانًا")]
for i, (k, f, n) in enumerate(CHK, r0+1):
    put(ws, f"A{i}", k, bold=True); put(ws, f"B{i}", f, bold=True); put(ws, f"C{i}", n, color="5F6B72")

# ---------- دليل الحسابات
ref = {"association":"الأساس: شرح دليل الحسابات الموحد للجمعيات الأهلية، الإصدار الثاني 2019. طابقه مع النسخة المعتمدة لديك.",
 "foundation":"الأساس: دليل الحسابات الموحد للمؤسسات الأهلية، الإصدار الأول 2021. الرموز «المقترحة» تُستبدل برموز نسختك.",
 "waqf":"مبني على مجموعات الأوقاف في دليل الجمعيات الموحد (2019) للاسترشاد.","family":"مبني على دليل الجمعيات الموحد (2019) للاسترشاد.",
 "company":"دليل مقترح بالكامل، يُراجعه محاسب الجهة."}[a.entity]
ws = sheet("دليل الحسابات", "دليل الحسابات", ref + " أضف الجديد أسفل القائمة حتى الصف 154.", [13,42,20,32,9,11,12,10,52],
           ["الرمز","اسم الحساب","الفئة","بند العرض","الطبيعة","نوع القيد","نوع التدفق","المرجع","متى يُستخدم"])
for i, r in enumerate(rows, 5):
    for j, v in enumerate(r): put(ws, f"{L(j+1)}{i}", v)
dv(ws, f"C5:C{CMAX}", K.CATS); dv(ws, f"E5:E{CMAX}", ["مدين","دائن"]); dv(ws, f"F5:F{CMAX}", ["عام"] if company else ["غير مقيد","مقيد","أوقاف"]); dv(ws, f"G5:G{CMAX}", ["نقد","تشغيلي","استثماري","تمويلي"])
CR = lambda c: f"{COA}!${c}$5:${c}${CMAX}"

# ---------- دفتر اليومية
ws = sheet("دفتر اليومية", "دفتر اليومية", "سطر لكل طرف من القيد. الأعمدة D وR وS وT وU معادلات لا تُكتب.", [9,12,12,32,14,14,40,26,16,14,13,18,30,16,18,11,30,16,10,13,8],
 ["رقم القيد","التاريخ","رمز الحساب","اسم الحساب","مدين","دائن","البيان","الطرف","رقم المستند","نوع المستند","طريقة الدفع","البرنامج / مركز التكلفة","رابط المستند","أعدّه","اعتمد الصرف","نوع القيد","ملاحظات","فحص القيد","نوع التدفق","أثر نقدي","كشف حساب"])
for i in range(5, LAST+1):
    ws[f"D{i}"] = f'=IF(C{i}="","",IFERROR(INDEX({CR("B")},MATCH(C{i},{CR("A")},0)),"⚠ رمز غير موجود"))'
    ws[f"R{i}"] = f'=IF(A{i}="","",IF(LEFT(D{i},1)="⚠","✘ رمز",IF(ABS(SUMIFS($E$5:$E${LAST},$A$5:$A${LAST},A{i})-SUMIFS($F$5:$F${LAST},$A$5:$A${LAST},A{i}))<0.005,"✔","✘ غير متوازن")))'
    ws[f"S{i}"] = f'=IF(C{i}="","",IFERROR(INDEX({CR("G")},MATCH(C{i},{CR("A")},0)),""))'
    ws[f"T{i}"] = f'=IF(C{i}="","",IF(OR(S{i}="نقد",P{i}="افتتاحي"),0,IF(COUNTIFS($A$5:$A${LAST},A{i},$S$5:$S${LAST},"نقد")>0,F{i}-E{i},0)))'
    ws[f"U{i}"] = f"=IF(AND(C{i}<>\"\",C{i}='كشف حساب'!$B$4),MAX(U$4:U{i-1})+1,\"\")"
    ws[f"B{i}"].number_format = DATE; ws[f"E{i}"].number_format = ws[f"F{i}"].number_format = ws[f"T{i}"].number_format = NUM
    for c in "DRSTU": ws[f"{c}{i}"].font = Font(name=F, size=9, color="7A868C")
ws.conditional_formatting.add(f"A5:R{LAST}", FormulaRule(formula=['LEFT($R5,1)="✘"'], fill=fill("FDE3E1")))
ws.conditional_formatting.add(f"O5:O{LAST}", FormulaRule(formula=['LEFT($O5,4)="ناقص"'], fill=fill("FFF0CC")))
dv(ws, f"K5:K{LAST}", ["تحويل بنكي","نقدًا","سداد","مدى","بطاقة","شيك","آجل","غير نقدي"]); dv(ws, f"P5:P{LAST}", ["عادي","افتتاحي","تسوية","عكسي","إقفال"])

# ---------- سجل المستندات
ws = sheet("سجل المستندات", "سجل المستندات والفواتير", "كل فاتورة تصل، من المحادثة أو من درايف، لها سطر واحد هنا ولو لم تُرحَّل.", [15,12,11,24,18,26,18,16,12,13,12,13,34,10,9,32,30,34],
 ["رقم السجل","تاريخ الاستلام","المصدر","معرّف الملف الأصلي","نوع المستند","الطرف","الرقم الضريبي للطرف","رقم المستند","تاريخ المستند","قبل الضريبة","الضريبة","الإجمالي","نتيجة الفحص النظامي","الحالة","رقم القيد","رابط الأرشيف","بصمة التكرار","ملاحظات"])
for i in range(5, 1005):
    for c in "BI": ws[f"{c}{i}"].number_format = DATE
    for c in "JKL": ws[f"{c}{i}"].number_format = NUM
dv(ws, "N5:N1004", ["مرحّل","معلّق","مكرر","مرفوض","ملغى"]); dv(ws, "C5:C1004", ["محادثة","درايف"])
ws.conditional_formatting.add("A5:R1004", FormulaRule(formula=['$N5="معلّق"'], fill=fill("FFF0CC")))

# ---------- ميزان المراجعة
ws = sheet("ميزان المراجعة", "ميزان المراجعة", "الفترة من الإعدادات. (مدين – دائن) موجب للمدين.", [13,40,20,32,11,16,16,16,16,16],
 ["الرمز","اسم الحساب","الفئة","بند العرض","نوع القيد","رصيد أول الفترة","مدين الفترة","دائن الفترة","رصيد آخر الفترة","حركة الأنشطة (دائن – مدين) دون الإقفال"])
for i in range(5, CMAX+1):
    for j, c in enumerate("ABCDF"): ws[f"{'ABCDE'[j]}{i}"] = f'=IF({COA}!$A{i}="","",{COA}!{c}{i})'
    c = f"{Jr('C')},$A{i}"; g = lambda f: f'=IF($A{i}="",0,{f})'
    ws[f"F{i}"] = g(f'SUMIFS({Jr("E")},{c},{Jr("B")},"<"&{FROM})-SUMIFS({Jr("F")},{c},{Jr("B")},"<"&{FROM})')
    ws[f"G{i}"] = g(f'SUMIFS({Jr("E")},{c},{Jr("B")},">="&{FROM},{Jr("B")},"<="&{TO})')
    ws[f"H{i}"] = g(f'SUMIFS({Jr("F")},{c},{Jr("B")},">="&{FROM},{Jr("B")},"<="&{TO})')
    ws[f"I{i}"] = f"=F{i}+G{i}-H{i}"
    ws[f"J{i}"] = g(f'H{i}-G{i}-SUMIFS({Jr("F")},{c},{Jr("B")},">="&{FROM},{Jr("B")},"<="&{TO},{Jr("P")},"إقفال")+SUMIFS({Jr("E")},{c},{Jr("B")},">="&{FROM},{Jr("B")},"<="&{TO},{Jr("P")},"إقفال")')
    for c in "ABCDEFGHIJ": ws[f"{c}{i}"].font = Font(name=F, size=10)
    for c in "FGHIJ": ws[f"{c}{i}"].number_format = NUM
i = CMAX + 1; put(ws, f"B{i}", "الإجمالي", bold=True, bg="E8EEF0")
for c in "FGHI": put(ws, f"{c}{i}", f"=SUM({c}5:{c}{CMAX})", NUM, True, bg="E8EEF0")
T = lambda c: f"{TB}!${c}$5:${c}${CMAX}"
lines = lambda cats: list(dict.fromkeys((r[2], r[3]) for r in rows if r[2] in cats))
def band(ws, r, t, n):
    for c in range(1, n+1): ws.cell(r, c).fill = fill("E8EEF0"); ws.cell(r, c).border = box
    ws.cell(r, 1, t).font = Font(name=F, size=11, bold=True, color=PRI)

# ---------- المركز المالي
EQT = "حقوق الملكية" if company else "صافي الأصول"
ws = sheet("قائمة المركز المالي", "قائمة المركز المالي", None, [46,18,18], ["البند","نهاية الفترة","بداية الفترة"])
ws["A2"] = f'="كما في "&TEXT({TO},"yyyy-mm-dd")&"  |  ريال سعودي  |  مسودة إدارية غير مراجعة"'
r = 5; tot = {}
def sec(cat, sign, label):
    global r
    band(ws, r, label, 3); r += 1; s = r
    for ct, ln in lines([cat]):
        put(ws, f"A{r}", ln)
        for col, src in (("B","I"),("C","F")): put(ws, f"{col}{r}", f"={sign}SUMIFS({T(src)},{T('C')},\"{ct}\",{T('D')},$A{r})", NUM)
        r += 1
    put(ws, f"A{r}", "إجمالي " + label, bold=True)
    for col, src in (("B","I"),("C","F")): put(ws, f"{col}{r}", f"={sign}SUMIFS({T(src)},{T('C')},\"{cat}\")", NUM, True)
    tot[cat] = r; r += 1
present = [c for c in K.CATS if any(x[2] == c for x in rows)]
def total(label, cats, key, extra=""):
    global r
    put(ws, f"A{r}", label, bold=True, bg="D5E0E4")
    for col in "BC": put(ws, f"{col}{r}", "=" + "+".join(f"{col}{tot[c]}" for c in cats if c in tot) + extra.replace("#", col), NUM, True, bg="D5E0E4")
    tot[key] = r; r += 2
for c in K.ASSET_CATS:
    if c in present: sec(c, "", c)
total("إجمالي الأصول", K.ASSET_CATS, "A")
for c in K.LIAB_CATS:
    if c in present: sec(c, "-", c)
total("إجمالي الالتزامات", K.LIAB_CATS, "L")
sec(K.EQ, "-", EQT + " – أرصدة مقفلة")
s = r
for cl in dict.fromkeys(x[5] for x in rows if x[2] in (K.REV, K.EXP)):
    put(ws, f"A{r}", ("ربح (خسارة) غير مقفل" if company else f"فائض (عجز) غير مقفل – {cl}"))
    for col, src in (("B","I"),("C","F")):
        put(ws, f"{col}{r}", f"=-SUMIFS({T(src)},{T('C')},\"{K.REV}\",{T('E')},\"{cl}\")-SUMIFS({T(src)},{T('C')},\"{K.EXP}\",{T('E')},\"{cl}\")", NUM)
    r += 1
total("إجمالي " + EQT, [K.EQ], "E", f"+SUM(#{s}:#{r-1})"); total(f"إجمالي الالتزامات و{EQT}", ["L","E"], "LE")
put(ws, "A100", "فرق التوازن (يجب أن يكون صفرًا)", bold=True)
for col in "BC": put(ws, f"{col}100", f"={col}{tot['A']}-{col}{tot['LE']}", NUM, True)

# ---------- الأنشطة / الدخل
cls = ["عام"] if company else [c for c in ("غير مقيد","مقيد","أوقاف") if any(x[5] == c and x[2] in (K.REV,K.EXP) for x in rows)]
act = "قائمة الدخل" if company else "قائمة الأنشطة"
heads = ["البند"] + (["المبلغ"] if company else cls + ["الإجمالي"]); n = len(heads)
ws = sheet(act, act, None, [44] + [17]*(n-1), heads)
ws["A2"] = f'="من "&TEXT({FROM},"yyyy-mm-dd")&" إلى "&TEXT({TO},"yyyy-mm-dd")&"  |  ريال سعودي  |  مسودة إدارية غير مراجعة"'
r = 5; at = {}
for cat, sign in ((K.REV, ""), (K.EXP, "-")):
    band(ws, r, cat if company else ("الإيرادات والتبرعات" if cat == K.REV else "المصروفات"), n); r += 1; s = r
    for ct, ln in lines([cat]):
        put(ws, f"A{r}", ln)
        for j, cl in enumerate(cls): put(ws, f"{L(j+2)}{r}", f"={sign}SUMIFS({T('J')},{T('C')},\"{cat}\",{T('D')},$A{r},{T('E')},\"{cl}\")", NUM)
        if not company: put(ws, f"{L(n)}{r}", f"=SUM(B{r}:{L(n-1)}{r})", NUM)
        r += 1
    put(ws, f"A{r}", "إجمالي " + ("الإيرادات" if cat == K.REV else "المصروفات"), bold=True)
    for j, cl in enumerate(cls): put(ws, f"{L(j+2)}{r}", f"={sign}SUMIFS({T('J')},{T('C')},\"{cat}\",{T('E')},\"{cl}\")", NUM, True)
    if not company: put(ws, f"{L(n)}{r}", f"=SUM(B{r}:{L(n-1)}{r})", NUM, True)
    at[cat] = r; r += 2
put(ws, f"A{r}", "صافي الربح (الخسارة)" if company else "التغير في صافي الأصول", bold=True, bg="D5E0E4")
for j in range(2, n+1): put(ws, f"{L(j)}{r}", f"={L(j)}{at[K.REV]}-{L(j)}{at[K.EXP]}", NUM, True, bg="D5E0E4")

# ---------- التدفقات
ws = sheet("قائمة التدفقات النقدية", "قائمة التدفقات النقدية (الطريقة المباشرة)", None, [46,18], ["البند","المبلغ"])
ws["A2"] = f'="من "&TEXT({FROM},"yyyy-mm-dd")&" إلى "&TEXT({TO},"yyyy-mm-dd")&"  |  ريال سعودي  |  مسودة إدارية غير مراجعة"'
r = 5; subs = []
for t in ("تشغيلي","استثماري","تمويلي"):
    base = f'{Jr("S")},"{t}",{Jr("B")},">="&{FROM},{Jr("B")},"<="&{TO}'
    put(ws, f"A{r}", f"مقبوضات – نشاط {t}"); put(ws, f"B{r}", f'=SUMIFS({Jr("T")},{base},{Jr("T")},">0")', NUM)
    put(ws, f"A{r+1}", f"مدفوعات – نشاط {t}"); put(ws, f"B{r+1}", f'=SUMIFS({Jr("T")},{base},{Jr("T")},"<0")', NUM)
    put(ws, f"A{r+2}", f"صافي النشاط ال{t}", bold=True, bg="E8EEF0"); put(ws, f"B{r+2}", f"=B{r}+B{r+1}", NUM, True, bg="E8EEF0"); subs.append(f"B{r+2}"); r += 4
OPN = lambda c: f'{Jr(c)},{Jr("S")},"نقد",{Jr("P")},"افتتاحي",{Jr("B")},">="&{FROM},{Jr("B")},"<="&{TO}'
put(ws, "A17", "صافي التغير في النقد", bold=True); put(ws, "B17", "=" + "+".join(subs), NUM, True)
put(ws, "A18", "نقد أول الفترة"); put(ws, "B18", f'=SUMPRODUCT(({CR("G")}="نقد")*{T("F")})+SUMIFS({OPN("E")})-SUMIFS({OPN("F")})', NUM)
put(ws, "A19", "نقد آخر الفترة", bold=True, bg="D5E0E4"); put(ws, "B19", "=B17+B18", NUM, True, bg="D5E0E4")
put(ws, "A20", "فرق المطابقة مع أرصدة النقد"); put(ws, "B20", f'=B19-SUMPRODUCT(({CR("G")}="نقد")*{T("I")})', NUM)

# ---------- كشف حساب
ws = sheet("كشف حساب", "كشف حساب (الأستاذ العام)", "اكتب رمز الحساب في الخلية B4.", [10,13,44,28,15,15,16], None)
put(ws, "A4", "الرمز", bold=True); put(ws, "B4", rows[0][0], inp=True); put(ws, "C4", f'=IFERROR(INDEX({CR("B")},MATCH(B4,{CR("A")},0)),"⚠ رمز غير موجود")', bold=True)
for i, h in enumerate(["القيد","التاريخ","البيان","الطرف","مدين","دائن","الرصيد"], 1): hdr(ws.cell(6, i, h))
ws.freeze_panes = "A7"
for i in range(7, 507):
    m = f"MATCH({i-6},{Jr('U')},0)"
    for c, src in zip("ABCDEF", "ABGHEF"): ws[f"{c}{i}"] = f'=IF({i-6}>MAX({Jr("U")}),"",INDEX({Jr(src)},{m}))'
    ws[f"G{i}"] = f'=IF(A{i}="","",SUM(E$7:E{i})-SUM(F$7:F{i}))'; ws[f"B{i}"].number_format = DATE
    for c in "EFG": ws[f"{c}{i}"].number_format = NUM

# ---------- المقارنات
ws = sheet("المقارنات", "مقارنة فترتين", "اكتب تواريخ الفترتين في الخلايا الصفراء: شهر بشهر، أو ربع بربع، أو سنة بسنة.", [13,42,20,17,17,17,12])
for r_, lab, d1, d2 in ((4,"الفترة الأولى (الأحدث)",dt.date(a.year,2,1),dt.date(a.year,2,28)),(5,"الفترة الثانية (الأساس)",dt.date(a.year,1,1),dt.date(a.year,1,31))):
    put(ws, f"B{r_}", lab, bold=True); put(ws, f"C{r_}", "من / إلى"); put(ws, f"D{r_}", d1, DATE, inp=True); put(ws, f"E{r_}", d2, DATE, inp=True)
for i, h in enumerate(["الرمز","الحساب","الفئة","الفترة الأولى","الفترة الثانية","الفرق","التغير %"], 1): hdr(ws.cell(8, i, h))
ws.freeze_panes = "A9"
flow = [(k, x) for k, x in enumerate(rows, 5) if x[2] in (K.REV, K.EXP)]
for i, (k, x) in enumerate(flow, 9):
    sg = "" if x[2] == K.REV else "-"
    for c, s_ in zip("ABC", "ABC"): put(ws, f"{c}{i}", f"={COA}!{s_}{k}")
    for c, pr in (("D",4),("E",5)):
        b = f'{Jr("C")},$A{i},{Jr("B")},">="&$D${pr},{Jr("B")},"<="&$E${pr},{Jr("P")},"<>إقفال"'
        put(ws, f"{c}{i}", f'={sg}(SUMIFS({Jr("F")},{b})-SUMIFS({Jr("E")},{b}))', NUM)
    put(ws, f"F{i}", f"=D{i}-E{i}", NUM); put(ws, f"G{i}", f'=IF(E{i}=0,"",F{i}/ABS(E{i}))', PCT)
e = 8 + len(flow)
for j, (lab, f) in enumerate((("إجمالي الإيرادات", f'SUMIFS(#$9:#${e},$C$9:$C${e},"{K.REV}")'), ("إجمالي المصروفات", f'SUMIFS(#$9:#${e},$C$9:$C${e},"{K.EXP}")'), ("الصافي", None))):
    i = e + 1 + j; put(ws, f"B{i}", lab, bold=True, bg="D5E0E4")
    for c in "DE": put(ws, f"{c}{i}", "=" + (f.replace("#", c) if f else f"{c}{e+1}-{c}{e+2}"), NUM, True, bg="D5E0E4")
    put(ws, f"F{i}", f"=D{i}-E{i}", NUM, True, bg="D5E0E4"); put(ws, f"G{i}", f'=IF(E{i}=0,"",F{i}/ABS(E{i}))', PCT, True, bg="D5E0E4")

# ---------- الموازنة
ws = sheet("الموازنة", "الموازنة التقديرية والفعلي", "أدخل اعتماد السنة. الفعلي لفترة التقرير المحددة في الإعدادات.", [13,42,14,18,18,18,13], ["الرمز","الحساب","الفئة","اعتماد السنة","فعلي الفترة","المتبقي","نسبة التنفيذ"])
for i, (k, x) in enumerate(flow, 5):
    for c in "ABC": put(ws, f"{c}{i}", f"={COA}!{c}{k}")
    put(ws, f"D{i}", None, NUM, inp=True); put(ws, f"E{i}", f"={'' if x[2]==K.REV else '-'}SUMIFS({T('J')},{T('A')},$A{i})", NUM)
    put(ws, f"F{i}", f"=D{i}-E{i}", NUM); put(ws, f"G{i}", f'=IF(D{i}=0,"",E{i}/D{i})', PCT)

# ---------- السجلات
def reg(name, title, sub, cols, fm={}, dates="", nums="", n=300):
    ws = sheet(name, title, sub, [c[1] for c in cols], [c[0] for c in cols])
    for i in range(5, 5+n):
        for c, f in fm.items(): ws[f"{c}{i}"] = f.replace("#", str(i)); ws[f"{c}{i}"].font = Font(name=F, size=10)
        for c in dates: ws[f"{c}{i}"].number_format = DATE
        for c in nums: ws[f"{c}{i}"].number_format = NUM
    return ws
reg("سجل المقبوضات" if company else "سجل التبرعات", "سجل المقبوضات" if company else "سجل التبرعات", "سند قبض لكل عملية. لا يُنشر هذا السجل ولا يُشارك خارج أصحاب الصلاحية.",
 [("رقم السند",13),("التاريخ",12),("الدافع / المتبرع",28),("النوع (نقدي / عيني)",14),("المبلغ أو القيمة",15),("شرط الصرف / الغرض",34),("قناة الاستلام",16),("رقم القيد",10),("المصروف منه",15),("المتبقي",15),("ملاحظات",28)],
 {"J":'=IF(E#="","",E#-I#)'}, "B", "EIJ")
reg("سجل العهد", "سجل العهد والسلف", "عهدة جديدة لا تُصرف قبل تسوية السابقة إلا بموافقة صاحب الصلاحية.",
 [("رقم العهدة",13),("المستلم",26),("تاريخ الصرف",12),("المبلغ",15),("الغرض",34),("تاريخ التسوية المستهدف",14),("المُسوّى",15),("المتبقي",15),("الحالة",14),("قيد الصرف",10),("قيد التسوية",10)],
 {"H":'=IF(D#="","",D#-G#)',"I":f'=IF(D#="","",IF(H#<=0.005,"مُسوّاة",IF(AND(F#<>"",F#<{TO}),"متأخرة","قائمة")))'}, "CF", "DGH")
reg("سجل الأصول", "سجل الأصول الثابتة والإهلاك", "قسط ثابت حتى نهاية فترة التقرير. العمر والقيمة المتبقية من سياسة الجهة المعتمدة.",
 [("رقم الأصل",12),("الوصف",32),("رمز الحساب",12),("تاريخ الاقتناء",12),("التكلفة",15),("العمر بالسنوات",11),("القيمة المتبقية",14),("الإهلاك السنوي",15),("الإهلاك المتراكم",15),("القيمة الدفترية",15),("الموقع / العهدة",24),("رقم القيد",10)],
 {"H":'=IF(OR(E#="",F#="",F#=0),"",(E#-G#)/F#)',"I":f'=IF(H#="","",MIN(E#-G#,MAX(0,H#*({TO}-D#+1)/365)))',"J":'=IF(E#="","",E#-IF(I#="",0,I#))'}, "D", "EGHIJ")
from openpyxl.worksheet.page import PageMargins
for ws in wb:
    ws.page_setup.orientation = "landscape"; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.sheet_properties.tabColor = PRI
wb.save(a.out); print(a.out, len(rows), "حسابًا")
