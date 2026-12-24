#!/usr/bin/env python3
"""يفحص المستند وقيده ويجهّز نطاقات الكتابة، ولا يكتب بنفسه.
python post_entry.py --book book.xlsx --entry entries.json --out writes.json
entries.json: قائمة أو عنصر واحد. الشكل الكامل في references/entry-format.md
"""
import argparse, datetime as dt, json, re
from decimal import Decimal
from book import Book, num, date, money, code
from check_invoice import check
norm = lambda s: re.sub(r"[\W_]+", "", re.sub("[أإآ]", "ا", str(s or "")).replace("ة", "ه").replace("ى", "ي")).lower()
def fp(d): return f"{norm(d.get('vat_no') or d.get('party'))}|{norm(d.get('doc_no'))}|{num(d.get('total'))}"

def run(b, items, today):
    st, jr, rg, out = b.set, b.next_row, b.next_reg, []
    no = max([x["no"] for x in b.j] or [0]); files = {r["file"] for r in b.reg if r["file"] and r["status"] != "معلّق"}
    seen = {r["fp"]: r["no"] for r in b.reg if r["fp"] and r["status"] in ("مرحّل", "معلّق")}
    seqs = [int(str(r["no"]).split("-")[-1]) for r in b.reg if re.search(r"-\d+$", str(r["no"]))]; seq = max(seqs or [0])
    fy0, fy1, lock = date(st["بداية السنة المالية"]), date(st["نهاية السنة المالية"]), date(st.get("مقفل حتى تاريخ"))
    limit = num(st.get("حد المراجعة قبل الترحيل")); cap = num(st.get("حد رسملة الأصول"))
    writes, delta = [], {}
    for it in items:
        d, legs = it.get("doc") or {}, it.get("lines") or []; stop, hold, warn = [], list(it.get("questions") or []), []
        ack = set(it.get("confirmed") or [])          # ما وافق عليه المستخدم صراحةً: duplicate, limit, balance, unclear, prior_year, buyer
        try: when = date(it.get("date") or d.get("date"))
        except ValueError as e: when = None; stop.append(str(e))
        if when is None and not stop: stop.append("تاريخ القيد مفقود")
        dr = sum((num(l.get("dr")) for l in legs), Decimal(0)); cr = sum((num(l.get("cr")) for l in legs), Decimal(0))
        if legs:
            if len(legs) < 2: stop.append("القيد يحتاج طرفين على الأقل")
            if dr != cr: stop.append(f"القيد غير متوازن: مدين {money(dr)} ودائن {money(cr)}")
            if dr <= 0: stop.append("مبلغ القيد صفر أو سالب")
            for l in legs:
                c = code(l["code"])
                if c not in b.coa: stop.append(f"الرمز {c} غير موجود في دليل الحسابات")
                if (num(l.get("dr")) > 0) == (num(l.get("cr")) > 0) or min(num(l.get("dr")), num(l.get("cr"))) < 0: stop.append(f"السطر {c}: مبلغ موجب في جهة واحدة فقط")
                a = b.coa.get(c)
                if a and a["cat"] == "صافي الأصول" and it.get("kind", "عادي") == "عادي" and not b.company: stop.append(f"{c} لا يُستخدم إلا في قيد افتتاحي أو إقفال")
                if a and cap and a["cat"] == "مصروفات" and num(l.get("dr")) >= cap and it.get("durable"): hold.append(f"مبلغ {money(l['dr'])} لأصل معمّر يبلغ حد الرسملة؛ هل يُسجَّل أصلًا ثابتًا؟")
        else: hold.append("لم يُحدَّد القيد بعد")
        # القيد في المقيد: لا يُصرف مقيد من مال غير مقيد والعكس دون انتباه
        if when:
            if lock and when <= lock: stop.append(f"الفترة مقفلة حتى {lock}؛ سجّل قيد تسوية في الفترة المفتوحة")
            if when > today: (warn if it.get("kind") in ("تسوية",) else hold).append(f"التاريخ {when} في المستقبل")
            if when > fy1: stop.append("التاريخ بعد نهاية السنة المالية لهذا الملف")
            if when < fy0 and it.get("kind") != "افتتاحي" and "prior_year" not in ack: hold.append(f"التاريخ {when} قبل بداية السنة المالية {fy0}")
        if d:
            ok, notes = check(d, st); tot = num(d.get("total"))
            if legs and tot and abs(dr - tot) > Decimal("0.05") and not it.get("partial"): stop.append(f"مبلغ القيد {money(dr)} يخالف إجمالي المستند {money(tot)}")
            vat_in = [l for l in legs if "مدخلات" in (b.coa.get(code(l["code"])) or {}).get("name", "")]
            if vat_in and not str(st.get("حالة ضريبة القيمة المضافة", "")).startswith("مسجل"): stop.append("الجهة غير مسجلة في الضريبة؛ الضريبة جزء من المصروف ولا تُسجَّل مدخلات")
            if vat_in and not ok: stop.append("لا تُخصم الضريبة بمستند ناقص: " + "؛ ".join(notes))
            else: warn += notes
            if any("ليست باسم الجهة" in x or "يخالف" in x or "تخالف" in x for x in notes) and "buyer" not in ack: hold.append("فرق جوهري في المستند يحتاج قرارك")
            f = fp(d)
            if "duplicate" not in ack and it.get("resolve") is None:
                if d.get("file_id") and d["file_id"] in files: hold.append("الملف نفسه عولج سابقًا")
                if d.get("doc_no") and f in seen: hold.append(f"مكرر محتمل مع {seen[f]}")
                else:
                    tw = [x for x in b.j if when and x["date"] == when and norm(x["party"]) == norm(d.get("party")) and tot in (x["dr"], x["cr"])]
                    if tw: hold.append(f"مكرر محتمل مع القيد {tw[0]['no']}: الطرف والتاريخ والمبلغ أنفسهم")
        if limit and dr > limit and "limit" not in ack: hold.append(f"المبلغ {money(dr)} يتجاوز حد المراجعة {money(limit)}")
        if it.get("clear") is False and "unclear" not in ack: hold.append("توجيه الحساب غير مؤكد")
        cashout = False
        for l in legs:
            a = b.coa.get(code(l["code"]))
            if a and a["cf"] == "نقد" and num(l.get("cr")) and when:
                cashout = True; c = code(l["code"]); left = b.bal(c, max(when, today)) + delta.get(c, Decimal(0)) - num(l["cr"])
                if left < 0 and "balance" not in ack: hold.append(f"رصيد {a['name']} يصبح سالبًا: {money(left)}")
        appr = it.get("approved_by") or ("ناقص الاعتماد" if cashout else "")
        if appr == "ناقص الاعتماد": warn.append("لم يُذكر من اعتمد الصرف")
        if it.get("approved_by") and norm(it["approved_by"]) == norm(it.get("prepared_by") or st.get("مُعدّ القيود")): warn.append("المُعدّ والمعتمد شخص واحد؛ افصل بين المهمتين")
        if d and not (d.get("link") or d.get("file_id")): warn.append("لا يوجد رابط للمستند المؤيد")
        status = "مرفوض" if stop else ("معلّق" if hold else "مرحّل"); n = None
        if status == "مرحّل":
            no += 1; n = no; vals = []
            for l in legs:
                c = code(l["code"])
                if b.coa[c]["cf"] == "نقد": delta[c] = delta.get(c, Decimal(0)) + num(l.get("dr")) - num(l.get("cr"))
                vals.append([n, str(when), int(c) if c.isdigit() else c, None, float(num(l.get("dr"))) or "", float(num(l.get("cr"))) or "", l.get("desc") or it.get("desc") or d.get("desc") or "",
                    d.get("party") or it.get("party") or "", ("'" + str(d["doc_no"])) if d.get("doc_no") else "", d.get("type") or it.get("doc_type") or "سند قيد", it.get("pay") or "", l.get("cc") or it.get("cc") or "",
                    d.get("link") or "", it.get("prepared_by") or st.get("مُعدّ القيود") or "", appr, it.get("kind", "عادي"), "؛ ".join(filter(None, [it.get("note")] + warn))])
            if jr + len(vals) - 1 > b.last_row: raise SystemExit("امتلأت صفوف اليومية المجهزة؛ مدّد المعادلات قبل الترحيل")
            writes.append(dict(range=f"'دفتر اليومية'!A{jr}:Q{jr+len(vals)-1}", values=vals)); jr += len(vals)
        if d:
            old = next(((i, r) for i, r in enumerate(b.reg, 5) if r["no"] == it.get("resolve")), None) if it.get("resolve") else None
            if it.get("resolve") and not old: raise SystemExit(f"رقم السجل {it['resolve']} غير موجود")
            if old: row, rno = old[0], old[1]["no"]
            else: seq += 1; row, rno = rg, f"DOC-{fy0.year}-{seq:04d}"; rg += 1
            rs = {"مرفوض": "معلّق"}.get(status, status); why = "؛ ".join(stop + hold)
            writes.append(dict(range=f"'سجل المستندات'!A{row}:R{row}", values=[[rno, str(today), d.get("source", "محادثة"), d.get("file_id", ""), d.get("type", ""), d.get("party", ""),
                ("'" + str(d["vat_no"])) if d.get("vat_no") else "", ("'" + str(d["doc_no"])) if d.get("doc_no") else "", str(d.get("date") or ""), float(num(d.get("net"))) or "", float(num(d.get("vat"))) or "", float(num(d.get("total"))) or "",
                "سليم" if ok else "؛ ".join(notes), rs, n or "", d.get("link", ""), f, why]]))
            if rs in ("مرحّل", "معلّق"): seen[f] = rno
            if d.get("file_id"): files.add(d["file_id"])
        else: rno = None
        out.append(dict(status=status, entry=n, register=rno, party=d.get("party") or it.get("party"), total=str(dr), stop=stop, ask=hold, warn=warn))
    return dict(results=out, writes=writes)

if __name__ == "__main__":
    p = argparse.ArgumentParser(); p.add_argument("--book", required=True); p.add_argument("--entry", required=True); p.add_argument("--out", required=True); p.add_argument("--today")
    a = p.parse_args(); e = json.load(open(a.entry, encoding="utf-8")); r = run(Book(a.book), e if isinstance(e, list) else [e], date(a.today) if a.today else dt.date.today())
    json.dump(r, open(a.out, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print(json.dumps(r["results"], ensure_ascii=False, indent=1)); print("نطاقات الكتابة:", *[w["range"] for w in r["writes"]], sep="\n  ")
