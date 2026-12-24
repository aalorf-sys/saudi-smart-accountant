"""مستندات وورد عربية بهوية الجهة. brand.json: انظر references/identity.md"""
import io, json, os, re
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT as VA
from docx.enum.text import WD_ALIGN_PARAGRAPH as AL
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Cm, RGBColor, Emu
LTR = re.compile(r"(\([\d,.]+\)|[+\-]?[0-9A-Za-z](?:[0-9A-Za-z,.\-:/%@_+]*[0-9A-Za-z%])?)")
BLANK = "...................."
DEF = dict(name="اسم الجهة", license="", vat="", contact="", logo="", letterhead="", primary="1F4E5F", accent="B08D57", font="Arial", approvals={})
def brand(path=None):
    b = dict(DEF)
    if path:
        b.update({k: v for k, v in json.load(open(path, encoding="utf-8")).items() if v not in (None, "")})
        for k in ("logo", "letterhead"):
            if b[k] and not os.path.isabs(b[k]): b[k] = os.path.join(os.path.dirname(os.path.abspath(path)), b[k])
    for k in ("primary", "accent"): b[k] = b[k].lstrip("#").upper()
    return b
def el(tag, **kw):
    e = OxmlElement(tag); [e.set(qn("w:" + k), str(v)) for k, v in kw.items()]; return e
def tint(h, f):
    return "".join(f"{round(int(h[i:i+2],16)*(1-f)+255*f):02X}" for i in (0, 2, 4))

class Doc:
    def __init__(s, b, title):
        s.b, s.lh = b, bool(b["letterhead"])
        s.d = Document(b["letterhead"]) if s.lh else Document()
        if s.lh:
            for e in list(s.d.element.body):
                if e.tag != qn("w:sectPr"): s.d.element.body.remove(e)
        sec = s.d.sections[0]
        if not s.lh:
            sec.page_width, sec.page_height = Cm(21), Cm(29.7); sec.left_margin = sec.right_margin = Cm(1.9)
            sec.top_margin, sec.bottom_margin, sec.header_distance, sec.footer_distance = Cm(3.5 if b["logo"] else 3.1), Cm(1.8), Cm(0.9), Cm(0.8)
        s.W = Emu(sec.page_width - sec.left_margin - sec.right_margin).cm
        st = s.d.styles["Normal"]; st.font.name = b["font"]; st.font.size = Pt(11); st.paragraph_format.space_after = Pt(4); st.paragraph_format.space_before = Pt(0)
        rf = st.element.get_or_add_rPr().get_or_add_rFonts(); [rf.set(qn("w:" + k), b["font"]) for k in ("ascii", "hAnsi", "cs", "eastAsia")]
        for lv, sz in ((1, 17), (2, 13)):
            h = s.d.styles[f"Heading {lv}"]; h.font.name = b["font"]; h.font.size = Pt(sz); h.font.bold = True; h.font.color.rgb = RGBColor.from_string(b["primary"])
            rf = h.element.get_or_add_rPr().get_or_add_rFonts(); [rf.attrib.pop(k) for k in list(rf.attrib) if "Theme" in k or "theme" in k]; [rf.set(qn("w:" + k), b["font"]) for k in ("ascii", "hAnsi", "cs", "eastAsia")]
            h.paragraph_format.space_before = Pt(0 if lv == 1 else 10); h.paragraph_format.space_after = Pt(4); h.paragraph_format.keep_with_next = True
        s.d.core_properties.title = title; s.d.core_properties.author = b["name"]; s.d.core_properties.language = "ar-SA"
        bd = sec._sectPr
        if bd.find(qn("w:bidi")) is None: bd.append(el("w:bidi"))
        if not s.lh: s._head(sec); s._foot(sec, title)
    # --- نص
    def par(s, box, text="", size=None, bold=False, color=None, align=None, style=None, first=False):
        p = box.paragraphs[0] if first else box.add_paragraph()
        if style: p.style = style
        pPr = p._p.get_or_add_pPr(); pPr.append(el("w:bidi"))
        p.alignment = align if align is not None else AL.LEFT     # LEFT مع bidi يعني يمين الصفحة
        if text != "": s.run(p, text, size, bold, color)
        return p
    def run(s, p, text, size=None, bold=False, color=None):
        text = str(text); parts = [x for x in LTR.split(text) if x]
        if len(parts) > 1 or (parts and LTR.fullmatch(text)):      # الأرقام والتواريخ واللاتيني في مقاطع يسارية حتى لا تنعكس
            for x in parts: r = s._run(p, "\u200e" + x + "\u200e" if LTR.fullmatch(x) else x, size, bold, color, not LTR.fullmatch(x))
            return r
        return s._run(p, text, size, bold, color, True)
    def _run(s, p, text, size, bold, color, rtl):
        r = p.add_run(text); rp = r._r.get_or_add_rPr()
        if bold: r.bold = True; rp.append(el("w:bCs"))
        if color: r.font.color.rgb = RGBColor.from_string(color)
        if size: r.font.size = Pt(size); rp.append(el("w:szCs", val=int(size * 2)))
        if rtl: rp.append(el("w:rtl"))
        rp.append(el("w:lang", bidi="ar-SA")); return r
    def h(s, t, lv=2): return s.par(s.d, t, style=s.d.styles[f"Heading {lv}"])
    def text(s, t, **k): p = s.par(s.d, t, **k); p.paragraph_format.space_before = Pt(4); return p
    def field(s, p, code):
        for typ, tx in (("begin", 0), (None, code), ("end", 0)):
            r = s.run(p, "", 9, color="6B757B"); r._r.append(el("w:fldChar", fldCharType=typ) if typ else el("w:instrText"))
            if not typ: r._r[-1].text = tx
    # --- جداول
    def table(s, rows, widths, head=True, box=None, size=10, nums=(), bold_rows=(), shade={}, border="C9D2D6", pad=70, min_h=None, repeat=True):
        k = s.W / sum(widths); widths = [w * k for w in widths]
        t = (box or s.d).add_table(len(rows), len(widths)) if box is None or box is s.d else box.add_table(len(rows), len(widths), Cm(s.W))
        t.alignment = WD_TABLE_ALIGNMENT.CENTER; t.autofit = False; pr = t._tbl.tblPr
        pr.append(el("w:bidiVisual")); x = el("w:tblBorders")
        for e in ("top", "left", "bottom", "right", "insideH", "insideV"): x.append(el("w:" + e, val="single" if border else "nil", sz=4, space=0, color=border or "auto"))
        pr.append(x); m = el("w:tblCellMar"); [m.append(el("w:" + e, w=v, type="dxa")) for e, v in (("top", pad), ("left", 100), ("bottom", pad), ("right", 100))]; pr.append(m)
        order = ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize", "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook"]
        ch = sorted(pr, key=lambda e: order.index(e.tag.split("}")[1])); [pr.remove(e) for e in ch]; [pr.append(e) for e in ch]
        for c, w in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), widths): c.set(qn("w:w"), str(int(w * 567)))
        for i, row in enumerate(rows):
            tr = t.rows[i]._tr.get_or_add_trPr(); tr.append(el("w:cantSplit"))
            if min_h and not (head and i == 0): tr.append(el("w:trHeight", val=int(min_h * 567), hRule="atLeast"))
            if head and i == 0 and repeat: tr.append(el("w:tblHeader"))
            for j, v in enumerate(row):
                c = t.cell(i, j); c.width = Cm(widths[j]); c.vertical_alignment = VA.CENTER; H = head and i == 0
                bg = s.b["primary"] if H else shade.get((i, j)) or shade.get((i, None)) or shade.get((None, j))
                if bg: c._tc.get_or_add_tcPr().append(el("w:shd", val="clear", color="auto", fill=bg)); s._tcorder(c)
                if callable(v): v(c); continue
                b = H or i in bold_rows or (i - len(rows)) in bold_rows or shade.get((None, j)) is not None
                p = s.par(c, "" if v is None else v, size, b, "FFFFFF" if H else None, AL.CENTER if (H or j in nums) else None, first=True); p.paragraph_format.space_after = Pt(0)
        if len(rows) <= 9 and box is None:
            for r in t.rows[:-1]:
                for c in r.cells:
                    for p in c.paragraphs: p.paragraph_format.keep_with_next = True
        return t
    def _tcorder(s, c):
        o = ["tcW", "gridSpan", "vMerge", "tcBorders", "shd", "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign"]; pr = c._tc.tcPr
        ch = sorted(pr, key=lambda e: o.index(e.tag.split("}")[1])); [pr.remove(e) for e in ch]; [pr.append(e) for e in ch]
    def gap(s, pt=4):
        p = s.par(s.d); p.paragraph_format.space_after = Pt(0); p.paragraph_format.line_spacing = Pt(pt); return p
    def kv(s, pairs, cols=2, size=10):
        """شبكة بيانات: (التسمية، القيمة)."""
        rows, bg = [], tint(s.b["primary"], .92)
        for i in range(0, len(pairs), cols):
            r = [x for p in pairs[i:i+cols] for x in p]; r += [""] * (cols * 2 - len(r)); rows.append(r)
        return s.table(rows, [3.5, 5.1] * cols if cols > 1 else [3.4, 14], head=False, size=size, shade={(None, c * 2): bg for c in range(cols)})
    def callout(s, label, val, sub=None):
        def f(c):
            p = s.par(c, label + "  ", 10.5, True, s.b["primary"], first=True); s.run(p, val, 13, True); p.paragraph_format.space_after = Pt(1 if sub else 0)
            if sub: q = s.par(c, sub, 10.5); q.paragraph_format.space_after = Pt(0)
        s.table([[f]], [1], head=False, shade={(0, 0): tint(s.b["accent"], .86)}, border=s.b["accent"], pad=110)
    def signs(s, roles):
        n = len(roles); vals = [s.b["approvals"].get(r, "") for r in roles]
        t = s.table([roles, *[[(f"{lab}: {v}" if v else f"{lab}: {BLANK}") for v in vs] for lab, vs in (("الاسم", vals), ("التوقيع", [""] * n), ("التاريخ", [""] * n))]], [1] * n, size=9.5, pad=85)
        for r in t.rows[:-1]:
            for c in r.cells:
                for p in c.paragraphs: p.paragraph_format.keep_with_next = True
        return t
    # --- الرأس والتذييل
    def _head(s, sec):
        b, hd = s.b, sec.header; hd.is_linked_to_previous = False
        def logo(c):
            p = s.par(c, first=True, align=AL.RIGHT)
            if b["logo"]: p.add_run().add_picture(b["logo"], height=Cm(1.7))
            else: s.run(p, "شعار الجهة", 10, color="9AA5AA")
        def nm(c):
            p = s.par(c, b["name"], 14, True, b["primary"], first=True); p.paragraph_format.space_after = Pt(1)
            sub = "   |   ".join(x for x in (f"ترخيص / سجل: {b['license']}" if b["license"] else "", f"الرقم الضريبي: {b['vat']}" if b["vat"] else "") if x)
            if sub: q = s.par(c, sub, 9, color="6B757B"); q.paragraph_format.space_after = Pt(0)
        s.table([[nm, logo]], [12, 5], head=False, box=hd, border=None, pad=20); hd._element.remove(hd.paragraphs[0]._p)
        p = s.par(hd); p.paragraph_format.space_after = Pt(0); p.paragraph_format.line_spacing = Pt(4)
        x = el("w:pBdr"); x.append(el("w:bottom", val="single", sz=12, space=1, color=b["accent"])); pr = p._p.pPr; pr.insert(0, x)
        s.fixp(p)
    def _foot(s, sec, title):
        ft = sec.footer; ft.is_linked_to_previous = False; p = s.par(ft, first=True, align=AL.CENTER)
        s.run(p, (s.b["contact"] + "   |   " if s.b["contact"] else "") + "صفحة ", 9, color="6B757B"); s.field(p, "PAGE"); s.run(p, " من ", 9, color="6B757B"); s.field(p, "NUMPAGES")
    def fixp(s, p):
        o = ["pStyle","keepNext","keepLines","pageBreakBefore","framePr","widowControl","numPr","suppressLineNumbers","pBdr","shd","tabs","suppressAutoHyphens","kinsoku","wordWrap","overflowPunct","topLinePunct","autoSpaceDE","autoSpaceDN","bidi","adjustRightInd","snapToGrid","spacing","ind","contextualSpacing","mirrorIndents","suppressOverlap","jc","textDirection","textAlignment","textboxTightWrap","outlineLvl","divId","cnfStyle","rPr","sectPr","pPrChange"]
        pr = p._p.pPr
        if pr is not None: ch = sorted(pr, key=lambda e: o.index(e.tag.split("}")[1])); [pr.remove(e) for e in ch]; [pr.append(e) for e in ch]
    def newpage(s):
        p = s.par(s.d); p.paragraph_format.page_break_before = True; p.paragraph_format.space_after = Pt(0); p.paragraph_format.line_spacing = Pt(1)
    def save(s, path):
        ro = ["rStyle","rFonts","b","bCs","i","iCs","caps","strike","color","spacing","w","kern","position","sz","szCs","highlight","u","effect","bdr","shd","vertAlign","rtl","cs","lang"]
        parts = [s.d.element.body] + ([] if s.lh else [s.d.sections[0].header._element, s.d.sections[0].footer._element])
        from docx.text.paragraph import Paragraph
        for part in parts:
            for p in part.iter(qn("w:p")): s.fixp(Paragraph(p, None))
            for r in part.iter(qn("w:rPr")):
                if all(e.tag.split("}")[1] in ro for e in r): ch = sorted(r, key=lambda e: ro.index(e.tag.split("}")[1])); [r.remove(e) for e in ch]; [r.append(e) for e in ch]
        sp = s.d.element.body.sectPr; so = ["headerReference","footerReference","footnotePr","endnotePr","type","pgSz","pgMar","paperSrc","pgBorders","lnNumType","pgNumType","cols","formProt","vAlign","noEndnote","titlePg","textDirection","bidi","rtlGutter","docGrid","printerSettings"]
        ch = sorted(sp, key=lambda e: so.index(e.tag.split("}")[1])); [sp.remove(e) for e in ch]; [sp.append(e) for e in ch]
        for z in s.d.settings.element.iter(qn('w:zoom')): z.set(qn('w:percent'), '100')
        s.d.save(path); print(path)
def bar(val, mx, color, w=300, h=26):
    from PIL import Image, ImageDraw
    im = Image.new("RGB", (w, h), "white"); L = max(2, round(w * float(val) / float(mx))) if mx and val > 0 else 0
    if L: ImageDraw.Draw(im).rectangle([w - L, 3, w, h - 4], fill="#" + color)
    f = io.BytesIO(); im.save(f, "PNG"); f.seek(0); return f
