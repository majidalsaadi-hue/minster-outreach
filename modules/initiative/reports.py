# Exports for the initiative: one Excel workbook of all tables, a brief for a country or a
# trip, and a periodic update for the Minister. Word files are right-to-left Arabic.

import io
from datetime import date, timedelta

import pandas as pd
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

from modules.initiative import store as S

GREEN = RGBColor(0x14, 0x5C, 0x42)
GOLD = RGBColor(0x8A, 0x6E, 0x3D)
FONT = "Segoe UI"
MET = ["تم الاجتماع", "متابعة", "صفقة"]


# ── Excel ────────────────────────────────────────────────────────────────────
def excel_bytes(dfs: dict) -> bytes:
    names = {S.COUNTRIES: "الدول", S.TARGETS: "المستهدفون", S.TRIPS: "الرحلات",
             S.ENGAGEMENTS: "الاجتماعات", S.COUNCILS: "مجالس الأعمال", S.STAKEHOLDERS: "الجهات الحكومية والداعمة",
             S.TASKS: "المهام", S.OPPS: "الفرص", S.LINKS: "ربط الفرص بالجهات", S.RELATIONS: "علاقات الممولين"}
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        for t, n in names.items():
            S.get(dfs, t).to_excel(xw, sheet_name=n, index=False)
        for ws in xw.book.worksheets:
            ws.sheet_view.rightToLeft = True
            ws.freeze_panes = "A2"
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = 22
    return buf.getvalue()


# ── Word helpers ─────────────────────────────────────────────────────────────
def _rtl_par(p):
    pPr = p._p.get_or_add_pPr()
    b = OxmlElement("w:bidi")
    pPr.append(b)
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT


def _run(p, text, bold=False, size=11, color=None):
    r = p.add_run(text)
    r.bold = bold
    r.font.size = Pt(size)
    r.font.name = FONT
    rPr = r._r.get_or_add_rPr()
    rf = rPr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rPr.append(rf)
    rf.set(qn("w:cs"), FONT)
    rtl = OxmlElement("w:rtl")
    rPr.append(rtl)
    szcs = OxmlElement("w:szCs")
    szcs.set(qn("w:val"), str(size * 2))
    rPr.append(szcs)
    if bold:
        rPr.append(OxmlElement("w:bCs"))
    if color is not None:
        r.font.color.rgb = color
    return r


def _para(doc, text="", bold=False, size=11, color=None, space_after=4):
    p = doc.add_paragraph()
    _rtl_par(p)
    p.paragraph_format.space_after = Pt(space_after)
    if text:
        _run(p, text, bold, size, color)
    return p


def _heading(doc, text):
    return _para(doc, text, bold=True, size=14, color=GREEN, space_after=6)


def _bullet(doc, text):
    return _para(doc, "• " + text, size=11)


def _table(doc, headers, rows):
    """A right-to-left table: the first header is the rightmost column."""
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.RIGHT
    tblPr = t._tbl.tblPr
    bv = OxmlElement("w:bidiVisual")
    tblPr.append(bv)
    for i, h in enumerate(headers):
        c = t.rows[0].cells[i]
        c.paragraphs[0].text = ""
        _rtl_par(c.paragraphs[0])
        _run(c.paragraphs[0], h, bold=True, size=10, color=RGBColor(0xFF, 0xFF, 0xFF))
        sh = OxmlElement("w:shd")
        sh.set(qn("w:val"), "clear")
        sh.set(qn("w:fill"), "145C42")
        c._tc.get_or_add_tcPr().append(sh)
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cells[i].paragraphs[0].text = ""
            _rtl_par(cells[i].paragraphs[0])
            _run(cells[i].paragraphs[0], "" if v is None else str(v), size=10)
    doc.add_paragraph()
    return t


def _new_doc(title, subtitle):
    doc = Document()
    sec = doc.sections[0]
    sp = sec._sectPr
    sp.append(OxmlElement("w:bidi"))
    _para(doc, title, bold=True, size=18, color=GREEN, space_after=2)
    _para(doc, subtitle, size=11, color=GOLD, space_after=10)
    return doc


def _bytes(doc) -> bytes:
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def _v(x):
    return S.clean(x) or "—"


# ── brief for one country or one trip ────────────────────────────────────────
def brief_bytes(dfs: dict, countries: list, title: str) -> bytes:
    tg = S.get(dfs, S.TARGETS)
    tg = tg[tg["Country"].isin(countries)]
    en = S.get(dfs, S.ENGAGEMENTS)
    en = en[en["Country"].isin(countries)]
    cn = S.get(dfs, S.COUNCILS)
    cn = cn[cn["Country"].isin(countries)]
    st = S.get(dfs, S.STAKEHOLDERS)
    st = st[st["Country"].isin(countries)]
    cs = S.get(dfs, S.COUNTRIES)
    cs = cs[cs["Country"].isin(countries)]

    doc = _new_doc(title, f"تنمية الاستثمارات من الدول المستهدفة · إحاطة بتاريخ {date.today():%Y-%m-%d}")

    _heading(doc, "ملخص")
    pri = tg["Priority"].isin(["A", "B"]).sum()
    met = tg["Status"].isin(MET).sum()
    _bullet(doc, f"المستهدفون: {len(tg)}، منهم {pri} بأولوية أ أو ب")
    _bullet(doc, f"تم التواصل: {(tg['Contacted'] == 'نعم').sum()} · لقاءات مؤكدة: {(tg['Status'] == 'اجتماع مؤكد').sum()} · تمت اللقاءات: {met}")
    _bullet(doc, f"الاجتماعات المسجلة: {len(en)} · المهام المفتوحة: {(en['Status'] != 'مغلق').sum()}")

    if not cs.empty:
        _heading(doc, "الدول")
        _table(doc, ["الدولة", "التصنيف", "المرحلة", "رصيدها في المملكة 2025 (مليون ريال)", "مجلس الأعمال"],
               [[_v(r["Country (AR)"]) if S.clean(r["Country (AR)"]) else r["Country"], _v(r["Importance"]), _v(r["Phase"]),
                 _v(r["FDI Stock KSA 2025 (SAR m)"]), _v(r["Business Council"])] for _, r in cs.iterrows()])

    if not cn.empty:
        _heading(doc, "مجالس الأعمال")
        _table(doc, ["المجلس", "الرئيس (الجانب السعودي)", "التواصل", "الجهة النظيرة", "رئيسها"],
               [[_v(r["Council"]), _v(r["Saudi Chair"]), _v(r["Chair Contact"]), _v(r["Counterpart"]), _v(r["Counterpart Head"])] for _, r in cn.iterrows()])

    top = tg[tg["Priority"].isin(["A", "B"])].sort_values(["Priority", "Country", "Entity"])
    if not top.empty:
        _heading(doc, "المستهدفون ذوو الأولوية")
        _table(doc, ["الجهة", "الدولة", "الأولوية", "الحالة", "الخطوة القادمة", "مدير العلاقة"],
               [[_v(r["Entity"]), _v(r["Country"]), _v(r["Priority"]), _v(r["Status"]), _v(r["Next Step"]), _v(r["RM"])] for _, r in top.iterrows()])

    gov = st[st["Type"].astype(str).str.contains("حكومية|هيئة", na=False)]
    if not gov.empty:
        _heading(doc, "الجهات الحكومية والداعمة")
        _table(doc, ["الجهة", "الممثل", "المنصب", "الدولة"],
               [[_v(r["Entity"]), _v(r["Representative"]), _v(r["Title"]), _v(r["Country"])] for _, r in gov.head(25).iterrows()])

    if not en.empty:
        _heading(doc, "الاجتماعات والخطوات التالية")
        for _, r in en.sort_values("Date", ascending=False).iterrows():
            _para(doc, f"{_v(r['Date'])} · {_v(r['Type'])} · {_v(r['Counterpart'])}", bold=True, size=11)
            if S.clean(r["Summary"]):
                _bullet(doc, r["Summary"])
            if S.clean(r["Next Steps"]):
                _bullet(doc, f"الخطوات التالية: {r['Next Steps']} ({_v(r['Owner'])}، {_v(r['Due Date'])})")
    return _bytes(doc)


# ── periodic update for the Minister ─────────────────────────────────────────
def update_bytes(dfs: dict, start: date, end: date) -> bytes:
    tg = S.get(dfs, S.TARGETS)
    en = S.get(dfs, S.ENGAGEMENTS)
    tr = S.get(dfs, S.TRIPS)
    d = pd.to_datetime(en["Date"], errors="coerce").dt.date
    period = en[(d >= start) & (d <= end)]

    doc = _new_doc("تحديث المبادرة: تنمية الاستثمارات من الدول المستهدفة",
                   f"الفترة من {start:%Y-%m-%d} إلى {end:%Y-%m-%d}")

    _heading(doc, "المؤشرات")
    _table(doc, ["المؤشر", "العدد"], [
        ["المستهدفون في القاعدة", len(tg)],
        ["أولوية أ و ب", int(tg["Priority"].isin(["A", "B"]).sum())],
        ["تم التواصل", int((tg["Contacted"] == "نعم").sum())],
        ["لقاءات مؤكدة", int((tg["Status"] == "اجتماع مؤكد").sum())],
        ["تمت اللقاءات", int(tg["Status"].isin(MET).sum())],
        ["صفقات", int((tg["Status"] == "صفقة").sum())],
        ["اجتماعات الفترة", len(period)],
    ])

    _heading(doc, "اجتماعات الفترة")
    if period.empty:
        _bullet(doc, "لا توجد اجتماعات مسجلة في الفترة")
    for typ in S.ENGAGEMENT_TYPES:
        sub = period[period["Type"] == typ]
        if sub.empty:
            continue
        _para(doc, typ, bold=True, size=12, color=GOLD)
        for _, r in sub.sort_values("Date").iterrows():
            line = f"{_v(r['Date'])} · {_v(r['Counterpart'])}"
            if S.clean(r["Country"]):
                line += f" ({r['Country']})"
            if S.clean(r["Summary"]):
                line += f": {r['Summary']}"
            _bullet(doc, line)

    _heading(doc, "الرحلات القادمة")
    up = tr[~tr["Status"].isin(["منتهٍ"])]
    _table(doc, ["المرحلة", "النافذة", "الدول", "الحالة", "المستهدفون"],
           [[_v(r["Phase"]), _v(r["Window"]), _v(r["Countries"]), _v(r["Status"]), _v(r["Planned Targets"])] for _, r in up.iterrows()])

    _heading(doc, "المهام المفتوحة")
    op = en[en["Status"] != "مغلق"].copy()
    if op.empty:
        _bullet(doc, "لا توجد مهام مفتوحة")
    else:
        op["_d"] = pd.to_datetime(op["Due Date"], errors="coerce")
        _table(doc, ["المهمة", "المسؤول", "الموعد", "الحالة", "الجهة"],
               [[_v(r["Next Steps"]), _v(r["Owner"]), _v(r["Due Date"]), _v(r["Status"]), _v(r["Counterpart"])]
                for _, r in op.sort_values("_d").iterrows() if S.clean(r["Next Steps"])])

    blocked = tg[tg["Status"] == "متوقف (امتثال)"]
    if not blocked.empty:
        _heading(doc, "معوقات")
        for _, r in blocked.iterrows():
            _bullet(doc, f"{r['Entity']} ({r['Country']}): متوقف لأسباب الامتثال")
    return _bytes(doc)


def default_period():
    end = date.today()
    return end - timedelta(days=7), end
