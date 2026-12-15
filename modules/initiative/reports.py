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


# ── Master Tracker and daily tracker, rebuilt from the system ────────────────
from openpyxl import Workbook
from openpyxl.styles import Font as XFont, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

_HF = XFont(name=FONT, bold=True, color="FFFFFF", size=10)
_HFILL = PatternFill("solid", fgColor="145C42")
_BF = XFont(name=FONT, size=10)
_AL = Alignment(horizontal="right", vertical="top", wrap_text=True, readingOrder=2)
_B = Border(*(Side(style="thin", color="D0D7D3"),) * 4)
_PRI_AR = {"A": "أ", "B": "ب", "C": "ج"}


def _sheet(wb, name, title, sub, headers, rows, widths=None, lists=None, first=False):
    ws = wb.active if first else wb.create_sheet(name)
    ws.title = name
    ws.sheet_view.rightToLeft = True
    ws["A1"], ws["A2"] = title, sub
    ws["A1"].font = XFont(name=FONT, bold=True, size=14, color="145C42")
    ws["A2"].font = XFont(name=FONT, size=9, color="666666")
    for j, h in enumerate(headers, 1):
        c = ws.cell(4, j, h)
        c.font, c.fill, c.border = _HF, _HFILL, _B
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True, readingOrder=2)
        ws.column_dimensions[get_column_letter(j)].width = (widths or {}).get(h, 16)
    for i, row in enumerate(rows, 5):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, "" if v is None else v)
            c.font, c.alignment, c.border = _BF, _AL, _B
            if isinstance(v, str) and v[:1].isdigit() and v.replace("+", "").replace(" ", "").isdigit():
                c.number_format = "@"
    ws.freeze_panes = "D5"
    if rows:
        ws.auto_filter.ref = f"A4:{get_column_letter(len(headers))}{len(rows) + 4}"
    for col, opts in (lists or {}).items():
        if col in headers:
            L = get_column_letter(headers.index(col) + 1)
            dv = DataValidation(type="list", formula1='"' + ",".join(opts) + '"', allow_blank=True)
            ws.add_data_validation(dv)
            dv.add(f"{L}5:{L}{len(rows) + 500}")
    return ws


def master_bytes(dfs: dict) -> bytes:
    """The consolidated Master Tracker as the system holds it now (same layout as the first one)."""
    from modules.initiative import entities as E
    E.migrate(dfs)
    j = E.journey(dfs)
    cty = S.get(dfs, S.COUNTRIES)
    ar = {r["Country"]: S.clean(r["Country (AR)"]) for _, r in cty.iterrows()}
    inside = set(cty["Country"].dropna())
    lk = S.get(dfs, S.LINKS).merge(S.get(dfs, S.OPPS)[["Opportunity ID", "Title"]], on="Opportunity ID", how="left")
    tk = S.get(dfs, S.TASKS)
    heads = ["المعرف", "الدولة", "Country", "ضمن القائمة (118)؟", "الجهة", "الدور", "نوع الجهة", "مصدر التصنيف", "القطاع",
             "الأولوية", "مرحلة رحلة المستثمر", "الحالة", "تم التواصل؟", "الفرص المرتبطة", "يوجد تحديات", "التحديات",
             "الإقامة المميزة", "الخطوة القادمة", "موعد الخطوة", "المهام المفتوحة", "مدير العلاقة", "جهة الاتصال", "المنصب",
             "الجوال", "البريد", "جهات اتصال أخرى", "ملاحظات", "الملف المصدر", "آخر تحديث", "موصى به من",
             "الفرصة المعروضة", "مصدر الفرصة", "الامتثال", "الحضور في المملكة"]
    rows = []
    for _, r in S.get(dfs, S.TARGETS).iterrows():
        k = r["Target ID"]
        st_ = j.get(k, -1)
        ops = lk[lk["Entity Key"] == k]["Title"].dropna().tolist()
        open_t = tk[(tk["Entity Key"] == k) & (tk["Status"] != "مكتملة")]["Task"].dropna().tolist()
        rows.append([k, ar.get(r["Country"]) or r["Country"], r["Country"],
                     S.NOT_APPLICABLE if S.clean(r.get("Entity Type")) in S.FINANCIER_TYPES else
                     (S.clean(r.get("In List")) or ("ضمن القائمة" if r["Country"] in inside else "خارج القائمة")),
                     r["Entity"], S.clean(r.get("Role")) or "مستهدف", S.clean(r.get("Entity Type")), S.clean(r.get("Type Source")),
                     S.clean(r.get("Sector")), _PRI_AR.get(S.clean(r.get("Priority")) or "", S.clean(r.get("Priority"))),
                     S.JOURNEY[st_] if st_ >= 0 else "لم يبدأ", S.clean(r.get("Status")), S.clean(r.get("Contacted")),
                     "، ".join(ops), "نعم" if S.clean(r.get("Challenges")) else "", S.clean(r.get("Challenges")),
                     S.clean(r.get("Residency Status")), S.clean(r.get("Next Step")), S.clean(r.get("Next Step Date")),
                     "؛ ".join(open_t), S.clean(r.get("RM")), S.clean(r.get("Contact Name")), S.clean(r.get("Title")),
                     S.clean(r.get("Mobile")), S.clean(r.get("Email")), S.clean(r.get("Other Contacts")), S.clean(r.get("Notes")),
                     S.clean(r.get("Source File")), S.clean(r.get("Last Updated")), S.clean(r.get("Recommended By")),
                     S.clean(r.get("Opportunity")), S.clean(r.get("Opportunity Source")), S.clean(r.get("Compliance")),
                     S.clean(r.get("KSA Presence"))])
    E.ensure_ids(dfs)
    for _, r in S.get(dfs, S.STAKEHOLDERS).iterrows():
        rows.append([r["Stakeholder ID"], ar.get(r["Country"]) or r["Country"], r["Country"],
                     S.clean(r.get("In List")) or ("ضمن القائمة" if r["Country"] in inside else "خارج القائمة"),
                     r["Entity"], S.clean(r.get("Type")) or "جهة داعمة", S.clean(r.get("Entity Type")), "", S.clean(r.get("Sector")),
                     "", "", "", "", "", "", "", "", "", "",
                     "؛ ".join(tk[(tk["Entity Key"] == r["Stakeholder ID"]) & (tk["Status"] != "مكتملة")]["Task"].dropna()),
                     "", S.clean(r.get("Representative")), S.clean(r.get("Title")), S.clean(r.get("Mobile")),
                     S.clean(r.get("Email")), S.clean(r.get("Liaison Officer")), S.clean(r.get("Note")), "", "", "", "", "", ""])
    rows.sort(key=lambda x: ({"ضمن القائمة": 0, "خارج القائمة": 1}.get(x[3], 2), str(x[1]), x[5] != "مستهدف", str(x[4]).lower()))
    wb = Workbook()
    lists = {"ضمن القائمة (118)؟": S.IN_LIST, "نوع الجهة": S.ENTITY_TYPES, "الأولوية": ["أ", "ب", "ج"],
             "مرحلة رحلة المستثمر": ["لم يبدأ"] + S.JOURNEY, "الحالة": S.STATUSES, "تم التواصل؟": S.YES_NO,
             "الإقامة المميزة": S.RESIDENCY}
    _sheet(wb, "الماستر", "الماستر تراكر · مبادرة تنمية الاستثمارات من الدول المستهدفة",
           f"مُصدَّر من النظام في {S.today()} · لتحديثه: عدّل ثم ارفعه في النظام", heads, rows,
           {"الجهة": 30, "التحديات": 28, "الخطوة القادمة": 28, "المهام المفتوحة": 30, "الفرص المرتبطة": 26, "ملاحظات": 30,
            "البريد": 26, "جهات اتصال أخرى": 28, "مرحلة رحلة المستثمر": 22}, lists, first=True)
    for table, (sheet, cols) in SYSTEM_SHEETS.items():
        df = S.get(dfs, table)
        _sheet(wb, sheet, sheet, "من النظام · تُقرأ عند رفع الماستر مرة أخرى", [ar for _, ar in cols],
               df[[en for en, _ in cols]].astype(object).where(df[[en for en, _ in cols]].notna(), None).values.tolist(),
               {ar: (36 if en in ("Task", "Summary", "Title", "Decisions", "Next Steps", "Council", "Entity") else 16) for en, ar in cols})
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# System tables carried inside the Master Tracker so one file moves everything (column, Arabic header).
SYSTEM_SHEETS = {
    S.COUNTRIES: ("الدول", [("Country", "Country"), ("Country (AR)", "الدولة"), ("Continent", "القارة"), ("Importance", "أهمية المجلس"),
                            ("Business Council", "مجلس الأعمال"), ("Alternative Channel", "قناة بديلة"), ("Phase", "المرحلة"),
                            ("FDI Stock KSA 2025 (SAR m)", "رصيد الاستثمار 2025 (مليون ريال)"), ("Note", "ملاحظة"),
                            ("Special File", "ملف خاص")]),
    S.COUNCILS: ("مجالس الأعمال", [("Council ID", "المعرف"), ("Council", "مجلس الأعمال"), ("Country", "Country"),
                                   ("Saudi Chair", "رئيس المجلس (الجانب السعودي)"), ("Chair Contact", "تواصل رئيس المجلس"),
                                   ("Counterpart", "الجهة النظيرة"), ("Counterpart Head", "رئيس الجهة النظيرة"),
                                   ("Counterpart Contact", "تواصل النظير"), ("Secretary", "أمين المجلس"),
                                   ("Secretary Contact", "تواصل أمين المجلس"), ("Rating", "تصنيف المجلس"), ("Email", "البريد"),
                                   ("Notes", "ملاحظات")]),
    S.ENGAGEMENTS: ("الاجتماعات", [("Engagement ID", "المعرف"), ("Date", "التاريخ"), ("Type", "النوع"), ("Country", "Country"),
                                   ("Counterpart", "الجهة"), ("Entity Key", "معرف الجهة"), ("Channel", "الطريقة"),
                                   ("MISA Attendees", "الحضور"), ("Summary", "الخلاصة"), ("Decisions", "أبرز النقاط"),
                                   ("Next Steps", "الخطوات التالية"), ("Status", "الحالة"), ("Minutes File", "ملف الوقائع"),
                                   ("Source File", "الملف المصدر")]),
    S.TASKS: ("المهام", [("Task ID", "المعرف"), ("Entity Key", "معرف الجهة"), ("Entity", "الجهة"), ("Country", "Country"),
                         ("Task", "المهمة"), ("Owner", "المسؤول"), ("Priority", "الأولوية"), ("Due Date", "الموعد"),
                         ("Status", "الحالة"), ("Engagement ID", "الاجتماع"), ("Created", "أُنشئت"), ("Done On", "أُنجزت"),
                         ("Notes", "ملاحظات"), ("Owner Entity", "الجهة المنفذة")]),
    S.OPPS: ("الفرص", [("Opportunity ID", "المعرف"), ("Title", "الفرصة"), ("City", "المدينة"), ("Region", "المنطقة"),
                       ("Value (USD m)", "القيمة (مليون دولار)"), ("Opportunity Type", "النوع"), ("Source", "المصدر"),
                       ("Sector", "القطاع"), ("Owner Entity", "الجهة المالكة"), ("Owner Contact", "تواصل المالك"),
                       ("Sector Incentives", "الحوافز القطاعية"), ("Investor Incentives", "حوافز المستثمر"),
                       ("Offtaker", "المشتري"), ("Expected Return", "العائد"), ("Payback", "الاسترداد"),
                       ("Land / Site", "الموقع"), ("Status", "الحالة"), ("Summary", "نبذة"), ("Key Facts", "حقائق"),
                       ("Source File", "الملف المصدر"), ("Created", "أُنشئت"), ("Last Updated", "آخر تحديث")]),
    S.LINKS: ("ربط الفرص", [("Link ID", "المعرف"), ("Opportunity ID", "الفرصة"), ("Entity Key", "معرف الجهة"),
                            ("Entity", "الجهة"), ("Country", "Country"), ("Role", "الدور"), ("Stage", "المرحلة"),
                            ("Presented On", "تاريخ العرض"), ("Fit", "مناسبة؟"), ("Financing Amount (USD m)", "مبلغ التمويل"),
                            ("Financing Share %", "النسبة %"), ("Notes", "ملاحظات"), ("Last Updated", "آخر تحديث")]),
    S.RELATIONS: ("علاقات الممولين", [("Relation ID", "المعرف"), ("Financier Key", "معرف الممول"), ("Financier", "الممول"),
                                      ("Company Key", "معرف الشركة"), ("Company", "الشركة"), ("Relation", "العلاقة"),
                                      ("Notes", "ملاحظات")]),
}

RECOMMENDERS = ["القطاع", "الاتحاد", "القطاع والاتحاد", "الاتحاد والجانب النظير", "الجانب النظير",
                "الاتحاد والقطاع والجانب النظير"]  # who recommended a target; the source stays a separate field

# investor class as shown in the daily file; an unverified class is exported empty so the user picks one
CLASS_AR = {"Family business": "شركة عائلية", "HNW": "ثري", "Corporate": "شركة", "Fund": "صندوق", "Corporate (verify)": None}
CLASS_EN = {v: k for k, v in CLASS_AR.items() if v}

DAILY_HEADS = ["#", "الدولة", "الجهة", "الفئة", "تم التواصل؟", "متاح للاجتماع", "الحالة", "اجتماع سابق", "التحدي أو الفرصة",
               "الفرصة المعروضة", "مصدر الفرصة", "مالك الفرصة", "مهتم بالفرصة؟",
               "مهتم بالإقامة المميزة؟", "نقل المقر الإقليمي؟", "الخطوة القادمة", "موعد الخطوة", "مدير العلاقة",
               "تواصل مدير العلاقة", "جهة الاتصال", "المنصب", "الجوال", "البريد", "القطاع", "آخر تحديث", "ملاحظات",
               "الأولوية", "العلاقة مع مكتب معالي الوزير", "نوع الجهة", "مرحلة رحلة المستثمر", "المهام المفتوحة",
               "المصدر", "موصى به من", "لديها مقر بالسعودية؟"]


FINAL_SHEET = "القائمة النهائية"   # targets someone recommended: the list the team works on (opportunities, relationship owner)
KSA_SHEET = "قائمة في المملكة"      # companies that already have a presence in the Kingdom: kept apart, no outreach


def in_ksa(value) -> bool:
    """True when the stored «KSA Presence» says the company is already in the Kingdom."""
    v = S.clean(value)
    return bool(v) and str(v).strip() not in ("لا", "No", "no", "-")


def daily_bytes(dfs: dict, countries: list) -> bytes:
    """The daily tracker for one or more countries, in the approved layout (re-uploadable)."""
    from modules.initiative import entities as E
    E.migrate(dfs)
    j = E.journey(dfs)
    cty = S.get(dfs, S.COUNTRIES)
    ar = {r["Country"]: S.clean(r["Country (AR)"]) or r["Country"] for _, r in cty.iterrows()}
    tg = S.get(dfs, S.TARGETS)
    tg = tg[tg["Country"].isin(countries)]
    tg = tg.assign(_o=tg["Priority"].map({"A": 0, "B": 1, "C": 2}).fillna(3)).sort_values(["Country", "_o", "Entity"])
    lk = S.get(dfs, S.LINKS).merge(S.get(dfs, S.OPPS)[["Opportunity ID", "Title", "Source", "Owner Entity"]], on="Opportunity ID", how="left")
    tk = S.get(dfs, S.TASKS)
    rows = []
    for n, (_, r) in enumerate(tg.iterrows(), 1):
        k = r["Target ID"]
        mine = lk[lk["Entity Key"] == k]
        st_ = j.get(k, -1)
        rows.append([n, ar.get(r["Country"], r["Country"]), r["Entity"], CLASS_AR.get(S.clean(r.get("Classification")), S.clean(r.get("Classification"))),
                     S.clean(r.get("Contacted")), S.clean(r.get("Available for Meeting")), S.clean(r.get("Status")),
                     S.clean(r.get("Prior Meeting")), S.clean(r.get("Challenges")),
                     "، ".join(mine["Title"].dropna()) or S.clean(r.get("Opportunity")),
                     "، ".join(mine["Source"].dropna().unique()) or S.clean(r.get("Opportunity Source")),
                     "، ".join(mine["Owner Entity"].dropna().unique()) or S.clean(r.get("Opportunity Owner")),
                     S.clean(r.get("Interested")), S.clean(r.get("Residency Status")), S.clean(r.get("Regional HQ")),
                     S.clean(r.get("Next Step")), S.clean(r.get("Next Step Date")), S.clean(r.get("RM")), None,
                     S.clean(r.get("Contact Name")), S.clean(r.get("Title")), S.clean(r.get("Mobile")), S.clean(r.get("Email")),
                     S.clean(r.get("Sector")), S.clean(r.get("Last Updated")), S.clean(r.get("Notes")),
                     _PRI_AR.get(S.clean(r.get("Priority")) or "", S.clean(r.get("Priority"))), S.clean(r.get("Relationship")),
                     S.clean(r.get("Entity Type")), S.JOURNEY[st_] if st_ >= 0 else "لم يبدأ",
                     "؛ ".join(tk[(tk["Entity Key"] == k) & (tk["Status"] != "مكتملة")]["Task"].dropna()),
                     S.clean(r.get("Source File")), S.clean(r.get("Recommended By")),
                     "نعم" if in_ksa(r.get("KSA Presence")) else None])
    name = "، ".join(ar.get(c, c) for c in countries)
    wb = Workbook()
    widths = {"الجهة": 28, "الخطوة القادمة": 28, "الفرصة المعروضة": 24, "المهام المفتوحة": 30, "البريد": 24}
    lists = {"الحالة": S.STATUSES, "تم التواصل؟": S.YES_NO, "متاح للاجتماع": S.AVAILABILITY, "مهتم بالفرصة؟": S.INTEREST,
             "مهتم بالإقامة المميزة؟": S.RESIDENCY, "نقل المقر الإقليمي؟": S.INTEREST, "الأولوية": ["أ", "ب", "ج"],
             "نوع الجهة": S.ENTITY_TYPES, "مرحلة رحلة المستثمر": ["لم يبدأ"] + S.JOURNEY,
             "موصى به من": RECOMMENDERS, "الفئة": list(CLASS_EN), "لديها مقر بالسعودية؟": S.YES_NO}
    # Three sections, same columns. Companies already in the Kingdom are kept apart: no outreach is needed.
    # Recommended targets (and not already in the Kingdom) form the final list: link opportunities, name relationship owners.
    here = [r for r in rows if r[-1] == "نعم"]
    final = [r for r in rows if r[-1] != "نعم" and r[-2]]
    rest = [r for r in rows if r[-1] != "نعم" and not r[-2]]
    for part in (final, rest, here):
        for n, r in enumerate(part, 1):
            r[0] = n
    _sheet(wb, "المتابعة اليومية", f"المتابعة اليومية · {name}", f"مُصدَّر من النظام في {S.today()} · عدّل ثم ارفعه في النظام",
           DAILY_HEADS, rest, widths, lists, first=True)
    if final:
        _sheet(wb, FINAL_SHEET, f"القائمة النهائية · {name}",
               "المستهدفون الموصى بهم: اربط الفرصة وسمِّ مدير العلاقة هنا · يُقرأ هذا القسم مع «المتابعة اليومية» عند الرفع",
               DAILY_HEADS, final, widths, lists)
    if here:
        _sheet(wb, KSA_SHEET, f"شركات قائمة في المملكة · {name}",
               "لديها مقر أو سجل استثماري في المملكة: خارج القائمة النهائية ولا يلزم التواصل معها",
               DAILY_HEADS, here, widths, lists)
    co = S.get(dfs, S.COUNCILS)
    co = co[co["Country"].isin(countries)]
    _sheet(wb, "مجالس الأعمال", "مجالس الأعمال", name,
           ["الدولة", "مجلس الأعمال", "رئيس المجلس (الجانب السعودي)", "تواصل رئيس المجلس", "الجهة النظيرة", "رئيس الجهة النظيرة",
            "تواصل النظير", "أمين المجلس", "تواصل أمين المجلس", "تصنيف المجلس", "ملاحظات"],
           [[ar.get(r["Country"], r["Country"]), r["Council"], S.clean(r["Saudi Chair"]), S.clean(r["Chair Contact"]),
             S.clean(r["Counterpart"]), S.clean(r["Counterpart Head"]), S.clean(r["Counterpart Contact"]), S.clean(r["Secretary"]),
             S.clean(r["Secretary Contact"]), S.clean(r["Rating"]), S.clean(r["Notes"])] for _, r in co.iterrows()],
           {"مجلس الأعمال": 30, "الجهة النظيرة": 30})
    sh = S.get(dfs, S.STAKEHOLDERS)
    sh = sh[sh["Country"].isin(countries)]
    _sheet(wb, "الجهات الحكومية والداعمة", "الجهات الحكومية والداعمة", name,
           ["الدولة", "الجهة", "الممثل", "المنصب", "النوع", "ملاحظة", "ضابط الاتصال", "تواصل ضابط الاتصال"],
           [[ar.get(r["Country"], r["Country"]), r["Entity"], S.clean(r["Representative"]), S.clean(r["Title"]), S.clean(r["Type"]),
             S.clean(r["Note"]), S.clean(r["Liaison Officer"]), S.clean(r["Liaison Contact"])] for _, r in sh.iterrows()],
           {"الجهة": 34})
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
