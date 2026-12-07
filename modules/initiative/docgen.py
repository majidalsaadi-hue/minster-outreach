# Documents the initiative produces: meeting minutes in the approved «وقائع» template,
# an entity briefing file (Word), and opportunity cards (PowerPoint on the MISA master).
# Also keeps a permanent copy of uploaded and generated files on this computer.

import copy
import io
import re
from datetime import date
from pathlib import Path

from docx import Document
from docx.text.paragraph import Paragraph
from pptx import Presentation
from pptx.dml.color import RGBColor as PRGB
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Emu, Pt as PPt

from modules.initiative import store as S
from modules.initiative import reports as R

ROOT = Path(__file__).resolve().parent.parent.parent
WAQAI = ROOT / "templates" / "waqai_template.docx"
MISA_PPTX = ROOT / "templates" / "minister_brief_template.pptx"
FILES = Path.home() / ".misa_crm" / "files"


# ── permanent copies ─────────────────────────────────────────────────────────
def keep(kind: str, name: str, data: bytes) -> str:
    """Save a file under ~/.misa_crm/files/<kind>/ and return its path relative to that folder."""
    safe = re.sub(r'[\\/:*?"<>|]+', "_", name).strip() or "file"
    folder = FILES / kind
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / safe
    stem, suf, n = path.stem, path.suffix, 1
    while path.exists():
        n += 1
        path = folder / f"{stem}_{n}{suf}"
    path.write_bytes(data)
    return str(path.relative_to(FILES))


def load(rel: str):
    p = FILES / str(rel)
    return p.read_bytes() if rel and p.exists() else None


# ── minutes (approved template) ──────────────────────────────────────────────
def _set_cell(cell, text):
    ps = cell.paragraphs
    for p in ps[1:]:
        p._p.getparent().remove(p._p)
    p = ps[0]
    if p.runs:
        p.runs[0].text = text
        for r in p.runs[1:]:
            r._r.getparent().remove(r._r)
    else:
        p.add_run(text)


def _uniq(row):
    out, seen = [], set()
    for c in row.cells:
        if id(c._tc) not in seen:
            seen.add(id(c._tc))
            out.append(c)
    return out


def _fill_rows(tbl, data, start=1):
    rows = tbl.rows
    tmpl = copy.deepcopy(rows[start]._tr)
    for r in list(rows)[start:]:
        r._tr.getparent().remove(r._tr)
    for vals in data or [["", "", "", ""]]:
        tr = copy.deepcopy(tmpl)
        tbl._tbl.append(tr)
        for c, v in zip(_uniq(tbl.rows[-1]), vals):
            _set_cell(c, str(v or ""))


def minutes_docx(spec: dict) -> bytes:
    """spec: title, location, day, date, points[], tasks[[task, owner, priority, due]], attendees[[name, role]]."""
    d = Document(str(WAQAI))
    T = d.tables
    meta = [[spec.get("title", ""), spec.get("location", ""), spec.get("day", ""), spec.get("date", "")]]
    for r, vals in zip(list(T[0].rows)[1:4], meta + [["", "", "", ""]] * 2):
        for c, v in zip(_uniq(r), vals):
            _set_cell(c, v or "")
    cell = T[1].rows[0].cells[0]
    ps = cell.paragraphs
    tp, last = copy.deepcopy(ps[0]._p), copy.deepcopy(ps[-1]._p)
    for p in ps:
        p._p.getparent().remove(p._p)
    for b in spec.get("points") or [""]:
        np_ = copy.deepcopy(tp)
        cell._tc.append(np_)
        para = Paragraph(np_, cell)
        b = str(b).strip()
        if not b.startswith(("•", "##")):
            b = "• " + b
        if para.runs:
            para.runs[0].text = b.lstrip("#").strip()
            para.runs[0].bold = b.startswith("##")
            for r in para.runs[1:]:
                r._r.getparent().remove(r._r)
        else:
            para.add_run(b)
    cell._tc.append(last)
    _fill_rows(T[2], [[str(i + 1)] + list(t)[:4] for i, t in enumerate(spec.get("tasks") or [])])
    _fill_rows(T[3], [[str(i + 1)] + list(a)[:2] for i, a in enumerate(spec.get("attendees") or [])])
    buf = io.BytesIO()
    d.save(buf)
    return buf.getvalue()


# ── entity briefing (Word) ───────────────────────────────────────────────────
def briefing_docx(card: dict, ai: dict = None) -> bytes:
    """card: the entity's data assembled by the page; ai: the optional Claude briefing."""
    ai = ai or {}
    doc = R._new_doc(f"ملف تحضيري: {card['name']}", f"{card.get('country_ar') or card.get('country') or ''} · "
                     f"{card.get('type') or ''} · أُعد في {date.today():%Y-%m-%d}")
    if ai.get("about"):
        R._heading(doc, "نبذة عن الجهة")
        R._para(doc, ai["about"])
    if ai.get("company_type"):
        R._para(doc, "نوع الجهة: " + ai["company_type"])
    R._heading(doc, "بيانات أساسية")
    R._table(doc, ["البند", "القيمة"], [[k, v] for k, v in card.get("facts", []) if S.clean(v)])
    R._heading(doc, "العلاقة والاجتماعات")
    if ai.get("relationship"):
        R._para(doc, ai["relationship"])
    if card.get("meetings"):
        R._table(doc, ["التاريخ", "النوع", "الخلاصة", "الخطوات التالية"], card["meetings"])
    else:
        R._para(doc, "لا توجد اجتماعات مسجلة.")
    R._heading(doc, "الفرص")
    if card.get("opportunities"):
        R._table(doc, ["الفرصة", "المدينة", "القيمة (مليون دولار)", "المرحلة", "مناسبة؟"], card["opportunities"])
    for x in ai.get("fit_opportunities") or []:
        R._bullet(doc, x)
    if not card.get("opportunities") and not ai.get("fit_opportunities"):
        R._para(doc, "لم تُربط فرص بعد.")
    if card.get("challenges"):
        R._heading(doc, "التحديات")
        R._para(doc, card["challenges"])
    for title, k in (("نقاط الحديث", "talking_points"), ("أسئلة نطرحها", "questions"),
                     ("ما نطلبه منهم", "asks"), ("ما ينبغي الانتباه له", "watch_outs")):
        if ai.get(k):
            R._heading(doc, title)
            for x in ai[k]:
                R._bullet(doc, x)
    if not ai.get("talking_points") and card.get("default_points"):
        R._heading(doc, "نقاط الحديث")
        for x in card["default_points"]:
            R._bullet(doc, x)
    if card.get("tasks"):
        R._heading(doc, "المهام المفتوحة")
        R._table(doc, ["المهمة", "المسؤول", "الموعد", "الحالة"], card["tasks"])
    if ai:
        R._para(doc, "النبذة ونقاط الحديث مولّدة آلياً، وتحتاج مراجعة قبل الاستخدام.", size=9, color=R.GOLD)
    return R._bytes(doc)


# ── opportunity cards (PowerPoint) ───────────────────────────────────────────
GREEN, GOLD, GREY, LIGHT, WHITE = PRGB(0x14, 0x5C, 0x42), PRGB(0x8A, 0x6E, 0x3D), PRGB(0x55, 0x55, 0x55), \
    PRGB(0xEE, 0xF4, 0xF1), PRGB(0xFF, 0xFF, 0xFF)
FONT = "Segoe UI"


def _rtl_text(tf, lines, size=12, bold=False, color=GREY, align=PP_ALIGN.RIGHT):
    tf.clear()
    tf.word_wrap = True
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p._p.get_or_add_pPr().set("rtl", "1")
        b = bold
        if isinstance(line, tuple):
            line, b = line
        r = p.add_run()
        r.text = str(line)
        r.font.size = PPt(size)
        r.font.bold = b
        r.font.name = FONT
        r.font.color.rgb = color
        rPr = r._r.get_or_add_rPr()
        rPr.append(rPr.makeelement("{http://schemas.openxmlformats.org/drawingml/2006/main}cs", {"typeface": FONT}))


def _box(slide, x, y, w, h, fill=None, line=None):
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Emu(x), Emu(y), Emu(w), Emu(h))
    style = s._element.find("{http://schemas.openxmlformats.org/presentationml/2006/main}style")
    if style is not None:      # drop the theme style: no shadow, no theme text colour
        s._element.remove(style)
    if fill is None:
        s.fill.background()
    else:
        s.fill.solid()
        s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
        s.line.width = PPt(0.75)
    s.shadow.inherit = False
    tf = s.text_frame
    tf.margin_left = tf.margin_right = Emu(90000)
    tf.margin_top = tf.margin_bottom = Emu(50000)
    tf.vertical_anchor = MSO_ANCHOR.TOP
    return s


def _split(v):
    return [x.strip(" •-") for x in re.split(r"[;؛\n]+", S.clean(v) or "") if x.strip(" •-")]


def _blank_deck():
    prs = Presentation(str(MISA_PPTX))
    ids = prs.slides._sldIdLst
    for sid in list(ids):
        prs.part.drop_rel(sid.rId)
        ids.remove(sid)
    layout = next((l for l in prs.slide_layouts if l.name == "Title Only"), prs.slide_layouts[0])
    return prs, layout


def opportunity_pptx(opps: list) -> bytes:
    """One slide per opportunity. opps: list of dicts with the GI Opportunities columns."""
    prs, layout = _blank_deck()
    W, H = prs.slide_width, prs.slide_height
    M = int(W * 0.04)
    for o in opps:
        s = prs.slides.add_slide(layout)
        if s.shapes.title is not None:
            ttl = s.shapes.title
            ttl.left, ttl.top, ttl.width, ttl.height = Emu(M), Emu(int(H * 0.05)), Emu(W - 2 * M), Emu(int(H * 0.11))
            _rtl_text(ttl.text_frame, [S.clean(o.get("Title")) or "فرصة استثمارية"], size=24, bold=True, color=GREEN)
        top = int(H * 0.19)
        # sub line
        sub = " · ".join(x for x in (S.clean(o.get("Sector")), S.clean(o.get("City")), S.clean(o.get("Region"))) if x)
        t = _box(s, M, top, W - 2 * M, int(H * 0.05))
        _rtl_text(t.text_frame, [sub], size=13, color=GOLD, bold=True)
        # fact tiles (rightmost first)
        facts = [("القيمة", (f"{o.get('Value (USD m)')} مليون دولار" if S.clean(o.get("Value (USD m)")) else "—")),
                 ("نوع الفرصة", S.clean(o.get("Opportunity Type")) or "—"),
                 ("المصدر", S.clean(o.get("Source")) or "—"),
                 ("المدينة", S.clean(o.get("City")) or "—"),
                 ("وجود مشترٍ", S.clean(o.get("Offtaker")) or "—"),
                 ("العائد المتوقع", S.clean(o.get("Expected Return")) or "—"),
                 ("فترة الاسترداد", S.clean(o.get("Payback")) or "—"),
                 ("الجهة المالكة", S.clean(o.get("Owner Entity")) or "—")]
        cols, gap = 4, int(W * 0.012)
        tw = int((W - 2 * M - gap * (cols - 1)) / cols)
        th = int(H * 0.115)
        y0 = top + int(H * 0.065)
        for i, (k, v) in enumerate(facts):
            r, c = divmod(i, cols)
            x = W - M - (c + 1) * tw - c * gap
            y = y0 + r * (th + gap)
            b = _box(s, x, y, tw, th, fill=LIGHT)
            _rtl_text(b.text_frame, [(k, True), v], size=11, color=GREEN)
            b.text_frame.paragraphs[1].runs[0].font.color.rgb = GREY
            b.text_frame.paragraphs[1].runs[0].font.size = PPt(12 if len(v) < 40 else 10)
        # summary + facts (right) and incentives (left)
        y1 = y0 + 2 * (th + gap) + gap
        hh = H - y1 - int(H * 0.08)
        half = int((W - 2 * M - gap) / 2)
        right = _box(s, W - M - half, y1, half, hh, line=GREEN)
        lines = [("نبذة عن الفرصة", True)] + _split(o.get("Summary"))[:3]
        kf = _split(o.get("Key Facts"))
        if kf:
            lines += [("أبرز الحقائق", True)] + ["• " + x for x in kf[:5]]
        _rtl_text(right.text_frame, lines, size=11)
        for p in right.text_frame.paragraphs:
            if p.runs and p.runs[0].font.bold:
                p.runs[0].font.color.rgb = GREEN
        left = _box(s, M, y1, half, hh, line=GOLD)
        lines = [("الحوافز القطاعية", True)] + ["• " + x for x in _split(o.get("Sector Incentives"))[:4] or ["—"]]
        lines += [("حوافز المستثمر", True)] + ["• " + x for x in _split(o.get("Investor Incentives"))[:4] or ["—"]]
        _rtl_text(left.text_frame, lines, size=11)
        for p in left.text_frame.paragraphs:
            if p.runs and p.runs[0].font.bold:
                p.runs[0].font.color.rgb = GOLD
        foot = _box(s, M, H - int(H * 0.07), int(W * 0.55), int(H * 0.04))
        _rtl_text(foot.text_frame, align=PP_ALIGN.LEFT, lines= [f"{S.clean(o.get('Opportunity ID')) or ''} · الحالة: {S.clean(o.get('Status')) or 'متاحة'}"
                                    f" · آخر تحديث {S.clean(o.get('Last Updated')) or date.today()}"], size=9, color=GREY)
    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()
