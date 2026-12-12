# PowerPoint decks the initiative produces, all editable and right-to-left:
#   • minister_update  – overview indicators → one slide per country → one slide per investor
#   • country_external – the external deck for a country (council, embassy, chambers), built on the
#                        saved external base deck (e.g. Romania / Belarus) with the country slides regenerated
#   • internal_update  – the saved internal deck with up-to-date status slides added before the closing slide
# Base decks are kept on this computer (~/.misa_crm/files/templates), never in the repository.

import copy
import io
from datetime import date
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

from modules.initiative import store as S
from modules.initiative import entities as E
from modules.initiative import docgen as D

GREEN, GOLD, GREY, LIGHT, WHITE, RED = (RGBColor(0x14, 0x5C, 0x42), RGBColor(0x8A, 0x6E, 0x3D), RGBColor(0x44, 0x44, 0x44),
                                        RGBColor(0xEE, 0xF4, 0xF1), RGBColor(0xFF, 0xFF, 0xFF), RGBColor(0xB0, 0x3A, 0x2E))
PALE = RGBColor(0xF7, 0xF3, 0xEA)
FONT = "Segoe UI"
TEMPLATES = D.FILES / "templates"
BASES = {"external": "external_base.pptx", "internal": "internal_deck.pptx", "minister": "minister_deck.pptx"}
CLOSING_WORDS = ("شكر", "انتهى")
# Titles of the country-specific slides in the external base deck; these are regenerated.
SLIDE_GROUPS = {   # slide-title keys → which generated slide replaces them
    "snapshot": ["في خطة المبادرة", "طبّقنا معايير الدراسة", "طبقنا معايير الدراسة", ": ما خرجنا به"],
    "opps": ["أمثلة المطابقة", "أمثلة الروابط", "الفرص المطروحة"],
    "steps": ["الخطوات القادمة", "التوصية والمطلوب"],
    "appendix": ["ذات الأولوية", "ذوو الأولوية", "المستثمرون المحتملون", "الشركات الرومانية", "الشركات البيلاروسية"],
    "drop": ["الخطة الزمنية ل"],          # the base country's own timeline
}
COUNTRY_SLIDE_KEYS = [k for v in SLIDE_GROUPS.values() for k in v]
MONTHS = ["يناير", "فبراير", "مارس", "أبريل", "مايو", "يونيو", "يوليو", "أغسطس", "سبتمبر", "أكتوبر", "نوفمبر", "ديسمبر"]


def today_ar():
    d = date.today()
    return f"{d.day} {MONTHS[d.month - 1]} {d.year}"


# ── base decks ───────────────────────────────────────────────────────────────
def base_path(kind: str) -> Path:
    return TEMPLATES / BASES[kind]


def save_base(kind: str, data: bytes) -> None:
    TEMPLATES.mkdir(parents=True, exist_ok=True)
    Presentation(io.BytesIO(data))          # refuse a file that is not a deck
    base_path(kind).write_bytes(data)


def has_base(kind: str) -> bool:
    return base_path(kind).exists()


def slide_titles(kind: str) -> list:
    if not has_base(kind):
        return []
    p = Presentation(str(base_path(kind)))
    return [_title_of(s) for s in p.slides]


def _is_closing(slide) -> bool:
    return any(w in _title_of(slide) for w in CLOSING_WORDS)


def _title_of(slide) -> str:
    t = slide.shapes.title
    if t is not None and t.has_text_frame and t.text_frame.text.strip():
        return t.text_frame.text.strip()
    for sh in slide.shapes:
        if sh.has_text_frame and sh.text_frame.text.strip():
            return sh.text_frame.text.strip()
    return ""


# ── deck wrapper ─────────────────────────────────────────────────────────────
class Deck:
    def __init__(self, path=None, keep_slides=False):
        src = path if path and Path(path).exists() else D.MISA_PPTX
        self.prs = Presentation(str(src))
        if not keep_slides:
            self.clear()
        self.W, self.H = self.prs.slide_width, self.prs.slide_height
        self.sc = self.W / 12192000
        names = [l.name for l in self.prs.slide_layouts]
        self.l_title = self._layout(["عنوان فقط", "Title Only"]) or self.prs.slide_layouts[0]
        self.l_cover = self._layout(["1_MISA - غلاف", "غلاف رئيسي", "Title Slide"]) or self.l_title
        self.l_end = self._layout(["8_MISA", "غلاف رئيسي", "Title Slide"]) or self.l_cover
        self.M = int(self.W * 0.04)
        self.top = int(self.H * 0.17)
        self.bottom = int(self.H * 0.88)
        self.header = self._find_header_slide() if keep_slides else None
        if self.header is not None:
            self.top = int(self.H * 0.21)

    def _find_header_slide(self):
        """A content slide whose header (band, logo, section label, title) new slides can copy (council-deck design)."""
        for sl in list(self.prs.slides)[1:]:
            shapes = list(sl.shapes)
            band = any(sh.left == 0 and sh.top == 0 and sh.width >= self.W * 0.95 and sh.height < self.H * 0.2 for sh in shapes)
            title = any(sh.is_placeholder and sh.top < self.H * 0.12 for sh in shapes)
            if band and title:
                return sl
        return None

    def _clone_header(self, title, label):
        src = self.header
        s = self.prs.slides.add_slide(src.slide_layout)
        for ph in list(s.placeholders):
            ph._element.getparent().remove(ph._element)
        limit = self.H * 0.15
        for sh in src.shapes:
            if sh.top > limit or sh.shape_type == 19:      # header only, no tables
                continue
            el = copy.deepcopy(sh._element)
            s.shapes._spTree.append(el)
            for blip in el.iter(qn("a:blip")):
                rid = blip.get(qn("r:embed"))
                if rid:
                    part = src.part.related_part(rid)
                    blip.set(qn("r:embed"), s.part.relate_to(part, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"))
        for sh in s.shapes:
            if not sh.has_text_frame or not sh.text_frame.text.strip():
                continue
            if sh.is_placeholder:
                self._set_text(sh.text_frame, title)
            elif sh.top < self.H * 0.05 and label is not None:
                self._set_text(sh.text_frame, label)
        return s

    @staticmethod
    def _set_text(tf, text):
        """Replace the text but keep the existing formatting of the first run."""
        ps = tf.paragraphs
        for p in ps[1:]:
            p._p.getparent().remove(p._p)
        runs = ps[0].runs
        if runs:
            runs[0].text = text
            for r in runs[1:]:
                r._r.getparent().remove(r._r)
        else:
            ps[0].add_run().text = text

    def _layout(self, keys):
        for k in keys:
            for l in self.prs.slide_layouts:
                if k in l.name:
                    return l
        return None

    def clear(self):
        ids = self.prs.slides._sldIdLst
        for sid in list(ids):
            self.prs.part.drop_rel(sid.rId)
            ids.remove(sid)

    def remove(self, slide):
        ids = self.prs.slides._sldIdLst
        rid = self._rid(slide)
        for sid in list(ids):
            if sid.rId == rid:
                self.prs.part.drop_rel(sid.rId)
                ids.remove(sid)
                return

    def _rid(self, slide):
        for rel in self.prs.part.rels.values():
            if rel._target is slide.part:
                return rel.rId
        return None

    def move(self, slide, pos):
        ids = self.prs.slides._sldIdLst
        rid = self._rid(slide)
        el = next(s for s in ids if s.rId == rid)
        ids.remove(el)
        ids.insert(pos, el)

    def bytes(self):
        # New slides can get the part name of a removed one; give every slide a unique name first.
        from pptx.opc.packuri import PackURI
        slides = list(self.prs.slides)
        for i, sl in enumerate(slides):
            sl.part.partname = PackURI(f"/ppt/slides/tmp_{i + 1}.xml")
        for i, sl in enumerate(slides):
            sl.part.partname = PackURI(f"/ppt/slides/slide{i + 1}.xml")
        buf = io.BytesIO()
        self.prs.save(buf)
        return buf.getvalue()

    # ── primitives ──
    def pt(self, n):
        return Pt(n * self.sc)

    def slide(self, title=None, sub=None, label=None):
        if self.header is not None:
            s = self._clone_header(title or "", label)
            if sub:
                self.text(s, self.M, int(self.H * 0.155), self.W - 2 * self.M, int(self.H * 0.04), [sub], 12, False, GOLD)
            return s
        s = self.prs.slides.add_slide(self.l_title)
        if title:
            t = s.shapes.title
            if t is None:
                t = s.shapes.add_textbox(Emu(self.M), Emu(int(self.H * 0.05)), Emu(self.W - 2 * self.M), Emu(int(self.H * 0.08)))
            self.write(t.text_frame, [title], 22, True, GREEN)
        if sub:
            self.text(s, self.M, int(self.H * 0.125), self.W - 2 * self.M, int(self.H * 0.04), [sub], 12, False, GOLD)
        return s

    def cover(self, title, sub, date_line):
        s = self.prs.slides.add_slide(self.l_cover)
        phs = [p for p in s.placeholders]
        lines = [title, sub, date_line]
        for p, txt in zip(phs, lines):
            self.write(p.text_frame, [txt], 30 if p is phs[0] else 16, p is phs[0], None)
        if len(phs) < 3:
            y = int(self.H * 0.55)
            for txt in lines[len(phs):]:
                self.text(s, self.M, y, self.W - 2 * self.M, int(self.H * 0.06), [txt], 16, False, WHITE)
                y += int(self.H * 0.07)
        return s

    def frame_only(self, title, line):
        """Keep only the base deck's cover and closing slide; rewrite the cover."""
        slides = list(self.prs.slides)
        keep = {0} | {i for i, sl in enumerate(slides) if "شكر" in _title_of(sl)}
        for i, sl in enumerate(slides):
            if i not in keep:
                self.remove(sl)
        cover = self.prs.slides[0]
        texts = [sh for sh in cover.shapes if sh.has_text_frame and sh.text_frame.text.strip()]
        for sh in texts:
            if sh.is_placeholder or sh is texts[0]:
                self._set_text(sh.text_frame, title)
            elif "·" in sh.text_frame.text:
                self._set_text(sh.text_frame, line)
            else:
                self._set_text(sh.text_frame, "المؤشرات العامة، والدول، والمستثمرون")

    def closing_last(self):
        end = next((sl for sl in self.prs.slides if _is_closing(sl)), None)
        if end is not None:
            self.move(end, len(self.prs.slides) - 1)

    def closing(self, text="شكراً لكم.."):
        s = self.prs.slides.add_slide(self.l_end)
        phs = list(s.placeholders)
        if phs:
            self.write(phs[0].text_frame, [text], 32, True, None)
        return s

    def write(self, tf, lines, size=12, bold=False, color=GREY, align=PP_ALIGN.RIGHT):
        tf.clear()
        tf.word_wrap = True
        for i, line in enumerate(lines):
            b, c, sz = bold, color, size
            if isinstance(line, tuple):
                line, b = line[0], line[1]
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = align
            p._p.get_or_add_pPr().set("rtl", "1")
            r = p.add_run()
            r.text = str(line)
            r.font.size = self.pt(sz)
            r.font.bold = b
            r.font.name = FONT
            if c is not None:
                r.font.color.rgb = c
            rPr = r._r.get_or_add_rPr()
            rPr.append(rPr.makeelement(qn("a:cs"), {"typeface": FONT}))

    def box(self, s, x, y, w, h, fill=None, line=None, shape=MSO_SHAPE.RECTANGLE):
        b = s.shapes.add_shape(shape, Emu(int(x)), Emu(int(y)), Emu(int(w)), Emu(int(h)))
        st = b._element.find(qn("p:style"))
        if st is not None:
            b._element.remove(st)
        if fill is None:
            b.fill.background()
        else:
            b.fill.solid()
            b.fill.fore_color.rgb = fill
        if line is None:
            b.line.fill.background()
        else:
            b.line.color.rgb = line
            b.line.width = Pt(0.75)
        tf = b.text_frame
        tf.margin_left = tf.margin_right = Emu(int(70000 * self.sc))
        tf.margin_top = tf.margin_bottom = Emu(int(40000 * self.sc))
        tf.vertical_anchor = MSO_ANCHOR.TOP
        return b

    def text(self, s, x, y, w, h, lines, size=12, bold=False, color=GREY, align=PP_ALIGN.RIGHT, fill=None, line=None,
             anchor=MSO_ANCHOR.TOP):
        b = self.box(s, x, y, w, h, fill, line)
        b.text_frame.vertical_anchor = anchor
        self.write(b.text_frame, lines, size, bold, color, align)
        return b

    def kpis(self, s, items, y, h=None, fill=LIGHT):
        """A row of tiles, first item rightmost: items = [(value, label)]."""
        n = len(items)
        h = h or int(self.H * 0.14)
        gap = int(self.W * 0.01)
        w = (self.W - 2 * self.M - gap * (n - 1)) / n
        for i, (v, lbl) in enumerate(items):
            x = self.W - self.M - (i + 1) * w - i * gap
            b = self.box(s, x, y, w, h, fill)
            b.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            self.write(b.text_frame, [v, lbl], 12, False, GREY, PP_ALIGN.CENTER)
            r0 = b.text_frame.paragraphs[0].runs[0]
            r0.font.size, r0.font.bold, r0.font.color.rgb = self.pt(24), True, GREEN
        return y + h

    def funnel(self, s, counts, x, y, w, h, total=None, title="رحلة المستثمر"):
        """Horizontal bars, one per journey stage, label at the right."""
        self.text(s, x, y, w, int(h * 0.1), [title], 13, True, GREEN)
        y0 = y + int(h * 0.12)
        rows = len(S.JOURNEY)
        rh = (h - (y0 - y)) / rows
        lw = w * 0.42
        bw = w - lw - int(w * 0.02)
        top = max(total or 0, max(counts) if counts else 0, 1)
        for i, (stage, c) in enumerate(zip(S.JOURNEY, counts)):
            yy = y0 + i * rh
            self.text(s, x + w - lw, yy, lw, rh * 0.9, [f"{i + 1}. {stage}"], 10, False, GREY, anchor=MSO_ANCHOR.MIDDLE)
            full = max(bw * c / top, bw * 0.01)
            self.box(s, x + bw - full, yy + rh * 0.15, full, rh * 0.62, GREEN if i < 6 else GOLD)
            nw = bw * 0.14
            self.text(s, max(x, x + bw - full - nw), yy, nw, rh * 0.9, [str(c)], 11, True, GREEN,
                      PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)

    def table(self, s, headers, rows, x, y, w, widths=None, size=10, max_h=None):
        """A right-to-left table: the first header is the rightmost column."""
        n = len(headers)
        rh = int(self.H * 0.045)
        h = rh * (len(rows) + 1)
        gf = s.shapes.add_table(len(rows) + 1, n, Emu(int(x)), Emu(int(y)), Emu(int(w)), Emu(int(h)))
        tbl = gf.table
        tblPr = tbl._tbl.tblPr
        tblPr.set("rtl", "1")
        style = tblPr.find(qn("a:tableStyleId"))
        widths = widths or [1] * n
        tot = sum(widths)
        for i, wd in enumerate(widths):
            tbl.columns[i].width = Emu(int(w * wd / tot))
        for r in range(len(rows) + 1):
            tbl.rows[r].height = Emu(rh)
            for c in range(n):
                cell = tbl.cell(r, c)
                val = headers[c] if r == 0 else rows[r - 1][c]
                cell.margin_left = cell.margin_right = Emu(int(50000 * self.sc))
                cell.margin_top = cell.margin_bottom = Emu(int(20000 * self.sc))
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                self.write(cell.text_frame, ["" if val is None else str(val)], size, r == 0, WHITE if r == 0 else GREY)
                cell.fill.solid()
                cell.fill.fore_color.rgb = GREEN if r == 0 else (WHITE if r % 2 else LIGHT)
        return y + h

    def bullets(self, s, x, y, w, h, title, items, color=GREEN, size=11, fill=None, line=None):
        lines = [(title, True)] + ["• " + str(i) for i in items] if title else ["• " + str(i) for i in items]
        b = self.text(s, x, y, w, h, lines, size, False, GREY, fill=fill, line=line or color)
        if title:
            b.text_frame.paragraphs[0].runs[0].font.color.rgb = color
            b.text_frame.paragraphs[0].runs[0].font.size = self.pt(size + 2)
        return b

    def chevrons(self, s, current, x, y, w, h):
        """The seven journey stages as chevrons, right to left, the current one highlighted."""
        n = len(S.JOURNEY)
        cw = w / n
        for i, stage in enumerate(S.JOURNEY):
            xx = x + w - (i + 1) * cw
            fill = GREEN if i == current else (LIGHT if i < current else WHITE)
            b = self.box(s, xx, y, cw * 1.02, h, fill, GREEN, MSO_SHAPE.PENTAGON)
            b.rotation = 180
            self.text(s, xx + cw * 0.08, y, cw * 0.84, h, [stage], 9, i == current,
                           WHITE if i == current else GREY, PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def _v(x):
    return S.clean(x) or "—"


def _pct(x):
    return f"{x:.0f}%"


def _country_ar(dfs):
    c = S.get(dfs, S.COUNTRIES)
    return {r["Country"]: S.clean(r["Country (AR)"]) or r["Country"] for _, r in c.iterrows()}


def _investors(dfs, country=None):
    f = E.frame(dfs)
    f = f[f["Group"].isin(E.INVESTOR_GROUPS) & (f["Table"] == S.TARGETS)]
    if country:
        f = f[f["Country"] == country]
    j = E.journey(dfs)
    return f.assign(Stage=f["Key"].map(j).fillna(-1).astype(int))


def _stage_name(i):
    return S.JOURNEY[i] if 0 <= i < len(S.JOURNEY) else "لم يبدأ"


# ── 1. Minister update ───────────────────────────────────────────────────────
def minister_update(dfs, countries=None, investors="active", max_investors=40) -> bytes:
    """investors: 'active' (introduced or linked to an opportunity), 'priority' (A) or 'none'."""
    E.migrate(dfs)
    base = has_base("external")
    d = Deck(base_path("external") if base else None, keep_slides=base)
    if base:
        d.frame_only("تحديث مبادرة تنمية الاستثمارات من الدول المستهدفة", f"تقرير دوري لمعالي الوزير · {today_ar()}")
    car = _country_ar(dfs)
    sm = E.summary(dfs, countries)
    inv_all = _investors(dfs)
    if countries:
        inv_all = inv_all[inv_all["Country"].isin(countries)]
    act = inv_all[inv_all["Stage"] >= 0]
    clist = countries or sorted(act["Country"].unique(), key=lambda c: -int((act["Country"] == c).sum()))
    if not clist:
        clist = list(inv_all["Country"].value_counts().head(8).index)

    if not base:
        d.cover("تحديث مبادرة تنمية الاستثمارات من الدول المستهدفة", "تقرير دوري لمعالي الوزير", today_ar())

    # overview
    s = d.slide("المؤشرات العامة للمبادرة", f"حتى {today_ar()} · الأرقام من نظام المتابعة")
    f = sm["funnel"]
    y = d.kpis(s, [(str(sm["countries"]), "دولة"), (str(sm["investors"]), "مستثمراً مستهدفاً"),
                   (str(sm["opportunities"]), "فرصة معروضة"), (_pct(sm["matchmaking"]), "نسبة الربط بالفرص (Matchmaking)"),
                   (str(sm["meetings"]), "اجتماعاً"), (str(f[4]), "مذكرة حسن نوايا"), (str(f[6]), "فرصة مغلقة")], d.top)
    y += int(d.H * 0.03)
    half = (d.W - 2 * d.M - int(d.W * 0.02)) / 2
    d.funnel(s, f, d.W - d.M - half, y, half, d.bottom - y, sm["investors"])
    x0 = d.M
    d.bullets(s, x0, y, half, (d.bottom - y) * 0.48, "ما يحتاج انتباهاً",
              [f"مستثمرون لديهم تحديات: {sm['challenges']}", f"مهام مفتوحة: {sm['tasks_open']}",
               f"مهام متأخرة: {sm['tasks_late']}", f"مستثمرون أولوية أ: {sm['priority_a']}"], RED)
    rows = []
    for c in clist[:6]:
        cs = E.summary(dfs, [c])
        rows.append([car.get(c, c), cs["investors"], cs["funnel"][0], cs["funnel"][2], _pct(cs["matchmaking"]), cs["funnel"][4]])
    d.table(s, ["الدولة", "المستثمرون", "تم التعريف", "عُرضت عليهم فرص", "الربط", "مذكرات"], rows,
            x0, y + (d.bottom - y) * 0.52, half, [2.2, 1.3, 1.3, 1.6, 1, 1], 9)

    # one slide per country
    for c in clist:
        cs = E.summary(dfs, [c])
        name = car.get(c, c)
        s = d.slide(f"{name}: {cs['investors']} مستثمراً، عُرضت فرص على {cs['funnel'][2]} منهم",
                    f"الربط بالفرص {_pct(cs['matchmaking'])} · اجتماعات {cs['meetings']} · مهام متأخرة {cs['tasks_late']}")
        y = d.kpis(s, [(str(cs["investors"]), "مستثمر"), (str(cs["government"]), "جهة حكومية"),
                       (str(cs["financiers"]), "ممول"), (str(cs["opportunities"]), "فرصة"),
                       (_pct(cs["matchmaking"]), "Matchmaking"), (str(cs["meetings"]), "اجتماع")], d.top, int(d.H * 0.11))
        y += int(d.H * 0.025)
        fw = (d.W - 2 * d.M) * 0.36
        d.funnel(s, cs["funnel"], d.W - d.M - fw, y, fw, d.bottom - y, cs["investors"])
        inv = _investors(dfs, c).sort_values(["Stage", "Priority"], ascending=[False, True]).head(10)
        lk = S.get(dfs, S.LINKS).merge(S.get(dfs, S.OPPS)[["Opportunity ID", "Title"]], on="Opportunity ID", how="left")
        tg = S.get(dfs, S.TARGETS).set_index("Target ID")
        rows = []
        for _, r in inv.iterrows():
            ops = lk[lk["Entity Key"] == r["Key"]]["Title"].dropna().tolist()
            rows.append([r["Name"], r["Sector"], _stage_name(r["Stage"]), "، ".join(ops[:2]) or "—",
                         _v(tg.at[r["Key"], "Next Step"]) if r["Key"] in tg.index else "—"])
        tw = (d.W - 2 * d.M) - fw - int(d.W * 0.02)
        if rows:
            d.table(s, ["المستثمر", "القطاع", "المرحلة", "الفرص", "الخطوة القادمة"], rows, d.M, y, tw,
                    [2.2, 1.5, 1.6, 2, 2.4], 8)

    # one slide per investor
    if investors != "none":
        inv = inv_all if countries else inv_all[inv_all["Country"].isin(clist)]
        inv = inv[inv["Priority"] == "A"] if investors == "priority" else inv[(inv["Stage"] >= 0) |
                                                                              inv["Key"].isin(S.get(dfs, S.LINKS)["Entity Key"])]
        for _, r in inv.sort_values(["Stage"], ascending=False).head(max_investors).iterrows():
            _investor_slide(d, dfs, r, car)
    followup_slides(d, dfs)
    if base:
        d.closing_last()
    else:
        d.closing()
    return d.bytes()


def _investor_slide(d, dfs, r, car):
    _, _, rec = E.record(dfs, r["Key"])
    s = d.slide(f"{r['Name']} · {car.get(r['Country'], r['Country'])}",
                " · ".join(x for x in (r["Type"], r["Sector"], (f"أولوية {r['Priority']}" if S.clean(r["Priority"]) else "")) if x))
    d.chevrons(s, r["Stage"], d.M, d.top, d.W - 2 * d.M, int(d.H * 0.08))
    y = d.top + int(d.H * 0.11)
    lk = E.links(dfs, r["Key"])
    meet = E.meetings(dfs, r["Key"], r["Name"])
    tk = E.tasks(dfs, r["Key"])
    half = (d.W - 2 * d.M - int(d.W * 0.02)) / 2
    xr = d.W - d.M - half
    if not lk.empty:
        rows = [[_v(x["Title"]), _v(x["Value (USD m)"]), _v(x["Stage"]), _v(x["Fit"])] for _, x in lk.iterrows()][:6]
        yy = d.table(s, ["الفرصة", "القيمة (مليون دولار)", "المرحلة", "مناسبة؟"], rows, xr, y, half, [3, 1.4, 2, 1.2], 9)
    else:
        yy = d.text(s, xr, y, half, int(d.H * 0.06), ["لم تُربط فرص بعد"], 11, False, GREY, fill=PALE).top + int(d.H * 0.06)
    facts = [f"الحالة: {_v(rec.get('Status'))}", f"الخطوة القادمة: {_v(rec.get('Next Step'))} ({_v(rec.get('Next Step Date'))})",
             f"الإقامة المميزة: {_v(rec.get('Residency Status'))}", f"جهة الاتصال: {_v(rec.get('Contact Name'))} · {_v(rec.get('Title'))}",
             f"مدير العلاقة: {_v(rec.get('RM'))}"]
    d.bullets(s, xr, yy + int(d.H * 0.02), half, d.bottom - yy - int(d.H * 0.02), "وضع العلاقة", facts)
    left = []
    for _, m in meet.head(3).iterrows():
        left.append(f"{_v(m['Date'])}: {_v(m['Summary'])[:140]}")
    d.bullets(s, d.M, y, half, (d.bottom - y) * 0.45, "آخر الاجتماعات", left or ["لا توجد اجتماعات مسجلة"])
    ch = S.clean(rec.get("Challenges"))
    open_t = tk[tk["Status"] != "مكتملة"]
    items = ([f"⚠️ التحديات: {ch}"] if ch else []) + [f"{'⏰ ' if l else ''}{_v(t)} · {_v(o)} · {_v(dd)}"
                                                      for t, o, dd, l in zip(open_t["Task"], open_t["Owner"], open_t["Due Date"], open_t["Late"])][:5]
    d.bullets(s, d.M, y + (d.bottom - y) * 0.5, half, (d.bottom - y) * 0.5, "التحديات والمهام", items or ["لا توجد"], RED if ch else GREEN)


# ── 2. External deck for a country ───────────────────────────────────────────
def country_data(dfs, country) -> dict:
    """What the system knows about a country, for the deck and for Claude."""
    car = _country_ar(dfs)
    f = E.frame(dfs)
    f = f[f["Country"] == country]
    cs = E.summary(dfs, [country])
    c = S.get(dfs, S.COUNTRIES)
    crow = c[c["Country"] == country]
    info = {k: S.clean(crow.iloc[0][k]) for k in ("Phase", "Importance", "Business Council", "FDI Stock KSA 2025 (SAR m)", "Note")} if len(crow) else {}
    inv = _investors(dfs, country)
    sectors = inv["Sector"].value_counts().head(8).to_dict()
    lk = S.get(dfs, S.LINKS)
    lk = lk[lk["Entity Key"].isin(f["Key"])]
    ops = S.get(dfs, S.OPPS)
    ops = ops[ops["Opportunity ID"].isin(lk["Opportunity ID"])]
    return {"country": country, "country_ar": car.get(country, country), "info": info, "summary": cs,
            "sectors": sectors, "groups": f["Group"].value_counts().to_dict(),
            "government": f[f["Group"] == "gov"]["Name"].head(10).tolist(),
            "councils": f[f["Group"] == "council"]["Name"].head(10).tolist(),
            "priority": inv[inv["Priority"] == "A"]["Name"].head(15).tolist(),
            "opportunities": [{"title": o["Title"], "sector": o["Sector"], "value": o["Value (USD m)"]} for _, o in ops.iterrows()]}


def country_external(dfs, country, ai: dict = None) -> bytes:
    E.migrate(dfs)
    ai = ai or {}
    data = country_data(dfs, country)
    name, cs = data["country_ar"], data["summary"]
    base = has_base("external")
    d = Deck(base_path("external") if base else None, keep_slides=base)
    places = {}
    if base:
        slides = list(d.prs.slides)
        removed = []
        for i, sl in enumerate(slides):
            tt = _title_of(sl)
            for cat, keys in SLIDE_GROUPS.items():
                if any(k in tt for k in keys):
                    places.setdefault(cat, i)
                    removed.append(sl)
                    break
        for cat in list(places):
            places[cat] -= sum(1 for sl in removed if slides.index(sl) < places[cat])
        for sl in removed:
            d.remove(sl)
        places.pop("drop", None)
        old_name, old_council = _base_country(d, dfs)
        old_adj, new_adj = _adjective(old_council), _adjective(data["info"].get("Business Council"))
        pairs = [(old_council, data["info"].get("Business Council") or f"مجلس الأعمال المعني بـ{name}"), (old_name, name)]
        if old_adj and new_adj:
            pairs += [(f"ال{old_adj}ية", f"ال{new_adj}ية"), (f"ال{old_adj}", f"ال{new_adj}"), (f"{old_adj}ية", f"{new_adj}ية")]
        pairs += [("منتدى بوخارست", "الرحلة القادمة"), ("وفد مينسك", "الوفد القادم")]
        _replace_words(d, pairs)
        _cover_line(d, f"{data['info'].get('Business Council') or name} · {MONTHS[date.today().month - 1]} {date.today().year}")
    else:
        d.cover("تنمية الاستثمارات من الدول المستهدفة", name, today_ar())
    _mark_external(d)
    new = []
    inv = _investors(dfs, country)
    pa = int((inv["Priority"] == "A").sum())
    head = ai.get("headline") or f"{name}: {cs['investors']} مستثمراً مستهدفاً، منهم {pa} ذوو أولوية، وعُرضت فرص على {cs['funnel'][2]}"
    s = d.slide(head, label=name, sub=ai.get("context") or f"{name} · {data['info'].get('Phase') or ''} · {data['info'].get('Business Council') or ''}".strip(" ·"))
    new.append(s)
    y = d.kpis(s, [(str(pa), "مستثمراً ذا أولوية"), (str(cs["government"]), "جهة حكومية وداعمة"),
                   (str(cs["councils"]), "مجلساً وغرفة ومضاعفاً"), (str(cs["opportunities"]), "فرصة معروضة"),
                   (_pct(cs["matchmaking"]), "نسبة الربط بالفرص")], d.top)
    y += int(d.H * 0.03)
    half = (d.W - 2 * d.M - int(d.W * 0.02)) / 2
    rows = [[k, v] for k, v in data["sectors"].items()]
    if rows:
        d.table(s, ["القطاع", "عدد المستثمرين"], rows, d.W - d.M - half, y, half, [3, 1.2], 10)
    hl = ai.get("highlights") or [x for x in (
        f"رصيد الاستثمار المباشر في المملكة 2025: {data['info'].get('FDI Stock KSA 2025 (SAR m)')} مليون ريال" if data["info"].get("FDI Stock KSA 2025 (SAR m)") else None,
        f"تصنيف مجلس الأعمال: {data['info'].get('Importance')}" if data["info"].get("Importance") else None,
        f"الجهات الحكومية: {'، '.join(n[:45] for n in data['government'][:3])}" if data["government"] else None,
        f"المجالس والغرف: {'، '.join(n[:45] for n in data['councils'][:3])}" if data["councils"] else None) if x]
    d.bullets(s, d.M, y, half, d.bottom - y, "أبرز المعلومات", hl or ["—"])

    s = d.slide(f"الفرص المعروضة على مستثمري {name} ونضجها", "مراحل رحلة المستثمر من التعريف إلى إغلاق الفرصة", label=name)
    new.append(s)
    fw = (d.W - 2 * d.M) * 0.38
    d.funnel(s, cs["funnel"], d.W - d.M - fw, d.top, fw, d.bottom - d.top, cs["investors"])
    lk = S.get(dfs, S.LINKS)
    ents = E.frame(dfs)
    lk = lk[lk["Entity Key"].isin(ents[ents["Country"] == country]["Key"])]
    ops = S.get(dfs, S.OPPS).set_index("Opportunity ID")
    rows = []
    for oid, g in lk.groupby("Opportunity ID"):
        if oid not in ops.index:
            continue
        o = ops.loc[oid]
        far = max((S.JOURNEY.index(x) for x in g["Stage"] if x in S.JOURNEY), default=-1)
        rows.append([_v(o["Title"]), _v(o["Sector"]), _v(o["Value (USD m)"]), len(g), _stage_name(far)])
    tw = (d.W - 2 * d.M) - fw - int(d.W * 0.02)
    if rows:
        d.table(s, ["الفرصة", "القطاع", "القيمة (مليون دولار)", "المستثمرون", "أبعد مرحلة"], rows[:12], d.M, d.top, tw,
                [3, 1.6, 1.4, 1.1, 2], 9)
    else:
        d.text(s, d.M, d.top, tw, int(d.H * 0.1), ["لم تُعرض فرص على مستثمري هذه الدولة بعد"], 12, False, GREY, fill=PALE)

    s = d.slide(f"الخطوات القادمة والمطلوب من الشركاء في {name}", label=name)
    new.append(s)
    steps = ai.get("next_steps")
    if not steps:
        tk = S.get(dfs, S.TASKS)
        tk = tk[(tk["Country"] == country) & (tk["Status"] != "مكتملة")]
        steps = [f"{_v(t)} / {_v(o)} · {_v(dd)}" for t, o, dd in zip(tk["Task"], tk["Owner"], tk["Due Date"])][:6]
    steps = steps or ["حصر المستثمرين / استكمال قائمة الشركات ذات الأولوية مع المجلس",
                      "حصر الفرص / مواءمة الفرص مع اهتمامات المستثمرين وقطاعاتهم",
                      "ترتيب اللقاءات / مع صناع القرار خلال الرحلة"]
    yy = d.top
    sh = (d.bottom - d.top) * 0.45
    d.bullets(s, d.M, yy, d.W - 2 * d.M, sh, "الخطوات القادمة", steps)
    yy += sh + int(d.H * 0.02)
    cw = (d.W - 2 * d.M - 2 * int(d.W * 0.015)) / 3
    cols = [("مجلس الأعمال", ai.get("asks_council") or ["مشاركة قائمة الشركات المهتمة وبيانات التواصل", "تعيين ضابط اتصال للمتابعة"]),
            ("السفارة", ai.get("asks_embassy") or ["تسهيل الوصول لصناع القرار", "دعم ترتيب اللقاءات خلال الرحلة"]),
            ("الغرف التجارية والجهات الداعمة", ai.get("asks_chambers") or ["نشر الفرص لدى الأعضاء", "تنظيم لقاء مع الشركات المهتمة"])]
    for i, (t, items) in enumerate(cols):
        x = d.W - d.M - (i + 1) * cw - i * int(d.W * 0.015)
        d.bullets(s, x, yy, cw, d.bottom - yy, t, items, GOLD, 10, fill=PALE)

    if base:
        default = places.get("snapshot", min(places.values()) if places else 1)
        pos = {"snapshot": default, "opps": places.get("opps", default + 1), "steps": places.get("steps", default + 2)}
        for n, (sl, cat) in enumerate(sorted(zip(new, ("snapshot", "opps", "steps")), key=lambda x: pos[x[1]])):
            d.move(sl, pos[cat] + n)
    # appendix: priority companies, 16 per slide
    inv = inv.assign(_o=inv["Priority"].map({"A": 0, "B": 1, "C": 2}).fillna(3)).sort_values(["_o", "Sector", "Name"])
    inv = inv[inv["Priority"].isin(["A", "B"])] if (inv["Priority"].isin(["A", "B"])).sum() >= 5 else inv
    tg = S.get(dfs, S.TARGETS).set_index("Target ID")
    rows = [[r["Name"], r["Sector"], _v(r["Priority"]), _stage_name(r["Stage"]),
             _v(tg.at[r["Key"], "Contact Name"]) if r["Key"] in tg.index else "—"] for _, r in inv.iterrows()]
    for p in range(0, min(len(rows), 64), 16):
        s = d.slide(f"الشركات ذات الأولوية في {name} ({len(rows)} شركة)" + (f" · {p // 16 + 1}" if len(rows) > 16 else ""),
                    "من سجل المبادرة · المرحلة حسب رحلة المستثمر", label="مرفق")
        if base:
            end = next((i for i, sl in enumerate(d.prs.slides) if "شكر" in _title_of(sl)), None)
            if end is not None:
                d.move(s, end)
        d.table(s, ["الشركة", "القطاع", "الأولوية", "المرحلة", "جهة الاتصال"], rows[p:p + 16], d.M, d.top, d.W - 2 * d.M,
                [3, 2, 0.9, 1.8, 2], 9)
    if not base:
        d.closing()
    return d.bytes()


def _adjective(council):
    """«مجلس الأعمال السعودي الروماني» → «روماني»."""
    c = S.clean(council) or ""
    parts = c.replace("مجلس الأعمال السعودي", "").strip().split()
    w = parts[0] if parts else ""
    return w[2:] if w.startswith("ال") else w


def _iter_frames(shapes):
    for sh in shapes:
        if sh.shape_type == 6:                       # group
            yield from _iter_frames(sh.shapes)
        if sh.has_text_frame:
            yield sh.text_frame
        if getattr(sh, "has_table", False) and sh.has_table:
            for row in sh.table.rows:
                for cell in row.cells:
                    yield cell.text_frame


def _replace_words(d, pairs):
    """Swap the base deck's country words for this country's, in every slide, keeping formatting."""
    pairs = [(a, b) for a, b in pairs if a and a != b]
    for sl in d.prs.slides:
        for tf in _iter_frames(sl.shapes):
            for p in tf.paragraphs:
                if not any(a in p.text for a, _ in pairs):
                    continue
                runs = p.runs
                done = False
                for r in runs:
                    new = r.text
                    for a, b in pairs:
                        new = new.replace(a, b)
                    if new != r.text:
                        r.text, done = new, True
                if not done or any(a in p.text for a, _ in pairs):
                    text = p.text
                    for a, b in pairs:
                        text = text.replace(a, b)
                    if runs:
                        runs[0].text = text
                        for r in runs[1:]:
                            r._r.getparent().remove(r._r)


def _base_country(d, dfs):
    """The base deck's country, from its cover line («مجلس الأعمال السعودي الروماني · ديسمبر 2026»)."""
    if not len(d.prs.slides):
        return None, None
    line = next((sh.text_frame.text for sh in d.prs.slides[0].shapes
                 if sh.has_text_frame and not sh.is_placeholder and "·" in sh.text_frame.text), "")
    council = line.split("·")[0].strip()
    c = S.get(dfs, S.COUNTRIES)
    hit = c[c["Business Council"].astype(str).str.strip() == council]
    if len(hit):
        return S.clean(hit.iloc[0]["Country (AR)"]), council
    return None, council


def _cover_line(d, text):
    """On a cover made of text boxes, the line with «·» (council · month) names this country's council."""
    if not len(d.prs.slides):
        return
    cands = [sh for sh in d.prs.slides[0].shapes if sh.has_text_frame and not sh.is_placeholder and "·" in sh.text_frame.text]
    if cands:
        d._set_text(cands[-1].text_frame, text)
    else:
        phs = list(d.prs.slides[0].placeholders)
        if len(phs) >= 3:
            d.write(phs[2].text_frame, [text], 16, False, None)


def _mark_external(d):
    """The base deck's footer says «داخلي»; an external deck says «خارجي»."""
    shapes = []
    for m in d.prs.slide_masters:
        shapes += list(m.shapes)
        for l in m.slide_layouts:
            shapes += list(l.shapes)
    for sh in shapes:
        if not sh.has_text_frame:
            continue
        for p in sh.text_frame.paragraphs:
            for r in p.runs:
                if "داخلي" in r.text and ("·" in p.text or "|" in p.text):
                    r.text = r.text.replace("داخلي", "خارجي")


# ── 3. Internal deck with the latest status ──────────────────────────────────
def internal_update(dfs) -> bytes:
    E.migrate(dfs)
    if not has_base("internal"):
        raise FileNotFoundError("internal")
    d = Deck(base_path("internal"), keep_slides=True)
    end = next((i for i, sl in enumerate(d.prs.slides) if _is_closing(sl)), len(d.prs.slides))
    car = _country_ar(dfs)
    sm = E.summary(dfs)
    new = []
    s = d.slide("آخر المستجدات: العلاقات مع الدول المستهدفة", f"تحديث آلي من نظام المتابعة · {today_ar()}", label="آخر المستجدات")
    new.append(s)
    f = sm["funnel"]
    y = d.kpis(s, [(str(sm["countries"]), "دولة"), (str(sm["investors"]), "مستثمر"), (str(sm["opportunities"]), "فرصة معروضة"),
                   (_pct(sm["matchmaking"]), "Matchmaking"), (str(sm["meetings"]), "اجتماع"), (str(sm["tasks_late"]), "مهمة متأخرة")], d.top)
    y += int(d.H * 0.03)
    half = (d.W - 2 * d.M - int(d.W * 0.02)) / 2
    d.funnel(s, f, d.W - d.M - half, y, half, d.bottom - y, sm["investors"])
    inv = _investors(dfs)
    act = inv[inv["Stage"] >= 0]["Country"].value_counts().head(10)
    rows = []
    for c in act.index:
        cs = E.summary(dfs, [c])
        rows.append([car.get(c, c), cs["investors"], cs["funnel"][0], cs["funnel"][2], cs["meetings"], cs["tasks_late"]])
    if rows:
        d.table(s, ["الدولة", "المستثمرون", "تم التعريف", "عُرضت فرص", "اجتماعات", "متأخرة"], rows, d.M, y, half,
                [2, 1.2, 1.2, 1.3, 1.1, 1], 9)
    en = S.get(dfs, S.ENGAGEMENTS).sort_values("Date", ascending=False).head(12)
    s = d.slide("أحدث الاجتماعات والمهام", "من الوقائع المعتمدة في النظام", label="آخر المستجدات")
    new.append(s)
    rows = [[_v(m["Date"]), car.get(m["Country"], _v(m["Country"])), _v(m["Counterpart"]), _v(m["Type"]), _v(m["Summary"])[:90]]
            for _, m in en.iterrows()]
    if rows:
        d.table(s, ["التاريخ", "الدولة", "الجهة", "النوع", "الخلاصة"], rows, d.M, d.top, d.W - 2 * d.M, [1.1, 1.2, 2.2, 1.2, 4.5], 9)
    new += followup_slides(d, dfs)
    for n, sl in enumerate(new):
        d.move(sl, end + n)
    return d.bytes()


# ── weekly follow-up and travel readiness ────────────────────────────────────
def _short(v, n=70):
    t = _v(v)
    return t if len(t) <= n else t[:n - 1] + "…"


def _share(x):
    return f"{float(x):.0%}"


def _day(v):
    from modules.initiative.followup import _d
    d_ = _d(v)
    return f"{d_:%d/%m/%Y}" if d_ else "—"


def followup_slides(d, dfs, label="المتابعة الأسبوعية", rows_per_slide=12) -> list:
    """Slides from the weekly follow-up and the readiness statements. Nothing is added when both are empty."""
    from modules.initiative import followup as F
    made = []
    ms = S.get(dfs, S.MILESTONES)
    full = d.W - 2 * d.M
    if not ms.empty:
        sm = F.summary(ms)
        s = d.slide("متابعة أداء المبادرة", f"{F.week_label()} · تحديث آلي من نظام المتابعة", label=label)
        made.append(s)
        y = d.kpis(s, [(str(sm["total"]), "مستهدف"), (str(sm["done"]), "مكتمل"), (str(sm["running"]), "قيد التنفيذ"),
                       (str(sm["waiting"]), "بانتظار"), (str(sm["blocked"]), "متعثر"), (str(sm["late"]), "متأخر عن موعده")], d.top)
        y += int(d.H * 0.03)
        rows = [[r["المسار"] if "المسار" in r else r["Track"], r["الإجمالي"], r["مكتمل"], r["قيد التنفيذ"], r["بانتظار"], r["متعثر"],
                 r["لم يبدأ"], _share(r["نسبة الإنجاز"])] for _, r in F.by_group(ms, "Track").iterrows()]
        y = d.table(s, ["المسار", "الإجمالي", "مكتمل", "قيد التنفيذ", "بانتظار", "متعثر", "لم يبدأ", "الإنجاز"], rows, d.M, y, full,
                    [3.4, 1, 1, 1.2, 1, 1, 1, 1], 10)
        wl = F.waiting_list(ms)
        if len(wl):
            y += int(d.H * 0.03)
            d.text(s, d.M, y, full, int(d.H * 0.04), ["قرارات وجهات بانتظارها"], 13, True, GREEN)
            y += int(d.H * 0.05)
            room = max(1, int((d.bottom - y) / (d.H * 0.045)) - 1)
            d.table(s, ["المستهدف", "المالك", "بانتظار", "التاريخ المستهدف"],
                    [[_short(r["Milestone"], 60), _v(r["Owner"]), _short(r["Waiting On"], 45), _day(r["Due Date"])] for _, r in wl.head(room).iterrows()],
                    d.M, y, full, [4, 2, 3, 1.4], 9)
        order = {t: i for i, t in enumerate(F.TRACKS)}
        ms2 = ms.assign(_o=ms["Track"].map(lambda t: order.get(t, 9))).sort_values("_o", kind="stable")
        for k in range(0, len(ms2), rows_per_slide):
            part = ms2.iloc[k:k + rows_per_slide]
            s = d.slide("حالة المستهدفات" + (f" ({k // rows_per_slide + 1})" if len(ms2) > rows_per_slide else ""),
                        "الحالة والخطوة القادمة لكل مستهدف", label=label)
            made.append(s)
            d.table(s, ["المستهدف", "المالك", "الحالة", "الخطوة القادمة", "الموعد"],
                    [[_short(r["Milestone"], 55), _v(r["Owner"]), _v(r["Status"]), _short(r["Next Step"], 75), _day(r["Due Date"])]
                     for _, r in part.iterrows()], d.M, d.top, full, [3.6, 1.8, 1.5, 4.6, 1.3], 9)
    summary = F.readiness_summary(dfs)
    if not summary.empty:
        s = d.slide("جاهزية السفر", f"بيان الجاهزية لكل دولة · {today_ar()}", label=label)
        made.append(s)
        y = d.table(s, list(summary.columns), [[r["الدولة"], _day(r["تاريخ السفر"]), _v(r["الأيام المتبقية"]), _share(r["الجاهزية"]), r["الحكم"],
                                                r["بنود متأخرة"], r["بنود غير مكتملة"]] for _, r in summary.iterrows()],
                    d.M, d.top, full, [2, 1.4, 1.3, 1.2, 1.5, 1.3, 1.5], 10)
        late = []
        for c in summary["الدولة"]:
            fr = F.readiness(dfs, c)
            fr = fr[~fr["Status"].isin([F.YES, F.NA]) & fr["Due"].notna()].sort_values("Due")
            late += [[c, _short(r["Item"], 60), _v(r["Owner"]), _day(r["Due"]), r["Deadline"]] for _, r in fr.iterrows()]
        if late:
            y += int(d.H * 0.03)
            d.text(s, d.M, y, full, int(d.H * 0.04), ["أقرب البنود استحقاقاً"], 13, True, GREEN)
            y += int(d.H * 0.05)
            room = max(1, int((d.bottom - y) / (d.H * 0.045)) - 1)
            late.sort(key=lambda r: r[3][6:] + r[3][3:5] + r[3][:2])
            d.table(s, ["الدولة", "البند", "المسؤول", "تاريخ الجاهزية المطلوب", "وضع الموعد"], late[:room], d.M, y, full,
                    [1.4, 4.4, 1.8, 1.6, 1.4], 9)
    return made


def minister_followup(dfs) -> bytes:
    """The saved Minister deck as it is, with the follow-up and readiness slides placed before its closing slide."""
    if not has_base("minister"):
        raise FileNotFoundError("minister")
    d = Deck(base_path("minister"), keep_slides=True)
    end = next((i for i, sl in enumerate(d.prs.slides) if _is_closing(sl)), len(d.prs.slides))
    for n, sl in enumerate(followup_slides(d, dfs)):
        d.move(sl, end + n)
    return d.bytes()
