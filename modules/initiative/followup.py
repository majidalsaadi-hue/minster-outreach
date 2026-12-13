# Weekly follow-up of the initiative and the travel-readiness statement (بيان جاهزية السفر).
#
#   • Milestones (المستهدفات): one row per target of the initiative, on three tracks, updated weekly.
#   • KPIs (المؤشرات الرقمية): cumulative numbers per week, with targets.
#   • Weekly log (السجل الأسبوعي): a snapshot of the milestones, kept week by week.
#   • Travel readiness: one statement per country. Each item is due a number of days before the travel
#     date, and an item linked to a milestone takes its status from it (complete = yes).
#
# The data comes from the follow-up workbook uploaded in the sidebar, or is typed in the app. Nothing
# here ships with the repository: the tables live in dfs like every other initiative table.

import io
import re
from datetime import date, timedelta

import pandas as pd

from modules.initiative import store as S

START = date(2026, 12, 1)            # week 1 of the initiative starts here

TRACKS = ["التأسيس والانطلاق", "الرحلة الأولى (المرحلة الأولى)", "الرحلات القادمة (التواصل المستمر)"]
DONE = "مكتمل"
STATUSES = [DONE, "قيد التنفيذ", "بانتظار اعتماد", "بانتظار جهة أخرى", "متعثر", "لم يبدأ"]
WAITING = ("بانتظار اعتماد", "بانتظار جهة أخرى")
YES, NO, NA = "نعم", "لا", "لا ينطبق"
ANSWERS = [YES, NO, NA]
READY_AT, NEAR_AT = 0.9, 0.7

FOLLOWUP_SHEET, KPI_SHEET, LOG_SHEET, READY_SHEET = "المستهدفات", "المؤشرات الرقمية", "السجل الأسبوعي", "جاهزية السفر"
READY_TITLE = "بيان جاهزية السفر"
_LINK_NOTE = re.compile(r"([A-Z][A-Z0-9]{1,3}-\d{1,3})")

# The readiness template: (section, [(item, days before travel, linked milestone)]).
TEMPLATE = [
    ("أ. النطاق والاعتماد", [
        ("هل تم استهداف الدولة؟", 6, None),
        ("هل اعتمد معالي الوزير المنهجية والمراحل؟", 6, "INI-01"),
        ("هل تم تحديد تاريخ السفر؟", 6, None),
        ("هل حُسم شكل الرحلة (مشتركة مع معالي الوزير أو بالإنابة)؟", 6, None),
        ("هل صدرت الموافقة على السفر (الانتداب)؟", 5, None)]),
    ("ب. التواصل مع أصحاب المصلحة", [
        ("الغرف التجارية (اتحاد الغرف السعودية)", 7, "INI-04"),
        ("مجلس الأعمال: الجانب السعودي", 7, None),
        ("مجلس الأعمال: الجانب النظير", 7, None),
        ("وكالة جذب الاستثمار في الدولة", 7, None),
        ("سفارة المملكة في الدولة", 7, None),
        ("سفارة الدولة في المملكة", 7, None),
        ("هل سُمّي ضابط اتصال من الجانب النظير؟", 6, None)]),
    ("ج. المستهدفون والفرص", [
        ("هل تم تحديد القطاعات المستهدفة؟", 7, None),
        ("هل تم تحديد الشركات من قاعدة البيانات؟", 7, None),
        ("هل تم استلام أسماء من النظير؟", 6, None),
        ("هل تم فحص الامتثال للمستهدفين؟", 4, None),
        ("هل تم استلام فرص من الجهات المالكة؟", 3, "INI-06"),
        ("هل وُئمت فرصة محددة مع كل مستثمر (بطاقة فرصة)؟", 2, None),
        ("هل تم التنسيق مع الصناديق والممولين؟", 3, "INI-08")]),
    ("د. الفريق والدعوات", [
        ("هل تم تحديد فريق عمل الوزارة (ضباط الاتصال الداخليون)؟", 6, "INI-03"),
        ("هل تم التواصل الأولي مع الشركات؟", 4, None),
        ("هل تم دعوة شركات سعودية؟", 3, None),
        ("هل تم دعوة أصحاب المصلحة الداخليين؟", 4, None),
        ("هل تم دعوة أصحاب المصلحة الخارجيين؟", 4, None)]),
    ("هـ. الأجندة والمواد", [
        ("هل تم إعداد الأجندة والجدول؟", 3, None),
        ("هل تم تأكيد اللقاءات مع أعلى مسؤول في كل جهة؟", 2, None),
        ("هل تم تجهيز العروض؟", 3, "INI-07"),
        ("هل اكتمل الملف التحضيري للدولة؟", 5, None),
        ("هل أُعدّ ملف تحضيري لكل اجتماع؟", 2, None),
        ("هل حُدد الطلب الاستثماري لكل اجتماع؟", 2, None)]),
    ("و. اللوجستيات", [
        ("التأشيرات", 7, None),
        ("حجز الطيران", 5, None),
        ("حجز السكن والتنقلات", 5, None),
        ("الترجمة والمراسم (مترجم، هدايا، بطاقات)", 3, None)]),
    ("ز. الجاهزية لما بعد الرحلة", [
        ("هل سُمّي مسؤول توثيق الوقائع في كل اجتماع؟", 1, None),
        ("هل حُدد موعد تقرير النتائج لمعالي الوزير؟", 1, None)]),
]


# ── small helpers ────────────────────────────────────────────────────────────
def _d(v):
    """A date from a cell value, or None."""
    if v is None or (isinstance(v, float) and pd.isna(v)) or str(v).strip() in ("", "NaT", "nan", "None"):
        return None
    t = pd.to_datetime(v, errors="coerce", dayfirst=not re.match(r"\d{4}-", str(v)))
    return None if pd.isna(t) else t.date()


def _iso(v):
    d = _d(v)
    return d.isoformat() if d else None


def _txt(v):
    return S.clean(v) or ""


def week_no(day: date = None) -> int:
    return (((day or date.today()) - START).days // 7) + 1


def week_start(n: int) -> date:
    return START + timedelta(days=7 * (n - 1))


def week_label(n: int = None) -> str:
    n = n or week_no()
    a, b = week_start(n), week_start(n) + timedelta(days=6)
    return f"الأسبوع {n} · {a:%d/%m} – {b:%d/%m/%Y}"


def week_of(label) -> int:
    """The week number a log label carries, however the rest of the label is written."""
    m = re.search(r"\d+", _txt(label))
    return int(m.group()) if m else 0


# ── milestones ───────────────────────────────────────────────────────────────
def summary(ms: pd.DataFrame, today: date = None) -> dict:
    today = today or date.today()
    st_ = ms["Status"].fillna("").astype(str) if len(ms) else pd.Series(dtype=str)
    total = int(len(ms))
    done = int((st_ == DONE).sum())
    due = ms["Due Date"].map(_d) if total else pd.Series(dtype=object)
    late = int(sum(1 for d_, s_ in zip(due, st_) if d_ and d_ < today and s_ != DONE))
    return {"total": total, "done": done, "running": int((st_ == "قيد التنفيذ").sum()),
            "waiting": int(st_.isin(WAITING).sum()), "blocked": int((st_ == "متعثر").sum()),
            "not_started": int((st_ == "لم يبدأ").sum()), "late": late, "pct": (done / total) if total else 0.0}


def by_group(ms: pd.DataFrame, col: str) -> pd.DataFrame:
    rows = []
    for g, part in ms.groupby(ms[col].fillna("—").astype(str), sort=False):
        s = summary(part)
        rows.append({col: g, "الإجمالي": s["total"], "مكتمل": s["done"], "قيد التنفيذ": s["running"],
                     "بانتظار": s["waiting"], "متعثر": s["blocked"], "لم يبدأ": s["not_started"],
                     "نسبة الإنجاز": s["pct"]})
    return pd.DataFrame(rows)


def waiting_list(ms: pd.DataFrame) -> pd.DataFrame:
    w = ms[ms["Status"].isin(WAITING)]
    return w[["Milestone", "Owner", "Waiting On", "Status", "Due Date"]]


def snapshot_week(dfs: dict, today: date = None) -> int:
    """Copy the current state of every milestone into the weekly log for this week (replaces this week's rows)."""
    today = today or date.today()
    ms, log = S.get(dfs, S.MILESTONES), S.get(dfs, S.WEEKLOG)
    label = week_label(week_no(today))
    log = log[log["Week"].map(week_of) != week_no(today)]
    rows = [{"Week": label, "Date": today.isoformat(), "Milestone ID": r["Milestone ID"], "Milestone": r["Milestone"],
             "Status": r["Status"], "Update": r["Current"], "Next Step": r["Next Step"]} for _, r in ms.iterrows()]
    S.put(dfs, S.WEEKLOG, pd.concat([log, pd.DataFrame(rows, columns=S.COLUMNS[S.WEEKLOG])], ignore_index=True))
    return len(rows)


# ── KPIs ─────────────────────────────────────────────────────────────────────
def kpi_table(dfs: dict) -> pd.DataFrame:
    """One row per KPI: target, last value, change against the week before, share of the target."""
    k, v = S.get(dfs, S.KPIS), S.get(dfs, S.KPI_VALUES)
    v = v.assign(_w=v["Week Start"].map(_d), _n=pd.to_numeric(v["Value"], errors="coerce")).dropna(subset=["_w", "_n"])
    rows = []
    for _, r in k.iterrows():
        vals = v[v["KPI"] == r["KPI"]].sort_values("_w")
        last = vals["_n"].iloc[-1] if len(vals) else None
        prev = vals["_n"].iloc[-2] if len(vals) > 1 else None
        tgt = pd.to_numeric(pd.Series([r["Target"]]), errors="coerce").iloc[0]
        rows.append({"KPI": r["KPI"], "Track": r["Track"], "Target": None if pd.isna(tgt) else tgt, "Last": last,
                     "Change": (last - prev) if last is not None and prev is not None else None,
                     "Achieved": (last / tgt) if last is not None and not pd.isna(tgt) and tgt else None})
    return pd.DataFrame(rows, columns=["KPI", "Track", "Target", "Last", "Change", "Achieved"])


def set_kpi(dfs: dict, kpi: str, value, week: int = None) -> None:
    v = S.get(dfs, S.KPI_VALUES)
    ws = week_start(week or week_no()).isoformat()
    v = v[~((v["KPI"] == kpi) & (v["Week Start"].map(_iso) == ws))]
    if value is not None and not (isinstance(value, float) and pd.isna(value)):
        v = pd.concat([v, pd.DataFrame([{"KPI": kpi, "Week Start": ws, "Value": value}])], ignore_index=True)
    S.put(dfs, S.KPI_VALUES, v)


# ── travel readiness ─────────────────────────────────────────────────────────
def template_rows(country: str) -> list:
    rows, n = [], 0
    for section, items in TEMPLATE:
        for item, lead, link in items:
            n += 1
            rows.append({"Country": country, "No": n, "Section": section, "Item": item, "Status": None, "Detail": None,
                         "Owner": None, "Lead Days": lead, "Linked Milestone": link, "Notes": None})
    return rows


def add_country(dfs: dict, country: str, travel_date=None) -> bool:
    """Start a readiness statement for a country from the template. False if it already has one."""
    trips, rd = S.get(dfs, S.READY_TRIPS), S.get(dfs, S.READINESS)
    if (trips["Country"].astype(str) == country).any():
        return False
    trips = pd.concat([trips, pd.DataFrame([{"Country": country, "Travel Date": _iso(travel_date), "Notes": None}])], ignore_index=True)
    rd = pd.concat([rd, pd.DataFrame(template_rows(country), columns=S.COLUMNS[S.READINESS])], ignore_index=True)
    S.put(dfs, S.READY_TRIPS, trips)
    S.put(dfs, S.READINESS, rd)
    return True


def travel_date(dfs: dict, country: str):
    t = S.get(dfs, S.READY_TRIPS)
    hit = t[t["Country"].astype(str) == country]
    return _d(hit["Travel Date"].iloc[0]) if len(hit) else None


def readiness(dfs: dict, country: str, today: date = None) -> pd.DataFrame:
    """The statement of a country with the effective status, the due date and the deadline state of each item."""
    today = today or date.today()
    rd = S.get(dfs, S.READINESS)
    rd = rd[rd["Country"].astype(str) == country].copy()
    rd["No"] = pd.to_numeric(rd["No"], errors="coerce")
    rd = rd.sort_values("No").reset_index(drop=True)
    ms = S.get(dfs, S.MILESTONES)
    state = dict(zip(ms["Milestone ID"].astype(str), ms["Status"].astype(str)))
    travel = travel_date(dfs, country)
    eff, due, when, auto = [], [], [], []
    for _, r in rd.iterrows():
        link = _txt(r["Linked Milestone"])
        linked = bool(link) and link in state
        status = (YES if state[link] == DONE else NO) if linked else _txt(r["Status"])
        lead = pd.to_numeric(pd.Series([r["Lead Days"]]), errors="coerce").iloc[0]
        d_ = (travel - timedelta(days=int(lead))) if travel and not pd.isna(lead) else None
        if status == YES:
            w = "مكتمل"
        elif status == NA:
            w = "—"
        elif d_ is None:
            w = ""
        elif today > d_:
            w = f"متأخر {(today - d_).days} يوم"
        elif today == d_:
            w = "مستحق اليوم"
        else:
            w = f"باقي {(d_ - today).days} يوم"
        eff.append(status or None); due.append(d_); when.append(w); auto.append(linked)
    rd["Status"], rd["Due"], rd["Deadline"], rd["Auto"] = eff, due, when, auto
    return rd


def score(frame: pd.DataFrame) -> dict:
    st_ = frame["Status"].fillna("").astype(str)
    total, yes, na = len(frame), int((st_ == YES).sum()), int((st_ == NA).sum())
    pct = yes / (total - na) if total - na else 0.0
    verdict = "جاهز للسفر" if pct >= READY_AT else ("شبه جاهز" if pct >= NEAR_AT else "غير جاهز")
    return {"pct": pct, "verdict": verdict, "late": int(frame["Deadline"].astype(str).str.startswith("متأخر").sum()),
            "open": total - yes - na, "unset": int((st_ == "").sum()), "total": total}


def by_section(frame: pd.DataFrame) -> pd.DataFrame:
    rows = []
    for sec, part in frame.groupby("Section", sort=False):
        s = score(part)
        rows.append({"القسم": sec, "الجاهزية": s["pct"], "غير مكتملة": s["open"], "متأخرة": s["late"]})
    return pd.DataFrame(rows)


def readiness_summary(dfs: dict, today: date = None) -> pd.DataFrame:
    today = today or date.today()
    rows = []
    for c in S.get(dfs, S.READY_TRIPS)["Country"].dropna().astype(str):
        s, t = score(readiness(dfs, c, today)), travel_date(dfs, c)
        rows.append({"الدولة": c, "تاريخ السفر": t, "الأيام المتبقية": max(0, (t - today).days) if t else None,
                     "الجاهزية": s["pct"], "الحكم": s["verdict"], "بنود متأخرة": s["late"], "بنود غير مكتملة": s["open"]})
    return pd.DataFrame(rows, columns=["الدولة", "تاريخ السفر", "الأيام المتبقية", "الجاهزية", "الحكم", "بنود متأخرة", "بنود غير مكتملة"])


# ── loading the follow-up workbook ───────────────────────────────────────────
def detect(sheet_names) -> list:
    names = set(sheet_names)
    kinds = []
    if FOLLOWUP_SHEET in names:
        kinds.append("followup")
    if READY_SHEET in names or ("الملخص" in names and "نموذج دولة جديدة" in names):
        kinds.append("readiness")
    return kinds


def _grid(xl, sheet) -> pd.DataFrame:
    return xl.parse(sheet, header=None, dtype=object)


def _header_row(g: pd.DataFrame, first_cell: str) -> int:
    for i in range(min(len(g), 30)):
        if _txt(g.iat[i, 0]) == first_cell:
            return i
    return -1


def _load_milestones(dfs, xl) -> int:
    g = _grid(xl, FOLLOWUP_SHEET)
    h = _header_row(g, "المعرف")
    if h < 0:
        return 0
    names = {"المعرف": "Milestone ID", "المسار": "Track", "المستهدف": "Milestone", "خطوة الرحلة": "Journey Step",
             "المالك": "Owner", "الدور": "Role", "الحالة": "Status", "الوضع الحالي": "Current",
             "الخطوة القادمة": "Next Step", "بانتظار (جهة / قرار)": "Waiting On", "التاريخ المستهدف": "Due Date",
             "آخر تحديث": "Last Updated", "ملاحظات": "Notes"}
    cols = {j: names[_txt(g.iat[h, j])] for j in range(g.shape[1]) if _txt(g.iat[h, j]) in names}
    rows = []
    for i in range(h + 1, len(g)):
        if not _txt(g.iat[i, 0]):
            continue
        row = {c: (_iso(g.iat[i, j]) if c in ("Due Date", "Last Updated") else S.clean(g.iat[i, j])) for j, c in cols.items()}
        rows.append(row)
    if not rows:
        return 0
    new = pd.DataFrame(rows, columns=S.COLUMNS[S.MILESTONES])
    old = S.get(dfs, S.MILESTONES)
    old = old[~old["Milestone ID"].astype(str).isin(set(new["Milestone ID"].astype(str)))]   # the file is the update
    S.put(dfs, S.MILESTONES, pd.concat([new, old], ignore_index=True))
    return len(rows)


def _week_of_label(text):
    """'أ3 · 15/12' → the week number."""
    m = re.match(r"\s*أ\s*(\d+)", _txt(text))
    return int(m.group(1)) if m else None


def _load_kpis(dfs, xl) -> int:
    if KPI_SHEET not in xl.sheet_names:
        return 0
    g = _grid(xl, KPI_SHEET)
    h = _header_row(g, "المؤشر")
    if h < 0:
        return 0
    weeks = {j: _week_of_label(g.iat[h, j]) for j in range(3, g.shape[1])}
    kp, n = [], 0
    for i in range(h + 1, len(g)):
        name = _txt(g.iat[i, 0])
        if not name or pd.isna(pd.to_numeric(pd.Series([g.iat[i, 2]]), errors="coerce").iloc[0]) and not _txt(g.iat[i, 1]):
            continue
        kp.append({"KPI": name, "Track": S.clean(g.iat[i, 1]), "Target": S.clean(g.iat[i, 2])})
        for j, w in weeks.items():
            val = pd.to_numeric(pd.Series([g.iat[i, j]]), errors="coerce").iloc[0]
            if w and not pd.isna(val):
                set_kpi(dfs, name, float(val), w)
                n += 1
    old = S.get(dfs, S.KPIS)
    new = pd.DataFrame(kp, columns=S.COLUMNS[S.KPIS])
    old = old[~old["KPI"].astype(str).isin(set(new["KPI"].astype(str)))]
    S.put(dfs, S.KPIS, pd.concat([new, old], ignore_index=True))
    return len(kp)


def _load_log(dfs, xl) -> int:
    if LOG_SHEET not in xl.sheet_names:
        return 0
    g = _grid(xl, LOG_SHEET)
    h = _header_row(g, "الأسبوع")
    if h < 0:
        return 0
    rows = []
    for i in range(h + 1, len(g)):
        if not _txt(g.iat[i, 0]) or not _txt(g.iat[i, 2]):
            continue
        rows.append({"Week": _txt(g.iat[i, 0]), "Date": _iso(g.iat[i, 1]), "Milestone ID": _txt(g.iat[i, 2]),
                     "Milestone": S.clean(g.iat[i, 3]), "Status": S.clean(g.iat[i, 4]), "Update": S.clean(g.iat[i, 5]),
                     "Next Step": S.clean(g.iat[i, 6])})
    log = pd.concat([S.get(dfs, S.WEEKLOG), pd.DataFrame(rows, columns=S.COLUMNS[S.WEEKLOG])], ignore_index=True)
    log = log.assign(_w=log["Week"].map(week_of)).drop_duplicates(subset=["_w", "Milestone ID"], keep="last").drop(columns="_w")
    S.put(dfs, S.WEEKLOG, log)
    return len(rows)


def _load_readiness(dfs, xl) -> int:
    """Every sheet titled «بيان جاهزية السفر» that names a country is one statement; it replaces the country's rows."""
    n = 0
    for sheet in xl.sheet_names:
        g = _grid(xl, sheet)
        if g.shape[0] < 10 or g.shape[1] < 9 or not _txt(g.iat[0, 0]).startswith(READY_TITLE):
            continue
        country = _txt(g.iat[3, 2])
        if not country:
            continue                                   # the blank template sheet
        h = _header_row(g, "#")
        if h < 0:
            continue
        rows, section = [], None
        for i in range(h + 1, len(g)):
            a, item = g.iat[i, 0], _txt(g.iat[i, 1])
            no = pd.to_numeric(pd.Series([a]), errors="coerce").iloc[0]
            if pd.isna(no):
                if _txt(a) and not item and len(rows) < 200 and not _txt(a).startswith("تاريخ الجاهزية"):
                    section = _txt(a)
                continue
            note = _txt(g.iat[i, 8])
            link = _LINK_NOTE.search(note) if "آلي" in note else None
            status = _txt(g.iat[i, 2])
            rows.append({"Country": country, "No": int(no), "Section": section, "Item": item,
                         "Status": status if status in ANSWERS else None, "Detail": S.clean(g.iat[i, 3]),
                         "Owner": S.clean(g.iat[i, 4]), "Lead Days": S.clean(g.iat[i, 5]),
                         "Linked Milestone": link.group(1) if link else None, "Notes": None if link else (note or None)})
        if not rows:
            continue
        rd, trips = S.get(dfs, S.READINESS), S.get(dfs, S.READY_TRIPS)
        rd = pd.concat([rd[rd["Country"].astype(str) != country], pd.DataFrame(rows, columns=S.COLUMNS[S.READINESS])], ignore_index=True)
        trips = pd.concat([trips[trips["Country"].astype(str) != country],
                           pd.DataFrame([{"Country": country, "Travel Date": _iso(g.iat[4, 2]), "Notes": None}])], ignore_index=True)
        S.put(dfs, S.READINESS, rd)
        S.put(dfs, S.READY_TRIPS, trips)
        n += 1
    return n


def ingest(dfs: dict, raw_bytes: bytes) -> dict:
    xl = pd.ExcelFile(io.BytesIO(raw_bytes))
    kinds, rep = detect(xl.sheet_names), {}
    if "followup" in kinds:
        rep["milestones"] = _load_milestones(dfs, xl)
        rep["kpis"] = _load_kpis(dfs, xl)
        rep["log_rows"] = _load_log(dfs, xl)
    if "readiness" in kinds or "followup" in kinds:
        rep["readiness_countries"] = _load_readiness(dfs, xl)
    return rep


# ── export (the same layout the loader reads) ────────────────────────────────
def workbook_bytes(dfs: dict, today: date = None) -> bytes:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    today = today or date.today()
    green, font = "145C42", "Segoe UI"
    side = Side(style="thin", color="BFBFBF")
    box = Border(left=side, right=side, top=side, bottom=side)
    al = lambda h="right": Alignment(horizontal=h, vertical="center", wrap_text=True, readingOrder=2)
    paint = {YES: "C6EFCE", DONE: "C6EFCE", NO: "FFC7CE", "متعثر": "FFC7CE", "بانتظار اعتماد": "FFEB9C",
             "بانتظار جهة أخرى": "FCE4D6", "قيد التنفيذ": "DDEBF7", NA: "EDEDED", "لم يبدأ": "EDEDED"}

    def sheet(wb, name, title, sub):
        ws = wb.create_sheet(name)
        ws.sheet_view.rightToLeft = True
        ws.sheet_view.showGridLines = False
        ws["A1"], ws["A2"] = title, sub
        ws["A1"].font = Font(name=font, bold=True, size=14, color=green)
        ws["A2"].font = Font(name=font, size=9, color="666666")
        return ws

    def head(ws, row, labels, widths):
        for j, (lab, w) in enumerate(zip(labels, widths), 1):
            c = ws.cell(row, j, lab)
            c.font, c.fill, c.alignment, c.border = Font(name=font, bold=True, color="FFFFFF"), PatternFill("solid", start_color=green), al("center"), box
            ws.column_dimensions[c.column_letter].width = w

    def put(ws, row, values, center=(), status_col=None):
        for j, v in enumerate(values, 1):
            c = ws.cell(row, j, v)
            c.font, c.alignment, c.border = Font(name=font), al("center" if j in center else "right"), box
            if isinstance(v, date):
                c.number_format = "dd/mm/yyyy"
            if j == status_col and v in paint:
                c.fill = PatternFill("solid", start_color=paint[v])
                c.font = Font(name=font, bold=True)

    wb = Workbook()
    wb.remove(wb.active)
    ms = S.get(dfs, S.MILESTONES)
    ws = sheet(wb, FOLLOWUP_SHEET, "سجل المستهدفات · متابعة أداء المبادرة", f"{week_label(week_no(today))} · صادر من النظام {today:%d/%m/%Y}")
    head(ws, 4, ["المعرف", "المسار", "المستهدف", "خطوة الرحلة", "المالك", "الدور", "الحالة", "الوضع الحالي", "الخطوة القادمة",
                 "بانتظار (جهة / قرار)", "التاريخ المستهدف", "آخر تحديث", "ملاحظات"], [9, 22, 30, 24, 17, 22, 15, 44, 40, 26, 13, 12, 22])
    for i, (_, r) in enumerate(ms.iterrows()):
        put(ws, 5 + i, [_txt(r[c]) if c not in ("Due Date", "Last Updated") else _d(r[c]) for c in S.COLUMNS[S.MILESTONES]], (1, 7, 11, 12), 7)
    ws.freeze_panes = "D5"

    kp, vals = S.get(dfs, S.KPIS), S.get(dfs, S.KPI_VALUES)
    weeks = sorted({week_no(_d(w)) for w in vals["Week Start"] if _d(w)} | set(range(1, 9)))
    ws = sheet(wb, KPI_SHEET, "المؤشرات الرقمية الأسبوعية", "القيم تراكمية حتى نهاية كل أسبوع")
    head(ws, 4, ["المؤشر", "المسار", "المستهدف"] + [f"أ{n} · {week_start(n):%d/%m}" for n in weeks], [36, 26, 10] + [10] * len(weeks))
    look = {(r["KPI"], week_no(_d(r["Week Start"]))): r["Value"] for _, r in vals.iterrows() if _d(r["Week Start"])}
    for i, (_, r) in enumerate(kp.iterrows()):
        num = lambda x: None if pd.isna(pd.to_numeric(pd.Series([x]), errors="coerce").iloc[0]) else float(x)
        put(ws, 5 + i, [r["KPI"], _txt(r["Track"]), num(r["Target"])] + [num(look.get((r["KPI"], n))) for n in weeks], set(range(3, 4 + len(weeks))))

    log = S.get(dfs, S.WEEKLOG)
    ws = sheet(wb, LOG_SHEET, "السجل الأسبوعي", "حالة كل مستهدف أسبوعاً بأسبوع")
    head(ws, 4, ["الأسبوع", "تاريخ التحديث", "المعرف", "المستهدف", "الحالة", "التحديث", "الخطوة القادمة"], [26, 13, 9, 30, 15, 50, 44])
    for i, (_, r) in enumerate(log.iterrows()):
        put(ws, 5 + i, [_txt(r["Week"]), _d(r["Date"]), _txt(r["Milestone ID"]), _txt(r["Milestone"]), _txt(r["Status"]),
                        _txt(r["Update"]), _txt(r["Next Step"])], (2, 3, 5), 5)

    sm = readiness_summary(dfs, today)
    ws = sheet(wb, READY_SHEET, "جاهزية السفر · جميع الدول", "لكل دولة ورقة مستقلة")
    head(ws, 4, list(sm.columns), [24, 14, 13, 13, 16, 14, 14])
    for i, (_, r) in enumerate(sm.iterrows()):
        put(ws, 5 + i, [r["الدولة"], r["تاريخ السفر"], r["الأيام المتبقية"], round(r["الجاهزية"], 4), r["الحكم"], r["بنود متأخرة"],
                        r["بنود غير مكتملة"]], (2, 3, 4, 5, 6, 7))
        ws.cell(5 + i, 4).number_format = "0%"

    for country in sm["الدولة"]:
        fr, sc, t = readiness(dfs, country, today), None, travel_date(dfs, country)
        sc = score(fr)
        ws = sheet(wb, str(country)[:31], READY_TITLE, "الحالة: نعم / لا / لا ينطبق · البنود المرتبطة تأخذ حالتها من المستهدفات")
        for row, lab, val in ((4, "الدولة", country), (5, "تاريخ السفر", t), (6, "الأيام المتبقية", max(0, (t - today).days) if t else None)):
            ws.cell(row, 1, lab).font = Font(name=font, bold=True, color="FFFFFF")
            ws.cell(row, 1).fill = PatternFill("solid", start_color=green)
            c = ws.cell(row, 3, val)
            c.font = Font(name=font, bold=True)
            if isinstance(val, date):
                c.number_format = "dd/mm/yyyy"
        ws.cell(4, 5, "نسبة الجاهزية").font = Font(name=font, bold=True)
        ws.cell(4, 6, round(sc["pct"], 4)).number_format = "0%"
        ws.cell(5, 5, "الحكم").font = Font(name=font, bold=True)
        ws.cell(5, 6, sc["verdict"])
        head(ws, 9, ["#", "البند", "الحالة", "التفاصيل", "المسؤول", "قبل السفر بـ (يوم)", "تاريخ الجاهزية المطلوب", "وضع الموعد", "ملاحظات"],
             [5, 48, 12, 44, 19, 11, 14, 17, 24])
        row, section = 10, None
        for _, r in fr.iterrows():
            if r["Section"] != section:
                section = r["Section"]
                ws.cell(row, 1, section).font = Font(name=font, bold=True, color=green)
                row += 1
            lead = pd.to_numeric(pd.Series([r["Lead Days"]]), errors="coerce").iloc[0]
            note = f"آلي من المتابعة: {_txt(r['Linked Milestone'])}" if _txt(r["Linked Milestone"]) else _txt(r["Notes"])
            put(ws, row, [int(r["No"]), r["Item"], r["Status"], _txt(r["Detail"]), _txt(r["Owner"]),
                          None if pd.isna(lead) else int(lead), r["Due"], r["Deadline"], note], (1, 3, 6, 7, 8), 3)
            row += 1
        ws.freeze_panes = "C10"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
