# The ten-step journey as the daily guide, and the follow-up file for tasks agreed with government
# entities and counterparts.
#
#   • Guide: for one country, each of the ten approved steps gets a state worked out from the data
#     (targets, meetings, opportunities, trips, tasks), the evidence behind it, and what to do next.
#     A state set by hand for a country wins over the one worked out.
#   • Follow-up file: every task from the minutes, with who follows it and the last follow-up. It is
#     exported in the layout the team already uses, and the team's copy is read back by task ID.

import io
import re
from datetime import date

import pandas as pd

from modules.initiative import store as S
from modules.initiative import followup as F

STEPS = ["تقسيم الدول", "تحديد المستهدفين", "التواصل مع الشركاء", "حصر الفرص", "التنسيق مع الصناديق والممولين",
         "التواصل الأولي مع المستهدفين", "الملفات التحضيرية وعروض الفرص", "إعداد الأجندة", "الاجتماع مع المستهدفين",
         "المتابعة بعد الاجتماع"]
DONE, RUNNING, IDLE = "مكتمل", "جارٍ", "لم يبدأ"
STATES = [IDLE, RUNNING, DONE]
# where each step is worked on in the app
WHERE = ["الدول والمراحل", "جدول المستهدفين", "سجّل اجتماعاً · متابعة اليوم", "الفرص", "بطاقات الجهات (الجهات التمويلية)",
         "جدول المستهدفين (عمود تم التواصل؟)", "العروض والتقارير", "جاهزية السفر · الرحلات", "سجّل اجتماعاً", "متابعة اليوم · الفرص"]

FOLLOW_TYPES = ["استلام قائمة", "تنسيق مع جهة حكومية", "تنسيق داخلي مع فرق الوزارة", "متابعة النظير الخارجي"]
# task status in the app ↔ the wording of the follow-up file
TO_FILE = {"مفتوحة": "لم تبدأ", "قيد التنفيذ": "جارية", "بانتظار الطرف الآخر": "بانتظار الطرف الآخر", "متوقفة": "متوقفة", "مكتملة": "منجزة"}
FROM_FILE = {v: k for k, v in TO_FILE.items()}
PRIORITY_FILE = {"عالية": "عالية", "متوسطة": "متوسط", "متوسط": "عادي", "منخفضة": "عادي"}
SHEET, LISTS_SHEET = "المتابعة اليومية", "قوائم الشركات"
HEAD = ["#", "الدولة", "الجهة أو الاجتماع", "المهمة", "نوع المتابعة", "الجهة المعنية", "مسؤول التنفيذ", "مسؤول المتابعة", "الأولوية",
        "الموعد", "الحالة", "تاريخ آخر متابعة", "نتيجة آخر متابعة", "الخطوة التالية", "معرف المهمة", "الاجتماع", "الجهة المنفذة"]


def _txt(v):
    return S.clean(v) or ""


# ── countries ────────────────────────────────────────────────────────────────
def country_names(dfs) -> dict:
    c = S.get(dfs, S.COUNTRIES)
    return {r["Country"]: S.clean(r["Country (AR)"]) or r["Country"] for _, r in c.iterrows()}


def active_countries(dfs) -> list:
    """Countries with a phase, a readiness statement, targets or meetings: the ones worth a guide."""
    c = S.get(dfs, S.COUNTRIES)
    ph = c[c["Phase"].map(lambda v: bool(_txt(v)))]
    num = ph["Phase"].map(lambda v: int(re.search(r"\d+", str(v)).group()) if re.search(r"\d+", str(v)) else 99)
    phased = list(ph.assign(_n=num).sort_values("_n", kind="stable")["Country"])
    extra = set(S.get(dfs, S.TARGETS)["Country"].dropna()) | set(S.get(dfs, S.ENGAGEMENTS)["Country"].dropna())
    known = set(c["Country"])
    return phased + sorted(x for x in extra if x in known and x not in phased)


# ── the ten steps for one country ────────────────────────────────────────────
def _of(df, country, ar):
    return df[df["Country"].astype(str).isin([country, ar])]


def steps(dfs, country: str, today: date = None) -> pd.DataFrame:
    """One row per step: state, evidence and next action for the country."""
    today = today or date.today()
    ar = country_names(dfs).get(country, country)
    cs = S.get(dfs, S.COUNTRIES)
    crow = cs[cs["Country"] == country]
    phase = _txt(crow["Phase"].iloc[0]) if len(crow) else ""
    tg = _of(S.get(dfs, S.TARGETS), country, ar)
    tg = tg[tg["Role"].fillna("مستهدف").astype(str).isin(["مستهدف", ""])] if "Role" in tg else tg
    prio = tg[tg["Priority"].astype(str).isin(["أ", "ب", "A", "B"])]
    en = _of(S.get(dfs, S.ENGAGEMENTS), country, ar)
    partner = en[en["Type"].astype(str).isin(["مجلس أعمال", "أصحاب المصلحة", "حكومي"])]
    company = en[en["Type"].astype(str).isin(["شركة أو مستثمر"])]
    fin_meet = en[en["Type"].astype(str).isin(["جهة تمويلية"])]
    links = _of(S.get(dfs, S.LINKS), country, ar)
    st_ = _of(S.get(dfs, S.STAKEHOLDERS), country, ar)
    financiers = st_[st_["Entity Type"].astype(str).str.contains("تمويل|صندوق|بنك", na=False)] if len(st_) else st_
    contacted = tg[tg["Contacted"].astype(str) == "نعم"]
    met = tg[tg["Status"].astype(str).isin(["تم الاجتماع"]) | tg["Journey Stage"].astype(str).str.contains("عرض الفرصة|الاهتمام بالفرصة|مذكرة|الحوافز|إغلاق", na=False)]
    tk = _of(S.get(dfs, S.TASKS), country, ar)
    open_tk = tk[tk["Status"].astype(str) != "مكتملة"]
    trips = S.get(dfs, S.TRIPS)
    trip = trips[trips["Countries"].astype(str).str.contains(re.escape(country), case=False, na=False)]
    travel = F.travel_date(dfs, ar) or F.travel_date(dfs, country)
    ready = F.readiness(dfs, ar, today) if travel or (S.get(dfs, S.READY_TRIPS)["Country"].astype(str) == ar).any() else None
    def item(word):
        if ready is None or ready.empty:
            return None
        hit = ready[ready["Item"].astype(str).str.contains(word, na=False)]
        return (_txt(hit.iloc[0]["Status"]) == F.YES) if len(hit) else None
    files_ok, agenda_ok = item("تجهيز العروض"), item("الأجندة")
    closed = links[links["Stage"].astype(str).str.contains("إغلاق", na=False)]

    def state(done, started):
        return DONE if done else (RUNNING if started else IDLE)
    rows = [
        (state(bool(phase), False), f"المرحلة: {phase}" if phase else "لم تُدرج الدولة في مرحلة", "حدّد مرحلة الدولة"),
        (state(len(prio) > 0 and len(tg) > 0, len(tg) > 0), f"المستهدفون: {len(tg)} · ذوو الأولوية (أ و ب): {len(prio)}",
         "صنّف الأولويات وافصل الشركات عن العائلات والملاك" if len(tg) else "أضف المستهدفين أو اطلب قائمة المجلس"),
        (state(len(partner) > 0 and open_tk.empty, len(partner) > 0), f"الاجتماعات مع المجالس والجهات: {len(partner)} · المهام المفتوحة: {len(open_tk)}",
         "تابع المهام المفتوحة مع المجلس والنظراء" if len(partner) else "اعقد لقاء مجلس الأعمال من الجانبين"),
        (state(len(prio) > 0 and len(links["Entity Key"].unique()) >= len(prio), len(links) > 0),
         f"فرص مربوطة بمستثمرين: {len(links)} · المستهدفون ذوو الأولوية: {len(prio)}", "اربط فرصة ناضجة بكل مستهدف ذي أولوية"),
        (state(len(fin_meet) > 0, len(financiers) > 0), f"الجهات التمويلية في القاعدة: {len(financiers)} · الاجتماعات معها: {len(fin_meet)}",
         "حدّد الصناديق والبنوك في الدولة وتواصل معها"),
        (state(len(prio) > 0 and len(contacted[contacted["Target ID"].isin(prio["Target ID"])]) >= len(prio), len(contacted) > 0),
         f"تم التواصل مع {len(contacted)} من {len(tg)}", "تواصل أولي عبر مالك العلاقة لمعرفة الاهتمام قبل السفر"),
        (state(files_ok is True, files_ok is not None or len(links) > 0), "العروض جاهزة" if files_ok else "العروض وبطاقات الفرص لم تكتمل",
         "أصدر عرض المجلس وملف الدولة وبطاقة لكل فرصة"),
        (state(agenda_ok is True, travel is not None or len(trip) > 0),
         (f"تاريخ السفر {travel:%d/%m/%Y}" if travel else "لم يُحدد تاريخ السفر") + (" · الأجندة جاهزة" if agenda_ok else ""),
         "ثبّت التاريخ، ثم أعدّ الأجندة وأكّد اللقاءات"),
        (state(len(prio) > 0 and len(met) >= len(prio), len(met) > 0 or len(company) > 0), f"الاجتماعات مع المستثمرين: {len(company)} · من تم لقاؤهم: {len(met)}",
         "سجّل كل اجتماع بوقائعه وطلبه الاستثماري"),
        (state(len(closed) > 0, len(met) > 0), f"الصفقات المغلقة: {len(closed)}", "تابع المهام والفرص حتى الإغلاق"),
    ]
    manual = S.get(dfs, S.STEPS)
    manual = manual[manual["Country"].astype(str) == country]
    by_step = {int(r["Step"]): r for _, r in manual.iterrows() if str(r["Step"]).strip().isdigit()}
    out = []
    for i, (auto, evidence, action) in enumerate(rows, 1):
        m = by_step.get(i)
        status = _txt(m["Status"]) if m is not None and _txt(m["Status"]) in STATES else auto
        out.append({"No": i, "Step": STEPS[i - 1], "Status": status, "Auto": auto, "Manual": m is not None and _txt(m["Status"]) in STATES,
                    "Evidence": evidence, "Action": action, "Where": WHERE[i - 1], "Note": _txt(m["Note"]) if m is not None else ""})
    return pd.DataFrame(out)


def current_step(frame: pd.DataFrame) -> int:
    """The first step that is not complete (10 when all are)."""
    todo = frame[frame["Status"] != DONE]
    return int(todo.iloc[0]["No"]) if len(todo) else 10


def set_step(dfs, country, step: int, status, note=None) -> None:
    """Fix a step's state by hand for a country; status None returns it to the worked-out state."""
    t = S.get(dfs, S.STEPS)
    t = t[~((t["Country"].astype(str) == country) & (t["Step"].astype(str) == str(step)))]
    if status in STATES or _txt(note):
        t = pd.concat([t, pd.DataFrame([{"Country": country, "Step": step, "Status": status if status in STATES else None,
                                         "Note": note, "Updated": S.today()}])], ignore_index=True)
    S.put(dfs, S.STEPS, t)


def overview(dfs, today: date = None) -> pd.DataFrame:
    """Every active country with its current step."""
    names, rows = country_names(dfs), []
    for c in active_countries(dfs):
        fr = steps(dfs, c, today)
        n = current_step(fr)
        rows.append({"Country": c, "الدولة": names.get(c, c), "المكتمل": int((fr["Status"] == DONE).sum()), "الخطوة الحالية": f"{n}. {STEPS[n - 1]}",
                     "المطلوب الآن": fr.iloc[n - 1]["Action"]})
    return pd.DataFrame(rows, columns=["Country", "الدولة", "المكتمل", "الخطوة الحالية", "المطلوب الآن"])


# ── follow-up of tasks with government entities and counterparts ─────────────
def guess_type(task: str, owner: str = "") -> str:
    t = f"{task or ''}"
    if re.search(r"قائمة|قاعدة بيانات|ملف الشركات|مقترحات الشركات|تزويد|حصر |محاضر|باسم ", t):
        return FOLLOW_TYPES[0]
    if re.search(r"وزارة الصناعة|هيئة|اتحاد الغرف|السفارة|الملحق|جهات مختصة|الجهات المعنية", t):
        return FOLLOW_TYPES[1]
    if re.search(r"القطاع|فرص|بطاقة|عرض الفرص|وكالة|فرق الوزارة|الأسواق المالية|إحالة|بحث ", t):
        return FOLLOW_TYPES[2]
    return FOLLOW_TYPES[3]


def follow_frame(dfs, today: date = None) -> pd.DataFrame:
    """The tasks with the follow-up fields filled with their defaults, most urgent first."""
    today = today or date.today()
    tk = S.get(dfs, S.TASKS).copy()
    if tk.empty:
        return tk.assign(Stale=[], Late=[])
    tk["Follow Type"] = [_txt(v) if _txt(v) in FOLLOW_TYPES else guess_type(t) for v, t in zip(tk["Follow Type"], tk["Task"])]
    last = tk["Last Follow-up"].map(F._d)
    due = tk["Due Date"].map(F._d)
    open_ = tk["Status"].astype(str) != "مكتملة"
    tk["Stale"] = [bool(o and (d is None or (today - d).days > 3)) for o, d in zip(open_, last)]
    tk["Late"] = [bool(o and d is not None and d < today) for o, d in zip(open_, due)]
    order = {t: i for i, t in enumerate(FOLLOW_TYPES)}
    prio = {"عالية": 0, "متوسطة": 1, "متوسط": 2, "منخفضة": 3}
    tk["_k"] = [(0 if o else 1, order.get(ft, 9), prio.get(_txt(p), 4)) for o, ft, p in zip(open_, tk["Follow Type"], tk["Priority"])]
    return tk.sort_values("_k", kind="stable").drop(columns="_k")


def follow_summary(dfs, today: date = None) -> dict:
    fr = follow_frame(dfs, today)
    if fr.empty:
        return {"total": 0, "open": 0, "late": 0, "stale": 0, "lists": 0, "lists_received": 0}
    lists = fr[fr["Follow Type"] == FOLLOW_TYPES[0]]
    return {"total": len(fr), "open": int((fr["Status"] != "مكتملة").sum()), "late": int(fr["Late"].sum()), "stale": int(fr["Stale"].sum()),
            "lists": len(lists), "lists_received": int((lists["Status"] == "مكتملة").sum())}


def _due_text(r) -> str:
    d = F._d(r["Due Date"])
    if d:
        return f"{d:%d/%m/%Y}"
    return _txt(r["Notes"]).replace("الموعد: ", "").split(" · ")[0]


def workbook_bytes(dfs, today: date = None) -> bytes:
    """The follow-up file in the layout the team uses: summary, daily follow-up, company lists."""
    from openpyxl import Workbook
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.worksheet.datavalidation import DataValidation

    today = today or date.today()
    fr = follow_frame(dfs, today)
    names = country_names(dfs)
    en = S.get(dfs, S.ENGAGEMENTS)
    asked = dict(zip(en["Engagement ID"].astype(str), en["Date"]))
    green, font = "145C42", "Segoe UI"
    side = Side(style="thin", color="BFBFBF")
    box = Border(left=side, right=side, top=side, bottom=side)
    al = lambda h="right": Alignment(horizontal=h, vertical="center", wrap_text=True, readingOrder=2)
    yellow = PatternFill("solid", start_color="FFF8E5")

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

    wb = Workbook()
    wb.remove(wb.active)
    s = sheet(wb, "ملخص", "ملخص المتابعة اليومية", "يتحدث تلقائياً من صفحتي المتابعة اليومية وقوائم الشركات")
    d = sheet(wb, SHEET, "ملف المتابعة اليومي · المهام المتفق عليها مع الجهات الحكومية والنظراء",
              f"المصدر: النظام ({today:%d/%m/%Y}) · الخانات الصفراء تُحدَّث يومياً: الحالة، وتاريخ آخر متابعة، والنتيجة، والخطوة التالية · لا تغيّر معرف المهمة")
    head(d, 4, HEAD, [5, 15, 26, 48, 20, 26, 26, 16, 9, 20, 18, 14, 32, 30, 11, 10, 24])
    from modules.initiative import smart as SM
    carriers = SM.owner_entities(fr)
    rows = []
    for i, (_, r) in enumerate(fr.iterrows(), 1):
        country = names.get(r["Country"], _txt(r["Country"]))
        vals = [i, country, _txt(r["Entity"]), _txt(r["Task"]), r["Follow Type"], _txt(r["Concerned"]) or _txt(r["Entity"]), _txt(r["Owner"]),
                _txt(r["Follow Owner"]), PRIORITY_FILE.get(_txt(r["Priority"]), _txt(r["Priority"])), _due_text(r), TO_FILE.get(_txt(r["Status"]), "لم تبدأ"),
                F._d(r["Last Follow-up"]), _txt(r["Follow Result"]), _txt(r["Next Step"]), r["Task ID"], _txt(r["Engagement ID"]), carriers[i - 1]]
        rows.append((r, country, vals))
        for j, v in enumerate(vals, 1):
            c = d.cell(4 + i, j, v if v != "" else None)
            c.font, c.border, c.alignment = Font(name=font), box, al("center" if j in (1, 2, 5, 9, 10, 11, 12, 15, 16) else "right")
            if j in (11, 12, 13, 14):
                c.fill = yellow
            if j == 12:
                c.number_format = "dd/mm/yyyy"
    last = max(5, 4 + len(rows))
    dv = DataValidation(type="list", formula1='"' + ",".join(TO_FILE.values()) + '"', allow_blank=True)
    dv2 = DataValidation(type="list", formula1='"' + ",".join(FOLLOW_TYPES) + '"', allow_blank=True)
    d.add_data_validation(dv); d.add_data_validation(dv2)
    dv.add(f"K5:K{last + 60}"); dv2.add(f"E5:E{last + 60}")
    dv3 = DataValidation(type="list", formula1=f"'قوائم'!$A$1:$A${len(SM.OWNER_ENTITIES)}", allow_blank=True)
    d.add_data_validation(dv3); dv3.add(f"Q5:Q{last + 60}")
    d.conditional_formatting.add(f"A5:P{last + 60}", FormulaRule(formula=['$K5="منجزة"'], fill=PatternFill("solid", bgColor="C6EFCE")))
    d.conditional_formatting.add(f"A5:P{last + 60}", FormulaRule(formula=['AND($D5<>"",$K5<>"منجزة",$L5<>"",TODAY()-$L5>3)'], fill=PatternFill("solid", bgColor="FFC7CE")))
    d.freeze_panes = "E5"
    d.auto_filter.ref = f"A4:Q{last}"
    d.cell(last + 2, 1, "مفتاح الألوان: أخضر = منجزة · أحمر = لم تُتابع منذ أكثر من 3 أيام · أصفر = خانات التحديث اليومي · مهمة جديدة: أضف صفاً واترك معرف المهمة فارغاً").font = Font(name=font, size=9, color="666666")

    q = sheet(wb, LISTS_SHEET, "استلام قوائم الشركات والمستثمرين من النظراء", "الحالة وتاريخ الاستلام وعدد الجهات تُحدَّث هنا")
    qh = ["#", "الدولة", "الجهة المطلوب منها", "المطلوب", "تاريخ الطلب", "الموعد", "الحالة", "تاريخ الاستلام", "عدد الجهات المستلمة", "ملاحظات", "معرف المهمة"]
    head(q, 3, qh, [5, 15, 30, 48, 12, 20, 18, 14, 12, 30, 11])
    n = 0
    for r, country, vals in rows:
        if r["Follow Type"] != FOLLOW_TYPES[0]:
            continue
        n += 1
        got = _txt(r["Status"]) == "مكتملة"
        cnt = pd.to_numeric(pd.Series([r["Received Count"]]), errors="coerce").iloc[0]
        line = [n, country, vals[5], vals[3], F._d(asked.get(_txt(r["Engagement ID"]))) or F._d(r["Created"]), vals[9], "استُلمت" if got else "لم تُستلم",
                F._d(r["Done On"]) if got else None, None if pd.isna(cnt) else float(cnt), None, r["Task ID"]]
        for j, v in enumerate(line, 1):
            c = q.cell(3 + n, j, v)
            c.font, c.border, c.alignment = Font(name=font), box, al("right" if j in (3, 4, 10) else "center")
            if j in (5, 8):
                c.number_format = "dd/mm/yyyy"
            if j in (7, 8, 9):
                c.fill = yellow
    dq = DataValidation(type="list", formula1='"لم تُستلم,استُلمت جزئياً,استُلمت"', allow_blank=True)
    q.add_data_validation(dq); dq.add(f"G4:G{max(4, 3 + n) + 40}")
    q.freeze_panes = "D4"

    head(s, 4, ["الدولة", "المهام", "لم تبدأ", "جارية", "بانتظار الطرف الآخر", "منجزة", "متوقفة", "قوائم مطلوبة", "قوائم مستلمة"], [30] + [16] * 8)
    D, Q = f"'{SHEET}'!", f"'{LISTS_SHEET}'!"
    groups = list(dict.fromkeys(c for _, c, _ in rows))
    for i, g in enumerate(groups):
        r_ = 5 + i
        cells = [g, f"=COUNTIFS({D}$B$5:$B$600,$A{r_})"] + [f'=COUNTIFS({D}$B$5:$B$600,$A{r_},{D}$K$5:$K$600,"{x}")' for x in TO_FILE.values()] + \
                [f"=COUNTIFS({Q}$B$4:$B$400,$A{r_})", f'=COUNTIFS({Q}$B$4:$B$400,$A{r_},{Q}$G$4:$G$400,"استُلمت")']
        for j, v in enumerate(cells, 1):
            c = s.cell(r_, j, v)
            c.font, c.border, c.alignment = Font(name=font, bold=j == 1), box, al("right" if j == 1 else "center")
    t_ = 5 + len(groups)
    if groups:
        for j, v in enumerate(["الإجمالي"] + [f"=SUM({col}5:{col}{t_ - 1})" for col in "BCDEFGHI"], 1):
            c = s.cell(t_, j, v)
            c.font, c.border, c.alignment, c.fill = Font(name=font, bold=True), box, al("right" if j == 1 else "center"), PatternFill("solid", start_color="EEF4F1")
    lists = wb.create_sheet("قوائم")                    # the values of the carrying-entity list
    for i, v in enumerate(SM.OWNER_ENTITIES, 1):
        lists.cell(i, 1, v)
    lists.sheet_state = "hidden"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def detect(sheet_names) -> bool:
    names = set(sheet_names)
    return SHEET in names and LISTS_SHEET in names


def ingest(dfs, raw: bytes) -> dict:
    """Read the team's copy of the follow-up file back: updates by task ID, and rows without an ID as new tasks."""
    xl = pd.ExcelFile(io.BytesIO(raw))
    g = xl.parse(SHEET, header=None, dtype=object)
    h = next((i for i in range(min(len(g), 12)) if _txt(g.iat[i, 0]) == "#"), -1)
    if h < 0:
        return {"tasks_updated": 0, "tasks_added": 0}
    col = {_txt(g.iat[h, j]): j for j in range(g.shape[1])}
    need = lambda r, name: g.iat[r, col[name]] if name in col else None
    tk = S.get(dfs, S.TASKS)
    pos = {str(v): i for i, v in tk["Task ID"].items()}
    back = {v: k for k, v in country_names(dfs).items()}
    upd = add = 0
    for r in range(h + 1, len(g)):
        task = _txt(need(r, "المهمة"))
        if not task or task.startswith("مفتاح الألوان"):
            continue
        tid = _txt(need(r, "معرف المهمة"))
        fields = {"Follow Type": _txt(need(r, "نوع المتابعة")) or None, "Concerned": S.clean(need(r, "الجهة المعنية")),
                  "Follow Owner": S.clean(need(r, "مسؤول المتابعة")), "Last Follow-up": F._iso(need(r, "تاريخ آخر متابعة")),
                  "Follow Result": S.clean(need(r, "نتيجة آخر متابعة")), "Next Step": S.clean(need(r, "الخطوة التالية")),
                  "Owner Entity": S.clean(need(r, "الجهة المنفذة"))}
        status = FROM_FILE.get(_txt(need(r, "الحالة")))
        if tid in pos:
            i = pos[tid]
            changed = False
            for k, v in fields.items():
                if v is not None and _txt(tk.at[i, k]) != _txt(v):
                    tk.at[i, k] = v
                    changed = True
            if status and _txt(tk.at[i, "Status"]) != status:
                tk.at[i, "Status"] = status
                if status == "مكتملة" and not _txt(tk.at[i, "Done On"]):
                    tk.at[i, "Done On"] = fields["Last Follow-up"] or S.today()
                changed = True
            upd += changed
        else:
            country = _txt(need(r, "الدولة"))
            row = {c: None for c in tk.columns}
            row.update({"Task ID": S.next_id(tk, "Task ID", "TK"), "Entity": S.clean(need(r, "الجهة أو الاجتماع")), "Country": back.get(country, country) or None,
                        "Task": task, "Owner": S.clean(need(r, "مسؤول التنفيذ")), "Priority": {"متوسط": "متوسطة", "عادي": "منخفضة"}.get(_txt(need(r, "الأولوية")), _txt(need(r, "الأولوية")) or None),
                        "Status": status or "مفتوحة", "Created": S.today(), "Notes": ("الموعد: " + _txt(need(r, "الموعد"))) if _txt(need(r, "الموعد")) else None, **fields})
            tk = pd.concat([tk, pd.DataFrame([row])], ignore_index=True)
            pos[row["Task ID"]] = len(tk) - 1
            add += 1
    # company lists: received date and number of entities
    if LISTS_SHEET in xl.sheet_names:
        q = xl.parse(LISTS_SHEET, header=None, dtype=object)
        hq = next((i for i in range(min(len(q), 12)) if _txt(q.iat[i, 0]) == "#"), -1)
        if hq >= 0:
            qc = {_txt(q.iat[hq, j]): j for j in range(q.shape[1])}
            for r in range(hq + 1, len(q)):
                tid = _txt(q.iat[r, qc["معرف المهمة"]]) if "معرف المهمة" in qc else ""
                if tid not in pos:
                    continue
                i = pos[tid]
                cnt = pd.to_numeric(pd.Series([q.iat[r, qc.get("عدد الجهات المستلمة", 0)]]), errors="coerce").iloc[0]
                if not pd.isna(cnt):
                    tk.at[i, "Received Count"] = float(cnt)
                if _txt(q.iat[r, qc.get("الحالة", 0)]) == "استُلمت" and _txt(tk.at[i, "Status"]) != "مكتملة":
                    tk.at[i, "Status"] = "مكتملة"
                    tk.at[i, "Done On"] = F._iso(q.iat[r, qc.get("تاريخ الاستلام", 0)]) or S.today()
                    upd += 1
    S.put(dfs, S.TASKS, tk)
    return {"tasks_updated": int(upd), "tasks_added": add}
