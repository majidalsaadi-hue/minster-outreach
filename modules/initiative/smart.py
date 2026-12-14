# The coordinating layer of the initiative: who does what, what needs attention today, what disagrees in the
# data, and the intake of a company list (targets, tasks, cards and the opportunity sheet in one step).
#
# Everything here reads the tables in dfs and returns plain data; the home page only shows it.

import copy
import io
import re
from datetime import date, timedelta

import pandas as pd

from modules.initiative import followup as F
from modules.initiative import store as S

# ── who does what ────────────────────────────────────────────────────────────
TEAM = "فريق المبادرة"
OWNER_ENTITIES = [TEAM, "وكالة تطوير الاستثمار", "وكالة خدمات المستثمرين", "وكالة العلاقات الاستثمارية الدولية",
                  "مركز المعلومات", "هيئة تسويق الاستثمار", "إدارة القطاع المالي", "الامتثال", "مكتب معالي الوزير",
                  "اتحاد الغرف", "مجلس الأعمال", "الجانب النظير", "جهة حكومية أخرى"]
# first match wins: the wording of the task says which entity carries it out
_RULES = [
    (r"امتثال|العقوبات|فحص الملكية", "الامتثال"),
    (r"الجانب النظير|النظير|الجانب ال\w+ي في المجلس", "الجانب النظير"),
    (r"اتحاد الغرف|الاتحاد", "اتحاد الغرف"),
    (r"رئيس المجلس|أمين المجلس|مجلس الأعمال", "مجلس الأعمال"),
    (r"بطاق\w* (ال)?فرص|فرص القطاع|القطاع المعني|مالك الفرصة|وكالة تطوير|التوطين|حصر الفرص", "وكالة تطوير الاستثمار"),
    (r"خدمات المستثمرين|التراخيص|تأشير|الإقامة المميزة|تأسيس الشرك", "وكالة خدمات المستثمرين"),
    (r"السفار|السفير|الملحق|العلاقات الاستثمارية الدولية|ملف الدولة", "وكالة العلاقات الاستثمارية الدولية"),
    (r"قاعدة البيانات|مركز المعلومات|البيانات الأولية", "مركز المعلومات"),
    (r"البنوك المراسلة|القطاع المالي|التمويل|الصناديق", "إدارة القطاع المالي"),
    (r"هيئة تسويق|الهيئة|المكاتب الدولية|المكتب الإقليمي", "هيئة تسويق الاستثمار"),
    (r"معالي الوزير|مكتب الوزير", "مكتب معالي الوزير"),
    (r"وزارة |هيئة |الجهات المعنية|جهات مختصة", "جهة حكومية أخرى"),
]
COMPLIANCE = ["لم يُفحص", "قيد الفحص", "مجاز", "مجاز بشروط", "غير مجاز"]
SPECIAL = "ملف خاص"                      # a country handled outside the phases (COUNTRIES["Special File"])


def _t(v) -> str:
    return S.clean(v) or ""


# the owner field often names the outside party itself; then it is the carrier whatever the task says
_OWNER_RULES = [(r"اتحاد الغرف", "اتحاد الغرف"), (r"الجانب ال\w+ي|الجانبان|النظير|الغرفة ال\w+ية", "الجانب النظير"), (r"مجلس الأعمال|رئيس المجلس", "مجلس الأعمال"),
                (r"وكالة تطوير|القطاع المعني|القطاعات", "وكالة تطوير الاستثمار"), (r"خدمات المستثمرين", "وكالة خدمات المستثمرين"),
                (r"الامتثال", "الامتثال"), (r"هيئة تسويق|الهيئة", "هيئة تسويق الاستثمار"), (r"مركز المعلومات|وحدة المعلومات", "مركز المعلومات")]


def guess_owner_entity(task, concerned="", owner="") -> str:
    for pattern, entity in _OWNER_RULES:
        if re.search(pattern, _t(owner)):
            return entity
    text = f"{_t(task)} {_t(concerned)}"
    for pattern, entity in _RULES:
        if re.search(pattern, text):
            return entity
    return TEAM


def owner_entities(tk: pd.DataFrame) -> list:
    """The carrying entity of every task: the saved value, or the one its wording points to."""
    saved = tk["Owner Entity"] if "Owner Entity" in tk.columns else [None] * len(tk)
    conc = tk["Concerned"] if "Concerned" in tk.columns else [None] * len(tk)
    return [_t(v) or guess_owner_entity(t, c, o) for v, t, c, o in zip(saved, tk["Task"], conc, tk["Owner"])]


def task_frame(dfs, today: date = None) -> pd.DataFrame:
    today = today or date.today()
    tk = S.get(dfs, S.TASKS).copy()
    tk["Owner Entity"] = owner_entities(tk)
    due, last = tk["Due Date"].map(F._d), tk["Last Follow-up"].map(F._d)
    tk["Open"] = tk["Status"].astype(str) != "مكتملة"
    tk["Late"] = [bool(o and d is not None and d < today) for o, d in zip(tk["Open"], due)]
    tk["Stale"] = [bool(o and (d is None or (today - d).days > 3)) for o, d in zip(tk["Open"], last)]
    tk["Due"] = due
    return tk


def who_does_what(dfs, today: date = None) -> pd.DataFrame:
    """One row per carrying entity: its open, late and stale tasks, and the nearest due date."""
    tk = task_frame(dfs, today)
    cols = ["الجهة المنفذة", "المهام", "مفتوحة", "متأخرة", "بلا متابعة", "مكتملة", "أقرب موعد", "المسؤولون"]
    rows = []
    for ent, g in tk.groupby("Owner Entity", sort=False):
        nxt = [d for d, o in zip(g["Due"], g["Open"]) if o and d is not None]
        people = sorted({p.strip() for v in g["Owner"].dropna().astype(str) for p in re.split(r"[·،,/]| و(?=\S)", v) if p.strip()})
        rows.append([ent, len(g), int(g["Open"].sum()), int(g["Late"].sum()), int(g["Stale"].sum()), int((~g["Open"]).sum()),
                     min(nxt).strftime("%Y-%m-%d") if nxt else None, "، ".join(people[:6])])
    out = pd.DataFrame(rows, columns=cols)
    return out.sort_values(["متأخرة", "مفتوحة"], ascending=False, kind="stable").reset_index(drop=True)


def set_owner_entities(dfs, edited: pd.DataFrame) -> int:
    """Save the carrying entity chosen on the board (Task ID, Owner Entity)."""
    tk = S.get(dfs, S.TASKS)
    if "Owner Entity" not in tk.columns:
        tk["Owner Entity"] = None
    pos = {str(v): i for i, v in tk["Task ID"].items()}
    n = 0
    for _, r in edited.iterrows():
        i = pos.get(str(r["Task ID"]))
        new = _t(r["Owner Entity"])
        if i is None or not new or new == _t(tk.at[i, "Owner Entity"]):
            continue
        if not _t(tk.at[i, "Owner Entity"]) and new == guess_owner_entity(tk.at[i, "Task"], tk.at[i, "Concerned"], tk.at[i, "Owner"]):
            continue                                              # the suggestion shown is not an edit
        tk.at[i, "Owner Entity"] = new
        n += 1
    S.put(dfs, S.TASKS, tk)
    return n


# ── special files (countries handled outside the phases) ─────────────────────
def special_countries(dfs) -> list:
    c = S.get(dfs, S.COUNTRIES)
    if "Special File" not in c.columns:
        return []
    return [x for x, v in zip(c["Country"], c["Special File"]) if _t(v)]


def _cleared(v) -> bool:
    return _t(v).startswith("مجاز")


def special_files(dfs, today: date = None) -> pd.DataFrame:
    names = dict(zip(S.get(dfs, S.COUNTRIES)["Country"], S.get(dfs, S.COUNTRIES)["Country (AR)"]))
    tg, tk = S.get(dfs, S.TARGETS), task_frame(dfs, today)
    rows = []
    for c in special_countries(dfs):
        t = tg[tg["Country"] == c]
        k = tk[tk["Country"].astype(str).isin([c, _t(names.get(c))])]
        rows.append([_t(names.get(c)) or c, len(t), int(sum(not _cleared(v) for v in t["Compliance"])),
                     int(sum("مدرج" in _t(v) for v in t["Compliance"])), int(k["Open"].sum()), int(k["Late"].sum())])
    return pd.DataFrame(rows, columns=["الملف", "المستهدفون", "بلا رأي امتثال", "منها مدرجة", "مهام مفتوحة", "متأخرة"])


# ── what needs attention today ───────────────────────────────────────────────
HIGH, MID, LOW = "عاجل", "مهم", "للعلم"


def attention(dfs, today: date = None) -> list:
    """The few things worth a look today, most pressing first. Each item: level, title, detail, where."""
    today = today or date.today()
    out = []
    names = dict(zip(S.get(dfs, S.COUNTRIES)["Country"], S.get(dfs, S.COUNTRIES)["Country (AR)"]))
    ar = lambda c: _t(names.get(c)) or _t(c)
    tg, tk = S.get(dfs, S.TARGETS), task_frame(dfs, today)

    # 1. compliance before any meeting: special files, and any listed entity
    special = set(special_countries(dfs))
    need = tg[[(c in special or "مدرج" in _t(v)) and not _cleared(v) for c, v in zip(tg["Country"], tg["Compliance"])]]
    for c, g in need.groupby("Country", sort=False):
        listed = int(sum("مدرج" in _t(v) for v in g["Compliance"]))
        out.append({"level": HIGH, "title": f"{ar(c)}: جهات بلا رأي امتثال رسمي ({len(g)})" + (f"، منها مدرجة في قوائم العقوبات ({listed})" if listed else ""),
                    "detail": "لا التزام ولا توقيع ولا تحويل مالي قبل رأي الامتثال.", "where": "بطاقة الجهة · حقل الامتثال"})

    # 2. late tasks, by carrying entity
    late = tk[tk["Late"]]
    for ent, g in late.groupby("Owner Entity", sort=False):
        oldest = min(g["Due"])
        out.append({"level": HIGH if (today - oldest).days > 7 else MID, "title": f"{ent}: مهام متأخرة ({len(g)})",
                    "detail": f"أقدمها منذ {oldest:%d/%m}: {_t(g.sort_values('Due').iloc[0]['Task'])[:90]}", "where": "من يعمل ماذا"})

    # 3. due in the next three days
    soon = tk[[bool(o and d is not None and today <= d <= today + timedelta(days=3)) for o, d in zip(tk["Open"], tk["Due"])]]
    if len(soon):
        out.append({"level": MID, "title": f"مهام موعدها خلال 3 أيام ({len(soon)})",
                    "detail": " · ".join(f"{_t(t)[:50]} ({e})" for t, e in zip(soon["Task"].head(3), soon["Owner Entity"].head(3))), "where": "متابعة اليوم"})

    # 4. trips ahead: A-priority targets without a contact, and a meeting set without an opportunity
    rt = S.get(dfs, S.READY_TRIPS)
    for c, d in zip(rt["Country"], rt["Travel Date"].map(F._d)):
        if d is None or not (0 <= (d - today).days <= 30):
            continue
        t = tg[tg["Country"].astype(str).isin([_t(c), ar(c)])]
        top = t[t["Priority"].astype(str).isin(["A", "أ"])]
        nocontact = int(sum(not _t(v) for v in top["Contact Name"]))
        noopp = int(sum(not _t(v) for v in top["Opportunity"]))
        if nocontact or noopp:
            out.append({"level": HIGH if (d - today).days <= 14 else MID, "title": f"{ar(c)}: الرحلة في {d:%d/%m} · المتبقي بالأيام: {(d - today).days}",
                        "detail": f"مستهدفو الأولوية أ ({len(top)}): بلا جهة اتصال ({nocontact})، وبلا فرصة معروضة ({noopp}).", "where": "جاهزية السفر"})

    # 5. decisions waiting
    dec = tk[[bool(o and re.search(r"اعتماد|موافقة|قرار|حسم", _t(t))) for o, t in zip(tk["Open"], tk["Task"])]]
    if len(dec):
        out.append({"level": MID, "title": f"قرارات واعتمادات معلّقة ({len(dec)})",
                    "detail": " · ".join(_t(t)[:60] for t in dec["Task"].head(3)), "where": "متابعة اليوم"})

    # 6. open tasks nobody followed up for more than three days
    stale = tk[tk["Stale"] & ~tk["Late"]]
    if len(stale):
        top = stale["Owner Entity"].value_counts()
        out.append({"level": LOW, "title": f"مهام مفتوحة بلا متابعة منذ أكثر من 3 أيام ({len(stale)})",
                    "detail": "، ".join(f"{k}: {v}" for k, v in top.head(4).items()), "where": "من يعمل ماذا"})

    # 7. what disagrees in the data
    n = len(conflicts(dfs, today))
    if n:
        out.append({"level": LOW, "title": f"تعارضات في البيانات ({n})", "detail": "راجعها حتى لا تخرج العروض والملفات بأرقام مختلفة.", "where": "كشف التعارض"})
    order = {HIGH: 0, MID: 1, LOW: 2}
    return sorted(out, key=lambda x: order[x["level"]])


# ── what disagrees in the data ───────────────────────────────────────────────
def conflicts(dfs, today: date = None) -> list:
    """Records that contradict each other. Each item: kind, text, fix."""
    out = []
    add = lambda kind, text, fix: out.append({"kind": kind, "text": text, "fix": fix})
    cs, tg, tk, en = S.get(dfs, S.COUNTRIES), S.get(dfs, S.TARGETS), S.get(dfs, S.TASKS), S.get(dfs, S.ENGAGEMENTS)
    names = dict(zip(cs["Country"], cs["Country (AR)"]))
    ar = lambda c: _t(names.get(c)) or _t(c)

    # travel date: the readiness statement against the trips table
    trips = S.get(dfs, S.TRIPS)
    for c, d in zip(S.get(dfs, S.READY_TRIPS)["Country"], S.get(dfs, S.READY_TRIPS)["Travel Date"].map(F._d)):
        for _, t in trips.iterrows():
            if d and _t(c) and (_t(c) in _t(t["Countries"]) or ar(c) in _t(t["Countries"])):
                s = F._d(t["Start Date"])
                e = F._d(t["End Date"]) or s
                if s and not (s - timedelta(days=1) <= d <= e + timedelta(days=1)):
                    add("موعد الرحلة", f"{ar(c)}: جاهزية السفر تقول {d:%d/%m/%Y}، وجدول الرحلات يقول {s:%d/%m/%Y}.", "وحّد التاريخ في «جاهزية السفر» و«الرحلات».")

    # stored target counts against the table
    count = tg.groupby("Country").size().to_dict()
    for c, n in zip(cs["Country"], pd.to_numeric(cs["Targets"], errors="coerce")):
        if not pd.isna(n) and int(n) != int(count.get(c, 0)):
            add("عدد المستهدفين", f"{ar(c)}: المسجل في جدول الدول {int(n)}، والموجود فعلاً {int(count.get(c, 0))}.", "حدّث الرقم في «الدول والمراحل» أو راجع المستهدفين.")

    # the same entity twice
    key = tg["Entity"].map(S.norm)
    for k, g in tg[key.duplicated(keep=False) & (key != "")].groupby(key):
        where = sorted({ar(c) for c in g["Country"]})
        add("جهة مكررة", f"«{_t(g['Entity'].iloc[0])}» مسجلة أكثر من مرة ({len(g)}) في: {'، '.join(where)}.", "ادمج السجلين، وأبقِ المصدر الأول.")

    # a meeting status without a recorded meeting
    met = set(en["Entity Key"].dropna().astype(str)) | {S.norm(v) for v in en["Counterpart"]}
    for _, r in tg.iterrows():
        if _t(r["Status"]) in ("تم الاجتماع", "متابعة", "صفقة") and str(r["Target ID"]) not in met and S.norm(r["Entity"]) not in met:
            add("اجتماع غير مسجل", f"{_t(r['Entity'])} ({ar(r['Country'])}): الحالة «{_t(r['Status'])}» ولا اجتماع مسجل لها.", "سجّل الاجتماع، أو صحّح الحالة.")

    # top priority on a listed entity, or on one the compliance team refused
    for _, r in tg.iterrows():
        comp = _t(r["Compliance"])
        if _t(r["Priority"]) in ("A", "أ") and ("مدرج" in comp or comp == "غير مجاز"):
            add("أولوية وامتثال", f"{_t(r['Entity'])} ({ar(r['Country'])}): أولوية أ مع حالة امتثال «{comp[:40]}».", "راجع الأولوية بعد رأي الامتثال.")

    # an excluded country that is worked on without being a special file
    special = set(special_countries(dfs))
    for c, ph in zip(cs["Country"], cs["Phase"]):
        if "مستبعد" in _t(ph) and c not in special and count.get(c, 0):
            add("دولة مستبعدة", f"{ar(c)}: مستبعدة من الخطة ولها مستهدفون ({count[c]}).", "حدّدها «ملفاً خاصاً» في جدول الدول، أو راجع مرحلتها.")

    # tasks: dates and references
    eids = set(en["Engagement ID"].dropna().astype(str))
    for _, r in tk.iterrows():
        tid, done, status = _t(r["Task ID"]), F._d(r["Done On"]), _t(r["Status"])
        if status == "مكتملة" and done is None:
            add("مهمة", f"{tid}: مكتملة بلا تاريخ إنجاز.", "أدخل تاريخ الإنجاز.")
        if status != "مكتملة" and done is not None:
            add("مهمة", f"{tid}: لها تاريخ إنجاز وحالتها «{status}».", "صحّح الحالة أو احذف التاريخ.")
        if _t(r["Engagement ID"]) and _t(r["Engagement ID"]) not in eids:
            add("مهمة", f"{tid}: مرتبطة باجتماع غير موجود ({_t(r['Engagement ID'])}).", "اربطها بالاجتماع الصحيح.")
    return out


# ── intake of a company list ─────────────────────────────────────────────────
_HEADS = {"Entity": ("الجهة", "الشركة", "اسم الشركة", "company", "entity", "name"), "Sector": ("القطاع", "sector"),
          "Offer": ("ما يطرحه", "ما تطرحه", "العرض", "offer", "description", "الوصف", "النشاط"), "Note": ("ملاحظات", "ملاحظة", "note", "notes"),
          "Fast": ("مسار سريع", "fast track", "fast"), "Compliance": ("الامتثال", "compliance")}
LIST_COLS = ["Entity", "Sector", "Offer", "Note", "Fast", "Compliance"]


def parse_text(text: str) -> pd.DataFrame:
    """A pasted list: one company per line, as «Name. what it offers» or «Name: …» or «Name - …»."""
    rows = []
    for line in str(text or "").splitlines():
        line = re.sub(r"^[\s\-–•*\d.)]+", "", line).strip()
        if len(line) < 2:
            continue
        m = re.match(r"^(.{2,80}?)(?:\.\s+|:\s+|\s+[-–]\s+)(.+)$", line)
        name, offer = (m.group(1), m.group(2)) if m else (line, None)
        rows.append({"Entity": name.strip(" .:"), "Sector": None, "Offer": offer, "Note": None, "Fast": None, "Compliance": None})
    return pd.DataFrame(rows, columns=LIST_COLS)


def parse_list(raw: bytes, filename: str = "") -> pd.DataFrame:
    """A list in Excel or CSV with a header row; the columns are recognised by their Arabic or English names."""
    df = pd.read_csv(io.BytesIO(raw), dtype=object) if filename.lower().endswith(".csv") else pd.read_excel(io.BytesIO(raw), dtype=object)
    pick = {}
    for target, keys in _HEADS.items():
        for c in df.columns:
            if any(str(c).strip().lower().startswith(k) for k in keys) and c not in pick.values():
                pick[target] = c
                break
    if "Entity" not in pick:
        raise ValueError("لم أجد عمود اسم الشركة (الجهة أو الشركة أو Company)")
    out = pd.DataFrame({k: (df[pick[k]].map(S.clean) if k in pick else None) for k in LIST_COLS})
    return out[out["Entity"].map(lambda v: bool(_t(v)))].reset_index(drop=True)


# the standard tasks a new list opens: (task, carrying entity, priority, days until due)
INTAKE_TASKS = [
    ("فحص الامتثال والعقوبات والملكية لشركات القائمة ({n})", "الامتثال", "عالية", 2),
    ("تسمية القطاع المعني ومالك الفرصة لكل شركة في القائمة ({n})", "وكالة تطوير الاستثمار", "عالية", 3),
    ("إعداد بطاقة فرصة وفق النموذج لكل شركة في القائمة ({n})، بحوافزها القطاعية", "وكالة تطوير الاستثمار", "عالية", 5),
    ("استكمال بيانات التواصل والملكية والحجم لشركات القائمة من {source}", "الجانب النظير", "متوسطة", 3),
    ("إرسال طلبات اللقاءات الثنائية لشركات القائمة", TEAM, "متوسطة", 3),
    ("مراجعة بطاقات الشركات وإرسالها مع بطاقات الفرص لممثل الوزارة في اللقاءات", TEAM, "متوسطة", 6),
]


def intake(dfs, rows: pd.DataFrame, country: str, source: str, recommended_by: str = None, special: bool = False,
           today: date = None) -> dict:
    """Add the companies of a list as targets (a name already there is updated, not repeated) and open its tasks once."""
    today = today or date.today()
    tg = S.get(dfs, S.TARGETS)
    here = {S.norm(e): i for i, (e, c) in enumerate(zip(tg["Entity"], tg["Country"])) if c == country}
    new, added, updated = [], 0, 0
    for _, r in rows.iterrows():
        name = _t(r["Entity"])
        if not name:
            continue
        fields = {"Sector": S.clean(r.get("Sector")), "Opportunity": S.clean(r.get("Offer")), "Opportunity Source": source if S.clean(r.get("Offer")) else None,
                  "Compliance": S.clean(r.get("Compliance")), "Recommended By": recommended_by or None,
                  "Notes": " · ".join(x for x in (("مسار سريع" if _t(r.get("Fast")) in ("نعم", "yes", "Yes", "1", "True") else ""), _t(r.get("Note"))) if x) or None}
        i = here.get(S.norm(name))
        if i is not None:
            for k, v in fields.items():
                if v and not _t(tg.at[i, k]):
                    tg.at[i, k] = v
            tg.at[i, "Last Updated"] = today.strftime("%Y-%m-%d")
            updated += 1
            continue
        row = {c: None for c in tg.columns}
        row.update({"Country": country, "Entity": name, "Status": "لم يبدأ", "Contacted": "لا", "Entity Type": "شركة",
                    "Source File": source, "Last Updated": today.strftime("%Y-%m-%d"), **fields})
        if not row["Compliance"]:
            row["Compliance"] = COMPLIANCE[0]
        new.append(row)
        here[S.norm(name)] = -1
        added += 1
    if new:
        base = pd.concat([tg, pd.DataFrame(new)], ignore_index=True)
        for i in base.index[base["Target ID"].isna()]:
            base.at[i, "Target ID"] = S.next_id(base, "Target ID", "TG")
        tg = base
    S.put(dfs, S.TARGETS, tg)

    if special:
        cs = S.get(dfs, S.COUNTRIES)
        if "Special File" not in cs.columns:
            cs["Special File"] = None
        cs.loc[cs["Country"] == country, "Special File"] = SPECIAL
        S.put(dfs, S.COUNTRIES, cs)

    tk = S.get(dfs, S.TASKS)
    if "Owner Entity" not in tk.columns:
        tk["Owner Entity"] = None
    label = f"قائمة: {source}"
    opened = 0
    if added and not ((tk["Entity"].astype(str) == label) & (tk["Country"] == country)).any():
        for text, ent, pri, days in INTAKE_TASKS:
            row = {c: None for c in tk.columns}
            row.update({"Task ID": S.next_id(tk, "Task ID", "TK"), "Entity": label, "Country": country, "Task": text.format(n=added + updated, source=source),
                        "Owner Entity": ent, "Priority": pri, "Status": "مفتوحة", "Created": today.strftime("%Y-%m-%d"),
                        "Due Date": (today + timedelta(days=days)).strftime("%Y-%m-%d"), "Follow Type": "تنسيق داخلي مع فرق الوزارة" if ent != "الجانب النظير" else "متابعة النظير الخارجي"})
            tk = pd.concat([tk, pd.DataFrame([row])], ignore_index=True)
            opened += 1
        S.put(dfs, S.TASKS, tk)
    return {"added": added, "updated": updated, "tasks": opened}


# ── outputs of a list: the workbook for the team and the sector, and the company cards ──
OPP_FIELDS = ["اسم الفرصة", "الوصف والقطاع الفرعي", "حجم الاستثمار التقديري", "الموقع", "الحوافز القطاعية", "مالك الفرصة ونقطة الاتصال"]


def _of_country(dfs, country):
    tg = S.get(dfs, S.TARGETS)
    return tg[tg["Country"] == country]


def list_workbook(dfs, country: str) -> bytes:
    """The daily file of the country with two sheets added: compliance, and the opportunity fields the sector fills in."""
    from openpyxl import load_workbook
    from openpyxl.styles import Alignment, Border, Font, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation
    from modules.initiative import reports as R

    wb = load_workbook(io.BytesIO(R.daily_bytes(dfs, [country])))
    ws = wb["المتابعة اليومية"]
    hdr, title, sub = ws["A4"], ws["A1"], ws["A2"]
    side = Side(style="thin", color="BFBFBF")
    box = Border(left=side, right=side, top=side, bottom=side)
    t = _of_country(dfs, country)

    def sheet(name, heading, note, heads, widths, data, lists=None):
        s = wb.create_sheet(name)
        s.sheet_view.rightToLeft = True
        s.sheet_view.showGridLines = False
        s["A1"], s["A2"] = heading, note
        s["A1"].font, s["A2"].font = copy.copy(title.font), copy.copy(sub.font)
        for j, (h, w) in enumerate(zip(heads, widths), 1):
            c = s.cell(4, j, h)
            c.font, c.fill, c.border = copy.copy(hdr.font), copy.copy(hdr.fill), box
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True, readingOrder=2)
            s.column_dimensions[get_column_letter(j)].width = w
        for i, row in enumerate(data):
            for j, v in enumerate(row, 1):
                c = s.cell(5 + i, j, v)
                c.font, c.border = Font(name=ws["C5"].font.name, bold=j == 2), box
                c.alignment = Alignment(horizontal="center" if j == 1 else "right", vertical="center", wrap_text=True, readingOrder=2)
        for col, values in (lists or {}).items():
            dv = DataValidation(type="list", formula1='"' + ",".join(values) + '"', allow_blank=True)
            s.add_data_validation(dv)
            letter = get_column_letter(heads.index(col) + 1)
            dv.add(f"{letter}5:{letter}{len(data) + 60}")
        s.freeze_panes = "C5"

    sheet("الامتثال", "الامتثال والعقوبات", "يُعبَّأ رأي الامتثال الرسمي هنا · لا التزام ولا توقيع قبل الرأي",
          ["#", "الشركة", "القطاع", "الحالة الحالية", "رأي الامتثال الرسمي", "تاريخ الرأي", "ملاحظات"], [5, 34, 22, 34, 20, 14, 44],
          [[i, _t(r["Entity"]), _t(r["Sector"]), _t(r["Compliance"]), None, None, None] for i, (_, r) in enumerate(t.iterrows(), 1)],
          {"رأي الامتثال الرسمي": COMPLIANCE[2:]})
    sheet("الفرص للقطاع", "الفرص: يعبّئها القطاع المعني", "بطاقة فرصة لكل شركة وفق النموذج المعتمد · تُرسل إلى ضابط الاتصال",
          ["#", "الشركة", "القطاع", "ما يطرحه الجانب النظير", "القطاع المعني"] + OPP_FIELDS + ["حالة البطاقة"], [5, 34, 22, 44, 24, 30, 36, 20, 20, 30, 28, 16],
          [[i, _t(r["Entity"]), _t(r["Sector"]), _t(r["Opportunity"]), None] + [None] * len(OPP_FIELDS) + [None] for i, (_, r) in enumerate(t.iterrows(), 1)],
          {"حالة البطاقة": ["لم تبدأ", "قيد الإعداد", "جاهزة", "لا تنطبق"]})
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


CARD_MARK = "بطاقة شركة"


def _frames(slide):
    def walk(shapes):
        for sh in shapes:
            if sh.shape_type == 6:
                yield from walk(sh.shapes)
            elif sh.has_text_frame:
                yield sh
    yield from walk(slide.shapes)


def _title(slide) -> str:
    for sh in _frames(slide):
        text = sh.text_frame.text.strip()
        if text:
            return text
    return ""


def _set(par, *parts):
    """Write the parts into the paragraph's runs, keeping each run's look; spare runs are emptied."""
    runs = par.runs
    if not runs:
        return
    for r, text in zip(runs, parts):
        r.text = text
    for r in runs[len(parts):]:
        r.text = ""


def _labelled(par, label, value):
    """A bullet «label: value» whose label run is bold and whose value run is not."""
    runs = par.runs
    head = [r for r in runs[1:] if r.font.bold]
    tail = [r for r in runs[1:] if not r.font.bold]
    if not head or not tail:
        return _set(par, *([runs[0].text] if len(runs) > 1 else []), f"{label}: {value}")
    head[0].text, tail[0].text = f"{label}: ", value
    for r in head[1:] + tail[1:]:
        r.text = ""


def cards_pptx(dfs, country: str, base: bytes) -> bytes:
    """One card per company of the country, on the card slide of the uploaded deck (the slide whose title starts with
    «بطاقة شركة»). Columns of that slide are recognised by their headings, so the look stays the approved one."""
    from pptx import Presentation

    prs = Presentation(io.BytesIO(base))
    slides = list(prs.slides)
    cards = [s for s in slides if _title(s).startswith(CARD_MARK)]
    if not cards:
        raise ValueError("العرض المرفوع لا يحتوي صفحة عنوانها يبدأ بـ«بطاقة شركة»")
    tpl = cards[0]
    t = _of_country(dfs, country)
    if t.empty:
        raise ValueError("لا مستهدفين لهذه الدولة")
    names = dict(zip(S.get(dfs, S.COUNTRIES)["Country"], S.get(dfs, S.COUNTRIES)["Country (AR)"]))
    lst = prs.slides._sldIdLst
    old = [el for el in list(lst) if any(prs.part.related_part(el.rId) is s.part for s in cards)]
    first = old[0]
    made = []
    for n, (_, r) in enumerate(t.iterrows(), 1):
        s = prs.slides.add_slide(tpl.slide_layout)
        for sh in list(s.shapes):
            sh._element.getparent().remove(sh._element)
        for el in tpl.shapes._spTree:
            if el.tag.endswith("}sp") or el.tag.endswith("}grpSp") or el.tag.endswith("}cxnSp"):
                s.shapes._spTree.append(copy.deepcopy(el))
        _fill_card(s, r, n, len(t), _t(names.get(country)) or country)
        made.append(list(lst)[-1])
    for el in made:                                    # the new cards take the place of the old ones
        lst.remove(el)
    anchor = first
    for el in made:
        anchor.addnext(el)
        anchor = el
    for el in old:
        prs.part.drop_rel(el.rId)
        lst.remove(el)
    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


def _fill_card(slide, r, n, total, country_ar):
    comp = _t(r["Compliance"]) or COMPLIANCE[0]
    frames = list(_frames(slide))
    pars = lambda sh: [p for p in sh.text_frame.paragraphs if p.runs]
    boxes = [sh for sh in frames if len(pars(sh)) == 2 and len(pars(sh)[0].runs) == 1 and sh.width < slide.shapes[0].width / 3 and sh.height < 1300000]
    kpi = [(_t(r["Sector"]) or "يُستكمل", "القطاع"), (country_ar, "الدولة"), (_t(r["Entity Type"]) or "شركة", "نوع الجهة"), (_t(r["Status"]) or "لم يبدأ", "الحالة")]
    done_title = False
    for sh in frames:
        ps = pars(sh)
        if not ps:
            continue
        text = sh.text_frame.text.strip()
        if not done_title and text.startswith(CARD_MARK):
            _set(ps[0], f"{CARD_MARK} ({n} من {total}): {_t(r['Entity'])}" + (f" · {_t(r['Sector'])}" if _t(r["Sector"]) else ""))
            done_title = True
        elif text.startswith("الامتثال:"):
            _set(ps[0], "الامتثال: ", f"{comp}. رأي الامتثال الرسمي قبل أي التزام أو توقيع.")
        elif sh in boxes and kpi:
            v, lab = kpi.pop(0)
            _set(ps[0], v)
            _set(ps[1], lab)
        elif text.startswith("●") and "النشاط" in text:
            vals = [("النشاط", _t(r["Profile"]) or _t(r["Sector"]) or "يُستكمل"), ("جهة الاتصال", " · ".join(x for x in (_t(r["Contact Name"]), _t(r["Title"])) if x) or "يُستكمل"),
                    ("المصدر", _t(r["Source File"]) or "يُستكمل")]
            for p, (a, b) in zip(ps, vals):
                _labelled(p, a, b)
        elif "الملكية" in text and "الولايات المتحدة" in text:
            vals = [("حالة الامتثال", comp), ("موصى به من", _t(r["Recommended By"]) or "—"), ("ملاحظات", _t(r["Notes"])[:260] or "—")]
            _set(ps[0], "الامتثال والملاحظات")
            for p, (a, b) in zip(ps[1:], vals):
                _labelled(p, a, b)
            for p in ps[1 + len(vals):]:
                p._p.getparent().remove(p._p)
        elif "ما يطرحه" in text:
            vals = [("ما يطرحه الجانب النظير", _t(r["Opportunity"]) or "يُستكمل"), ("مصدر الفرصة", _t(r["Opportunity Source"]) or "يُستكمل")] + [(f, "…………………………") for f in OPP_FIELDS]
            for p, (a, b) in zip(ps, vals):
                _labelled(p, a, b)
        elif text.startswith("قبل اللقاء"):
            if len(ps) > 1:
                _set(ps[1], _t(r["Next Step"]) or "رأي الامتثال قبل أي التزام أو توقيع أو تحويل مالي")
        elif len(ps) == 1 and ps[0].runs[0].font.bold and ("امتثال" in text or text.startswith("أولوية")):
            _set(ps[0], comp[:40])                                  # the status tag of the card
        elif text.startswith("المصادر"):
            _set(ps[0], "المصدر: " + (_t(r["Source File"]) or "النظام") + f" · مُصدَّر من النظام في {S.today()}")
