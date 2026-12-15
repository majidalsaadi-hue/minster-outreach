# Reads the initiative's workbooks into the GI tables.
#
# Three kinds of workbook are recognised:
#   1. Master Target Tracker (sheets "Master list", "Countries", "6-month plan")
#   2. A daily tracking workbook per country or region (sheet "المتابعة اليومية",
#      with "مجالس الأعمال" and the government / multiplier sheet beside it)
#   3. The business councils list (sheet "قائمة المجالس")
#
# Loading is an upsert: a row that already exists keeps what was typed in the app
# (status, next step, notes…) and gains whatever the file adds. Nothing is deleted.

import io
import re

import pandas as pd

from modules.initiative import store as S
from modules.initiative import classify as K
from modules.initiative import followup as F
from modules.initiative import guide as G

# Arabic country names used in the daily sheets that differ from the Countries sheet.
_AR_ALIASES = {
    "تايلند": "Thailand", "تايلاند": "Thailand", "الفلبين": "Philippines", "فيتنام": "Vietnam",
    "كمبوديا": "Cambodia", "بروناي": "Brunei", "رومانيا": "Romania", "بيلاروسيا": "Belarus",
    "كازاخستان": "Kazakhstan", "أوزبكستان": "Uzbekistan", "أذربيجان": "Azerbaijan",
    "قيرغيزستان": "Kyrgyzstan", "قرغيزستان": "Kyrgyzstan", "تركمانستان": "Turkmenistan",
    "طاجيكستان": "Tajikistan",
}


# ── detection ────────────────────────────────────────────────────────────────

def _class_en(v):
    """The daily file shows the investor class in Arabic; the store keeps the English value."""
    from modules.initiative.reports import CLASS_EN
    return CLASS_EN.get(v, v)

def detect(sheet_names) -> list:
    """Which initiative workbook kinds the sheet names show (empty list: none)."""
    names = set(sheet_names)
    if G.detect(sheet_names):            # the follow-up file of tasks shares a sheet name with the daily tracker
        return ["gov"]
    kinds = []
    if "Master list" in names:
        kinds.append("master")
    if "المتابعة اليومية" in names or "متابعة الشركات" in names:
        kinds.append("daily")
    if "قائمة المجالس" in names:
        kinds.append("councils")
    if "الماستر" in names:
        kinds.append("master_v2")
    return kinds + F.detect(sheet_names)


def ingest(dfs: dict, raw_bytes: bytes) -> dict:
    """Load every recognised sheet of the workbook into dfs. Returns counts for the message."""
    xl = pd.ExcelFile(io.BytesIO(raw_bytes))
    kinds = detect(xl.sheet_names)
    report = {"kinds": kinds}
    if "gov" in kinds:
        report.update(G.ingest(dfs, raw_bytes))
        return report
    if "master" in kinds:
        report.update(_load_master(dfs, xl))
    if "councils" in kinds:
        report.update(_load_council_list(dfs, xl))
    if "master_v2" in kinds:
        report.update(_load_master_v2(dfs, xl))
    if "daily" in kinds:
        report.update(_load_daily(dfs, xl))
    if "followup" in kinds or "readiness" in kinds:
        report.update(F.ingest(dfs, raw_bytes))
    report["classified"] = classify_missing(dfs)
    return report


# ── helpers ──────────────────────────────────────────────────────────────────
def _country_map(dfs: dict) -> dict:
    m = dict(_AR_ALIASES)
    c = S.get(dfs, S.COUNTRIES)
    for _, r in c.iterrows():
        if r.get("Country (AR)") and r.get("Country"):
            m[str(r["Country (AR)"]).strip()] = str(r["Country"]).strip()
    return m


def _to_en(country, cmap: dict):
    c = S.clean(country)
    if not c:
        return None
    return cmap.get(c, c)


def _find_header(df: pd.DataFrame, must: str) -> int:
    for i in range(min(len(df), 40)):
        if must in [str(x).strip() for x in df.iloc[i].tolist()]:
            return i
    return -1


def _table(xl, sheet: str, must: str) -> pd.DataFrame:
    raw = xl.parse(sheet, header=None)
    h = _find_header(raw, must)
    if h < 0:
        return pd.DataFrame()
    df = raw.iloc[h + 1:].copy()
    df.columns = [str(x).strip() if x is not None and str(x) != "nan" else f"_c{i}" for i, x in enumerate(raw.iloc[h].tolist())]
    return df.dropna(how="all")


def _col(df: pd.DataFrame, startswith: str):
    for c in df.columns:
        if str(c).strip().startswith(startswith):
            return c
    return None


def _upsert(dfs: dict, table: str, rows: list, key_cols: list, keep_cols: list, id_col=None, id_prefix=None):
    """Merge rows (dicts) into a table by key. keep_cols: values typed in the app win over the file."""
    df = S.get(dfs, table)
    keyf = lambda r: tuple(S.norm(r.get(k)) for k in key_cols)
    index = {keyf(r): i for i, r in df.iterrows()}
    added = updated = 0
    new_rows = []
    for row in rows:
        k = keyf(row)
        if not all(k):
            continue
        if k in index:
            i = index[k]
            if i < 0:          # a duplicate inside the same file: the first row wins
                continue
            for c, v in row.items():
                if v is None or c not in df.columns:
                    continue
                cur = S.clean(df.at[i, c])
                if c in ("Target ID", "Stakeholder ID", "Council ID") and cur:
                    continue   # an ID already in the system never changes
                if c in ("Entity Type", "Type Source") and "Type Source" in df.columns \
                        and S.clean(df.at[i, "Type Source"]) == "تم التحقق":
                    continue   # a classification the team confirmed in the app stays
                if c in keep_cols and cur not in (None, "", "لم يبدأ", "لا", "لم يُحدَّد"):
                    continue
                df.at[i, c] = v
            updated += 1
        else:
            if id_col and not row.get(id_col):
                tmp = pd.concat([df, pd.DataFrame(new_rows)], ignore_index=True) if new_rows else df
                row[id_col] = S.next_id(tmp, id_col, id_prefix)
            new_rows.append(row)
            index[k] = -1
            added += 1
    if new_rows:
        df = pd.concat([df, pd.DataFrame(new_rows)], ignore_index=True)
    S.put(dfs, table, df)
    return added, updated


# ── 1. Master Target Tracker ─────────────────────────────────────────────────
_ROLE_TYPE = {
    "Government (G2G)": "جهة حكومية", "Support": "هيئة استثمار أو جهة داعمة",
    "Multiplier": "مضاعف", "Financial support": "بنك أو مكتب محاماة", "Focal point": "نقطة اتصال",
}
_KEEP_TARGET = ["Stage", "Status", "Contacted", "Available for Meeting", "Prior Meeting", "Opportunity",
                "Opportunity Source", "Opportunity Owner", "Interested", "Next Step", "Next Step Date",
                "RM", "Notes"]


def _load_master(dfs: dict, xl) -> dict:
    out = {}
    # Countries
    if "Countries" in xl.sheet_names:
        c = _table(xl, "Countries", "Country")
        rows = []
        for _, r in c.iterrows():
            name = S.clean(r.get("Country"))
            if not name or not S.clean(r.get("#")):
                continue
            rows.append({
                "Country": name, "Country (AR)": S.clean(r.get("الدولة")), "Continent": S.clean(r.get("Continent")),
                "Importance": S.clean(r.get("Importance (council rating)")), "Business Council": S.clean(r.get("Business council")),
                "Alternative Channel": S.clean(r.get("Alternative channel (no council)")), "Phase": S.clean(r.get("Phase")),
                "FDI Stock KSA 2025 (SAR m)": S.clean(r.get("FDI stock in KSA 2025 (SAR m)")),
                "Targets": S.clean(r.get("Targets")), "Primary Targets": S.clean(r.get("Primary targets (family / UHNW)")),
                "Note": S.clean(r.get("Note")),
            })
        a, u = _upsert(dfs, S.COUNTRIES, rows, ["Country"], keep_cols=[])
        out["countries"] = a + u

    # Targets and stakeholders
    m = xl.parse("Master list")
    targets, others = [], []
    for _, r in m.iterrows():
        role = S.clean(r.get("Role"))
        country = S.clean(r.get("Country"))
        entity = S.clean(r.get("Entity"))
        if not country or not entity:
            continue
        if role == "Target":
            targets.append({
                "Country": country, "Entity": entity, "Classification": S.clean(r.get("Classification")),
                "Priority": S.clean(r.get("Priority")), "Score": S.clean(r.get("Score")),
                "Relationship": S.clean(r.get("Existing relation (Minister office)")),
                "Stage": S.clean(r.get("Engagement stage")), "RM": S.clean(r.get("MISA RM")),
                "Contact Name": S.clean(r.get("Contact name")), "Title": S.clean(r.get("Title")),
                "Mobile": S.clean(r.get("Mobile")), "Email": S.clean(r.get("Email")),
                "Sector": S.clean(r.get("Sector")), "Saudi Priority Sector": S.clean(r.get("Saudi priority sector")),
                "Saudi Link": S.clean(r.get("Saudi counterpart / entry point")),
                "Wave": S.clean(r.get("Travel wave")), "Compliance": S.clean(r.get("Compliance screen")),
                "Last Updated": S.today(),
            })
        elif role in _ROLE_TYPE:
            others.append({
                "Country": country, "Entity": entity, "Representative": S.clean(r.get("Contact name")),
                "Title": S.clean(r.get("Title")), "Type": _ROLE_TYPE[role],
                "Email": S.clean(r.get("Email")), "Mobile": S.clean(r.get("Mobile")),
                "Note": S.clean(r.get("Existing relation (Minister office)")),
            })
    a, u = _upsert(dfs, S.TARGETS, targets, ["Country", "Entity"], _KEEP_TARGET, "Target ID", "TG")
    out["targets_added"], out["targets_updated"] = a, u
    a, u = _upsert(dfs, S.STAKEHOLDERS, others, ["Country", "Entity", "Representative"], keep_cols=["Note"])
    out["stakeholders"] = a + u

    # Trips from the 6-month plan
    if "6-month plan" in xl.sheet_names:
        p = _table(xl, "6-month plan", "Wave")
        rows = []
        for _, r in p.iterrows():
            wave = S.clean(r.get("Wave"))
            if not wave or not re.match(r"^(W\d|H2)", wave):
                if wave and wave.startswith("2."):
                    break
                continue
            rows.append({
                "Trip ID": wave.split("·")[0].strip(), "Phase": wave, "Window": S.clean(r.get("Window")),
                "Countries": S.clean(r.get("Countries")), "Planned Targets": S.clean(r.get("Targets")),
                "A-Priority": S.clean(r.get("A-priority")), "Existing Relationship": S.clean(r.get("With existing relationship")),
                "Quick Wins": S.clean(r.get("Quick wins (examples)")), "Calendar to Avoid": S.clean(r.get("Calendar to avoid")),
                "Status": "مخطط",
            })
        a, u = _upsert(dfs, S.TRIPS, rows, ["Trip ID"], keep_cols=["Status", "Lead", "Start Date", "End Date", "Notes", "Window"])
        out["trips"] = a + u
    return out


# ── 2. Daily tracking workbook ───────────────────────────────────────────────
def _load_daily(dfs: dict, xl) -> dict:
    out = {}
    cmap = _country_map(dfs)
    d = _table(xl, "المتابعة اليومية" if "المتابعة اليومية" in xl.sheet_names else "متابعة الشركات", "الجهة")
    for extra in ("القائمة النهائية", "قائمة في المملكة"):   # sections of the same file, same columns
        if extra in xl.sheet_names:
            d = pd.concat([_table(xl, extra, "الجهة"), d], ignore_index=True)
    tg0 = S.get(dfs, S.TARGETS)
    presence = {(S.norm(r["Country"]), S.norm(r["Entity"])): S.clean(r.get("KSA Presence")) for _, r in tg0.iterrows()}

    def _ksa(country, entity, answer):
        """«لديها مقر بالسعودية؟»: نعم keeps the stored detail (or sets نعم), لا clears it, blank changes nothing."""
        if answer == "نعم":
            cur = presence.get((S.norm(country), S.norm(entity)))
            return cur if cur and cur != "لا" else "نعم"
        return "" if answer == "لا" else None
    avail = _col(d, "متاح للاجتماع")
    pri = {"أ": "A", "ب": "B", "ج": "C"}
    rows = []
    for _, r in d.iterrows():
        country = _to_en(r.get("الدولة"), cmap)
        entity = S.clean(r.get("الجهة"))
        if not country or not entity:
            continue
        rows.append({
            "Country": country, "Entity": entity, "Classification": _class_en(S.clean(r.get("الفئة"))),
            "Priority": pri.get(S.clean(r.get("الأولوية")) or "", S.clean(r.get("الأولوية"))),
            "Contacted": S.clean(r.get("تم التواصل؟")), "Available for Meeting": S.clean(r.get(avail)) if avail else None,
            "Status": S.clean(r.get("الحالة")), "Prior Meeting": S.clean(r.get("اجتماع سابق")),
            "Opportunity": S.clean(r.get("الفرصة المعروضة")), "Opportunity Source": S.clean(r.get("مصدر الفرصة")),
            "Opportunity Owner": S.clean(r.get("مالك الفرصة")), "Interested": S.clean(r.get("مهتم بالفرصة؟")),
            "Next Step": S.clean(r.get("الخطوة القادمة")), "Next Step Date": S.clean(r.get("موعد الخطوة")),
            "RM": S.clean(r.get("مدير العلاقة")), "Contact Name": S.clean(r.get("جهة الاتصال")),
            "Title": S.clean(r.get("المنصب")), "Mobile": S.clean(r.get("الجوال")), "Email": S.clean(r.get("البريد")),
            "Sector": S.clean(r.get("القطاع")), "Last Updated": S.clean(r.get("آخر تحديث")) or S.today(),
            "Notes": S.clean(r.get("ملاحظات")),
            "Entity Type": S.clean(r.get("نوع الجهة")),
            "Journey Stage": (lambda v: v if v in S.JOURNEY else None)(S.clean(r.get("مرحلة رحلة المستثمر"))),
            "Residency Status": (lambda v: v if v in S.RESIDENCY else None)(S.clean(r.get("مهتم بالإقامة المميزة؟"))),
            "Challenges": S.clean(r.get("التحدي أو الفرصة")),
            "Recommended By": S.clean(r.get("موصى به من")),
            "KSA Presence": _ksa(country, entity, S.clean(r.get("لديها مقر بالسعودية؟"))),
        })
    # The daily sheet is where the team updates status, so its values win over older ones.
    a, u = _upsert(dfs, S.TARGETS, rows, ["Country", "Entity"], keep_cols=[], id_col="Target ID", id_prefix="TG")
    out["targets_added"], out["targets_updated"] = a, u
    main_country = pd.Series([r["Country"] for r in rows]).mode().iloc[0] if rows else None

    if "مجالس الأعمال" in xl.sheet_names:
        c = _table(xl, "مجالس الأعمال", "مجلس الأعمال")
        crow = []
        for _, r in c.iterrows():
            name = S.clean(r.get("مجلس الأعمال"))
            if not name:
                continue
            crow.append({
                "Council": name, "Country": _to_en(r.get("الدولة"), cmap), "Saudi Chair": S.clean(r.get(_col(c, "رئيس المجلس"))),
                "Chair Contact": S.clean(r.get("تواصل رئيس المجلس")), "Counterpart": S.clean(r.get("الجهة النظيرة")),
                "Counterpart Head": S.clean(r.get("رئيس الجهة النظيرة")), "Counterpart Contact": S.clean(r.get("تواصل النظير")),
                "Secretary": S.clean(r.get("أمين المجلس")), "Secretary Contact": S.clean(r.get("تواصل أمين المجلس")),
                "Rating": S.clean(r.get("تصنيف المجلس")), "Notes": S.clean(r.get("ملاحظات")),
            })
        a, u = _upsert(dfs, S.COUNCILS, crow, ["Council"], keep_cols=["Secretary", "Secretary Contact", "Notes"])
        out["councils"] = a + u

    if "متابعة الجهات الحكومية والمجالس" in xl.sheet_names:
        g = _table(xl, "متابعة الجهات الحكومية والمجالس", "الجهة")
        srow = []
        for _, r in g.iterrows():
            ent = S.clean(r.get("الجهة"))
            if not ent:
                continue
            kind = S.clean(r.get("النوع")) or ""
            note = " · ".join(x for x in (S.clean(r.get("الجانب")), S.clean(r.get("الحالة")),
                                          ("آخر اجتماع " + S.clean(r.get("تاريخ آخر اجتماع"))) if S.clean(r.get("تاريخ آخر اجتماع")) else None,
                                          ("المطلوب: " + S.clean(r.get("المطلوب منهم"))) if S.clean(r.get("المطلوب منهم")) else None,
                                          ("الخطوة القادمة: " + S.clean(r.get("الخطوة القادمة"))) if S.clean(r.get("الخطوة القادمة")) else None) if x)
            srow.append({"Country": _to_en(r.get("الدولة"), cmap) or main_country, "Entity": ent,
                         "Representative": S.clean(r.get("الشخص")) or "—", "Title": S.clean(r.get("المنصب")),
                         "Type": "جهة حكومية" if "حكوم" in kind else (kind or "جهة داعمة"),
                         "Entity Type": "جهة حكومية" if "حكوم" in kind else "غرفة أو مجلس أو جمعية",
                         "Mobile": S.clean(r.get("الجوال")), "Email": S.clean(r.get("البريد")), "Note": note or None})
        a, u = _upsert(dfs, S.STAKEHOLDERS, srow, ["Country", "Entity", "Representative"], keep_cols=["Note"])
        out["stakeholders"] = out.get("stakeholders", 0) + a + u
    if "سجل الأنشطة" in xl.sheet_names:
        out["meetings"] = _load_activity_log(dfs, _table(xl, "سجل الأنشطة", "التاريخ"), cmap, main_country)

    for sheet in xl.sheet_names:
        if sheet in ("الجهات الحكومية والداعمة", "المضاعفون والجهات"):
            g = _table(xl, sheet, "الجهة")
            srow = []
            for _, r in g.iterrows():
                ent = S.clean(r.get("الجهة"))
                if not ent:
                    continue
                srow.append({
                    "Country": _to_en(r.get("الدولة"), cmap) or main_country, "Entity": ent,
                    "Representative": S.clean(r.get("الممثل")) or "—", "Title": S.clean(r.get("المنصب")) or S.clean(r.get("المجال")),
                    "Type": S.clean(r.get("النوع")), "Email": S.clean(r.get("البريد")), "Note": S.clean(r.get("ملاحظة")),
                })
            a, u = _upsert(dfs, S.STAKEHOLDERS, srow, ["Country", "Entity", "Representative"], keep_cols=["Note"])
            out["stakeholders"] = out.get("stakeholders", 0) + a + u
    return out


# ── 3. Business councils list ────────────────────────────────────────────────
def _load_council_list(dfs: dict, xl) -> dict:
    c = _table(xl, "قائمة المجالس", "اسم المجلس")
    countries = S.get(dfs, S.COUNTRIES)
    by_council = {S.norm(r["Business Council"]): r["Country"] for _, r in countries.iterrows() if S.clean(r.get("Business Council"))}
    rows = []
    for _, r in c.iterrows():
        name = S.clean(r.get("اسم المجلس"))
        if not name:
            continue
        rows.append({
            "Council": name, "Country": by_council.get(S.norm(name)),
            "Saudi Chair": S.clean(r.get("رئيس المجلس من الجانب السعودي")), "Chair Contact": S.clean(r.get("رقم الجوال")),
            "Counterpart": S.clean(r.get("الجهة النظيرة")), "Counterpart Head": S.clean(r.get("رئيس الجهة النظيرة")),
            "Rating": S.clean(r.get("تصنيف المجلس")), "Email": S.clean(r.get("البريد الإلكتروني")),
        })
    a, u = _upsert(dfs, S.COUNCILS, rows, ["Council"], keep_cols=["Secretary", "Secretary Contact", "Notes", "Country"])
    return {"councils": a + u}


# ── 4. Consolidated Master Tracker (sheet «الماستر») ─────────────────────────
_STAKE_ROLES = {"جهة حكومية", "جهة داعمة", "مضاعف", "نقطة اتصال"}
_PRI = {"أ": "A", "ب": "B", "ج": "C"}


def _load_master_v2(dfs: dict, xl) -> dict:
    """The merged tracker. Adds and updates; never removes. Values typed in the app win
    for follow-up fields; classification fields come from the file unless marked «تم التحقق» in the app."""
    m = _table(xl, "الماستر", "المعرف")
    targets, others = [], []
    g = lambda r, c: S.clean(r.get(c))
    for _, r in m.iterrows():
        country, entity = g(r, "Country"), g(r, "الجهة")
        if not country or not entity:
            continue
        role = g(r, "الدور") or "مستهدف"
        mid = g(r, "المعرف") or ""
        common = {"Country": country, "Entity": entity, "Master ID": mid if mid.startswith("MT-") else None,
                  "In List": g(r, "ضمن القائمة (118)؟"), "Entity Type": g(r, "نوع الجهة")}
        if role in _STAKE_ROLES or str(g(r, "المعرف") or "").startswith("SH-") or role not in ("مستهدف", "دعم تمويلي", None, ""):
            others.append({**common, "Stakeholder ID": mid if mid.startswith("SH-") else None,
                           "Representative": g(r, "جهة الاتصال") or "—", "Title": g(r, "المنصب"),
                           "Type": role, "Email": g(r, "البريد"), "Mobile": g(r, "الجوال"), "Note": g(r, "ملاحظات")})
            continue
        targets.append({
            **common, "Target ID": mid if mid.startswith("TG-") else None, "Role": role, "Type Source": g(r, "مصدر التصنيف"),
            "Priority": _PRI.get(g(r, "الأولوية") or "", g(r, "الأولوية")), "Quick Win": g(r, "فوز سريع"),
            "Status": g(r, "الحالة"), "Contacted": g(r, "تم التواصل؟"), "Prior Meeting": g(r, "علاقة أو اجتماع سابق"),
            "Available for Meeting": g(r, "متاح للاجتماع"), "Opportunity": g(r, "الفرصة المعروضة") or g(r, "الفرصة أو التحدي"),
            "Opportunity Source": g(r, "مصدر الفرصة"), "Opportunity Owner": g(r, "مالك الفرصة"),
            "Interested": g(r, "مهتم بالفرصة؟"), "Premium Residency": g(r, "مهتم بالإقامة المميزة؟"),
            "Regional HQ": g(r, "نقل المقر الإقليمي؟"), "Next Step": g(r, "الخطوة القادمة"),
            "Next Step Date": g(r, "موعد الخطوة"), "RM": g(r, "مدير العلاقة"), "Contact Name": g(r, "جهة الاتصال"),
            "Title": g(r, "المنصب"), "Mobile": g(r, "الجوال"), "Email": g(r, "البريد"),
            "Other Contacts": g(r, "جهات اتصال أخرى"), "Sector": g(r, "القطاع"),
            "Saudi Priority Sector": g(r, "القطاع السعودي ذو الأولوية"),
            "Saudi Link": g(r, "الشريك السعودي أو نقطة الدخول"), "KSA Presence": g(r, "الحضور في المملكة"),
            "Indicative Ticket": g(r, "حجم الاستثمار التقديري"), "Notes": g(r, "ملاحظات"),
            "Source File": g(r, "الملف المصدر"), "Last Updated": g(r, "آخر تحديث") or S.today(),
            "Recommended By": g(r, "موصى به من"), "Compliance": g(r, "الامتثال"),
            "Journey Stage": (lambda v: v if v in S.JOURNEY else None)(g(r, "مرحلة رحلة المستثمر")),
            "Challenges": g(r, "التحديات"), "Residency Status": g(r, "الإقامة المميزة"),
        })
    keep = _KEEP_TARGET + ["Priority"]
    out = {}
    if "الدول (118)" in xl.sheet_names:          # the reference list in the first Master Tracker
        c = _table(xl, "الدول (118)", "Country")
        rows = [{"Country": S.clean(r.get("Country")), "Country (AR)": S.clean(r.get("الدولة")), "Continent": S.clean(r.get("القارة")),
                 "Phase": S.clean(r.get("مرحلة الدولة")), "Importance": S.clean(r.get("أهمية المجلس")),
                 "Business Council": S.clean(r.get("مجلس الأعمال"))} for _, r in c.iterrows() if S.clean(r.get("Country"))]
        a, u = _upsert(dfs, S.COUNTRIES, rows, ["Country"], keep_cols=["Country (AR)", "Business Council"])
        out["countries"] = a + u
    a, u = _upsert(dfs, S.TARGETS, targets, ["Country", "Entity"], keep, "Target ID", "TG")
    out.update({"targets_added": a, "targets_updated": u})
    a, u = _upsert(dfs, S.STAKEHOLDERS, others, ["Country", "Entity", "Representative"], keep_cols=["Note"])
    out["stakeholders"] = a + u
    from modules.initiative import entities as E
    E.ensure_ids(dfs)
    idmap = {}
    tg = {(S.norm(x["Country"]), S.norm(x["Entity"])): x["Target ID"] for _, x in S.get(dfs, S.TARGETS).iterrows()}
    sh = {(S.norm(x["Country"]), S.norm(x["Entity"])): x["Stakeholder ID"] for _, x in S.get(dfs, S.STAKEHOLDERS).iterrows()}
    for _, r in m.iterrows():
        mid = g(r, "المعرف") or ""
        k = (S.norm(g(r, "Country")), S.norm(g(r, "الجهة")))
        if mid.startswith("TG-") and k in tg:
            idmap[mid] = tg[k]
        elif mid.startswith("SH-") and k in sh:
            idmap[mid] = sh[k]
    out.update(_load_system_sheets(dfs, xl, idmap))
    return out


def _load_system_sheets(dfs: dict, xl, idmap: dict = None) -> dict:
    """The system tables carried inside an exported Master Tracker. Rows are matched by their content, not by
    the file's IDs, so a file made on another copy of the system never overwrites or mislinks anything here."""
    from modules.initiative.reports import SYSTEM_SHEETS
    spec = {  # table: (match on, id column, id prefix, columns holding entity keys, columns holding other IDs)
        S.COUNTRIES:   (["Country"], None, None, [], {}),
        S.COUNCILS:    (["Council"], "Council ID", "CO", [], {}),
        S.ENGAGEMENTS: (["Date", "Counterpart"], "Engagement ID", "EN", ["Entity Key"], {}),
        S.TASKS:       (["Task", "Entity"], "Task ID", "TK", ["Entity Key"], {"Engagement ID": S.ENGAGEMENTS}),
        S.OPPS:        (["Title", "City"], "Opportunity ID", "OP", [], {}),
        S.LINKS:       (["Opportunity ID", "Entity Key"], "Link ID", "LK", ["Entity Key"], {"Opportunity ID": S.OPPS}),
        S.RELATIONS:   (["Financier Key", "Company Key", "Relation"], "Relation ID", "RL", ["Financier Key", "Company Key"], {}),
    }
    idmap = dict(idmap or {})
    out = {}
    for table, (sheet, cols) in SYSTEM_SHEETS.items():
        if sheet not in xl.sheet_names:
            continue
        df = _table(xl, sheet, cols[0][1])
        if df.empty:
            df = _table(xl, sheet, cols[1][1])      # an older sheet without the ID column
        if df.empty:
            continue
        key_cols, id_col, prefix, ent_cols, ref_cols = spec[table]
        back = {ar: en for en, ar in cols}
        cmap = _country_map(dfs)
        rows, olds = [], []
        for _, r in df.iterrows():
            row = {back[c]: S.clean(v) for c, v in r.items() if c in back}
            if not row.get("Country") and S.clean(r.get("الدولة")) and table != S.COUNTRIES:
                row["Country"] = _to_en(r.get("الدولة"), cmap)
            for c in ent_cols:
                if row.get(c):
                    row[c] = idmap.get(row[c], row[c])
            for c, ref in ref_cols.items():
                if row.get(c):
                    row[c] = idmap.get((ref, row[c]), row[c])
            old = row.pop(id_col, None) if id_col else None
            if all(row.get(k) for k in key_cols):
                rows.append(row)
                olds.append(old)
        if table == S.COUNCILS:
            a, u = _upsert(dfs, table, rows, key_cols, keep_cols=["Secretary", "Secretary Contact", "Notes"], id_col=id_col, id_prefix=prefix)
        else:
            a, u = _upsert(dfs, table, rows, key_cols, keep_cols=[], id_col=id_col, id_prefix=prefix)
        out[sheet] = a + u
        if id_col:   # file ID → the ID this system uses for the same row
            cur = S.get(dfs, table)
            look = {tuple(S.norm(x[k]) for k in key_cols): x[id_col] for _, x in cur.iterrows()}
            for row, old in zip(rows, olds):
                new = look.get(tuple(S.norm(row.get(k)) for k in key_cols))
                if old and new:
                    idmap[(table, old)] = new
                    if table == S.COUNCILS:
                        idmap[old] = new
    return out


# ── classification of everything already in the system ───────────────────────
def _countries_en(dfs: dict) -> set:
    return {S.clean(c) for c in S.get(dfs, S.COUNTRIES)["Country"] if S.clean(c)}


def classify_missing(dfs: dict) -> int:
    """Fill «ضمن/خارج القائمة» and «نوع الجهة» where they are empty. Never overwrites a value."""
    inside = _countries_en(dfs)
    n = 0
    for table in (S.TARGETS, S.STAKEHOLDERS):
        df = S.get(dfs, table)
        for i, r in df.iterrows():
            if S.clean(r.get("Entity Type")) in S.FINANCIER_TYPES:
                if S.clean(r.get("In List")) != S.NOT_APPLICABLE:
                    df.at[i, "In List"] = S.NOT_APPLICABLE; n += 1
            elif inside and S.clean(r.get("In List")) in (None, S.NOT_APPLICABLE):
                df.at[i, "In List"] = K.in_list(S.clean(r.get("Country")), inside); n += 1
            if not S.clean(r.get("Entity Type")) and S.clean(r.get("Entity")):
                hint = "جهة حكومية" if S.clean(r.get("Type")) == "جهة حكومية" else ""
                typ, src = K.classify(S.clean(r["Entity"]), cls=S.clean(r.get("Classification")) or "", hint=hint)
                df.at[i, "Entity Type"] = typ
                if "Type Source" in df.columns and not S.clean(r.get("Type Source")):
                    df.at[i, "Type Source"] = src
                if typ in S.FINANCIER_TYPES:
                    df.at[i, "In List"] = S.NOT_APPLICABLE
                n += 1
        S.put(dfs, table, df)
    return n


def crm_investors(dfs: dict) -> pd.DataFrame:
    """The CRM's own Investor Master, read only, with country placement and entity type worked out."""
    inv = dfs.get("Investor Master")
    if inv is None or inv.empty:
        return pd.DataFrame()
    cmap = _country_map(dfs)
    inside = _countries_en(dfs)
    tg = S.get(dfs, S.TARGETS)
    linked = {(S.norm(c), S.norm(e)) for c, e in zip(tg["Country"], tg["Entity"])}
    rows = []
    for _, r in inv.iterrows():
        name = S.clean(r.get("Company Name"))
        if not name:
            continue
        en = _to_en(r.get("Country"), cmap) or ""
        typ, src = K.classify(name)
        rows.append({"Investor ID": S.clean(r.get("Investor ID")), "Company Name": name, "Country": en,
                     "In List": K.in_list(en, inside, typ) if inside else "", "Entity Type": typ, "Type Source": src,
                     "Sector": S.clean(r.get("Sector")), "RM": S.clean(r.get("Relationship Manager")),
                     "Journey Stage": S.clean(r.get("Journey Stage")),
                     "In Initiative": "نعم" if (S.norm(en), S.norm(name)) in linked else "لا"})
    return pd.DataFrame(rows)


def add_crm_investors(dfs: dict, ids: list) -> int:
    """Copy chosen CRM investors into the initiative targets (the Investor Master is not changed)."""
    v = crm_investors(dfs)
    v = v[v["Investor ID"].isin(ids)]
    inv = dfs["Investor Master"].set_index("Investor ID", drop=False)
    rows = []
    for _, r in v.iterrows():
        src = inv.loc[r["Investor ID"]]
        if isinstance(src, pd.DataFrame):
            src = src.iloc[0]
        rows.append({"Country": r["Country"], "Entity": r["Company Name"], "In List": r["In List"],
                     "Entity Type": r["Entity Type"], "Type Source": r["Type Source"], "Role": "مستهدف",
                     "Sector": r["Sector"], "RM": r["RM"], "Prior Meeting": "مستثمر قائم في النظام",
                     "Contact Name": S.clean(src.get("Key Contact Name")) or S.clean(src.get("Company Rep")),
                     "Title": S.clean(src.get("Key Contact Title")) or S.clean(src.get("Rep Position")),
                     "Email": S.clean(src.get("Rep Email")), "Mobile": S.clean(src.get("Rep Phone")),
                     "Status": "لم يبدأ", "Source File": "CRM · Investor Master " + r["Investor ID"],
                     "Last Updated": S.today()})
    a, _ = _upsert(dfs, S.TARGETS, rows, ["Country", "Entity"], _KEEP_TARGET + ["Priority"], "Target ID", "TG")
    return a


# ── activity log (سجل الأنشطة) → meetings ───────────────────────────────────
def _load_activity_log(dfs, log, cmap, main_country) -> int:
    en = S.get(dfs, S.ENGAGEMENTS)
    seen = {(S.clean(d), S.norm(c)) for d, c in zip(en["Date"], en["Counterpart"])}
    rows = []
    for _, r in log.iterrows():
        d = S.clean(r.get("التاريخ"))
        who = S.clean(r.get("الطرف الآخر (الاسم والصفة)")) or S.clean(r.get("المجلس"))
        if not d or not who or (d[:10], S.norm(who)) in seen:
            continue
        seen.add((d[:10], S.norm(who)))
        country = S.clean(r.get("الدولة")) or ""
        council = S.clean(r.get("المجلس")) or ""
        co = S.get(dfs, S.COUNCILS)
        hit = co[co["Council"].astype(str).map(S.norm) == S.norm(council.split("·")[0])]
        rows.append({"Entity Key": S.clean(hit.iloc[0]["Council ID"]) if len(hit) else None,
                     "Engagement ID": None, "Date": d[:10], "Type": "مجلس أعمال" if council else "أصحاب المصلحة",
                     "Country": _to_en(country.split("·")[0].strip(), cmap) or main_country, "Counterpart": who,
                     "Counterpart Role": S.clean(r.get("الجانب")), "Channel": None,
                     "Summary": " · ".join(x for x in (S.clean(r.get("المجلس")), S.clean(r.get("نوع النشاط"))) if x) or None,
                     "Next Steps": S.clean(r.get("المخرجات والخطوة القادمة")),
                     "Status": "مغلق" if S.clean(r.get("الحالة")) in ("منعقد", "تم", "مكتمل") else "مفتوح",
                     "Decisions": S.clean(r.get("ملاحظات")), "Source File": "سجل الأنشطة"})
    for row in rows:
        row["Engagement ID"] = S.next_id(en, "Engagement ID", "EN")
        en = pd.concat([en, pd.DataFrame([row])], ignore_index=True)
    S.put(dfs, S.ENGAGEMENTS, en)
    return len(rows)


# ── approved minutes («وقائع» Word) → meeting + tasks ────────────────────────
_AR_MONTHS = {m: i for i, m in enumerate(["يناير", "فبراير", "مارس", "أبريل", "مايو", "يونيو", "يوليو", "أغسطس",
                                          "سبتمبر", "أكتوبر", "نوفمبر", "ديسمبر"], 1)}


def parse_minutes(data: bytes) -> dict:
    """Read a minutes file in the approved template back into its parts."""
    from docx import Document

    def cells(row):
        out, seen = [], set()
        for c in row.cells:
            if id(c._tc) not in seen:
                seen.add(id(c._tc))
                out.append(c.text.strip())
        return out
    d = Document(io.BytesIO(data))
    T = d.tables
    meta = cells(T[0].rows[1]) + ["", "", "", ""]
    points = [p.text.strip() for p in T[1].rows[0].cells[0].paragraphs if p.text.strip()]
    tasks = [cells(r)[1:5] for r in list(T[2].rows)[1:] if len(cells(r)) > 1 and cells(r)[1]]
    att = [cells(r)[1:3] for r in list(T[3].rows)[1:] if len(cells(r)) > 1 and cells(r)[1]]
    m = re.search(r"(\d{1,2})\s+(\S+)\s+(\d{4})", meta[3])
    iso = f"{m.group(3)}-{_AR_MONTHS.get(m.group(2), 1):02d}-{int(m.group(1)):02d}" if m and m.group(2) in _AR_MONTHS else None
    return {"title": meta[0], "location": meta[1], "day": meta[2], "date": meta[3], "date_iso": iso,
            "points": points, "tasks": tasks, "attendees": att}


def ingest_minutes(dfs: dict, data: bytes, name: str, entity_key=None, kept=None) -> dict:
    """Log approved minutes as a meeting on the entity card, and their actions as tasks. Skips a file already loaded."""
    from modules.initiative import entities as E
    spec = parse_minutes(data)
    en = S.get(dfs, S.ENGAGEMENTS)
    if ((en["Source File"] == name) | (en["Minutes File"] == kept)).any() if kept else (en["Source File"] == name).any():
        return {"meetings": 0, "tasks": 0}
    ents = E.frame(dfs)
    if not entity_key:
        title = S.norm(spec["title"])
        best = None
        for _, r in ents[ents["Group"] == "council"].iterrows():
            n = S.norm(r["Name"])
            if n and n in title:
                best = r["Key"] if best is None or len(n) > len(S.norm(ents.set_index("Key").at[best, "Name"])) else best
        if best is None and "مجلس الأعمال" in spec["title"]:   # «مجلس الأعمال الكازاخي السعودي» → the Kazakh council, by the adjective's stem
            from modules.initiative.decks import _adjective
            for _, r in ents[ents["Group"] == "council"].iterrows():
                stem = _adjective(r["Name"])[:5]
                if len(stem) >= 4 and stem in spec["title"] and S.clean(r["Name"]).startswith("مجلس الأعمال السعودي"):
                    best = r["Key"]
                    break
        entity_key = best
    table, idx, r = E.record(dfs, entity_key) if entity_key else (None, None, None)
    name_ = (S.clean(r.get("Council")) or S.clean(r.get("Entity"))) if r is not None else spec["title"]
    country = S.clean(r.get("Country")) if r is not None else None
    eid = S.next_id(en, "Engagement ID", "EN")
    row = {c: None for c in en.columns}
    row.update({"Engagement ID": eid, "Date": spec["date_iso"] or S.today(),
                "Type": "مجلس أعمال" if table == S.COUNCILS else "أصحاب المصلحة", "Country": country, "Counterpart": name_,
                "Entity Key": entity_key, "Linked Target": entity_key if table == S.TARGETS else None,
                "Channel": "افتراضي" if "افتراض" in spec["location"] else "حضوري",
                "MISA Attendees": "، ".join(a[0] for a in spec["attendees"]) or None,
                "Summary": spec["title"], "Decisions": "\n".join(spec["points"]) or None,
                "Next Steps": "\n".join(t[0] for t in spec["tasks"]) or None,
                "Status": "مفتوح" if spec["tasks"] else "مغلق", "Minutes File": kept, "Source File": name})
    S.put(dfs, S.ENGAGEMENTS, pd.concat([en, pd.DataFrame([row])], ignore_index=True))
    tk = S.get(dfs, S.TASKS)
    new = []
    for t_ in spec["tasks"]:
        t_ = (list(t_) + ["", "", "", ""])[:4]
        new.append({"Task ID": None, "Entity Key": entity_key, "Entity": name_, "Country": country, "Task": t_[0],
                    "Owner": t_[1] or None, "Priority": {"مهم جداً": "عالية", "مهم": "متوسطة"}.get(t_[2], t_[2] or None),
                    "Due Date": t_[3] if re.match(r"\d{4}-\d{2}-\d{2}$", t_[3] or "") else None,
                    "Notes": None if re.match(r"\d{4}-\d{2}-\d{2}$", t_[3] or "") else (("الموعد: " + t_[3]) if t_[3] else None),
                    "Status": "مفتوحة", "Engagement ID": eid, "Created": S.today()})
    for n in new:
        n["Task ID"] = S.next_id(tk, "Task ID", "TK")
        tk = pd.concat([tk, pd.DataFrame([n])], ignore_index=True)
    S.put(dfs, S.TASKS, tk)
    return {"meetings": 1, "tasks": len(new), "entity": entity_key, "engagement": eid}
