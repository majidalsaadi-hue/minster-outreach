# One view of every party the initiative deals with: targets, government and support
# entities, and business councils. Drives the entity cards (country → group → sector → card).

from datetime import date

import pandas as pd

from modules.initiative import store as S

# (key, Arabic, English, icon, entity types)
GROUPS = [
    ("gov",       "جهات حكومية",          "Government",            "🏛️", ["جهة حكومية"]),
    ("company",   "شركات",                "Companies",             "🏢", ["شركة", "شركة عائلية"]),
    ("investor",  "مستثمرون وصناديق",     "Investors & funds",     "💼", ["صندوق سيادي", "صندوق خاص"]),
    ("family",    "مكاتب عائلية",          "Family offices",        "👪", ["مكتب عائلي"]),
    ("financier", "ممولون",               "Financiers",            "🏦", ["بنك", "جهة تمويل تنموية"]),
    ("council",   "مجالس أعمال وغرف",     "Councils & chambers",   "🤝", ["غرفة أو مجلس أو جمعية"]),
    ("other",     "أخرى",                 "Other",                 "▫️", ["أخرى"]),
]
GROUP = {g[0]: g for g in GROUPS}
PRIVATE = {"company", "investor", "family"}   # these get the sector step
_TYPE_GROUP = {t: g[0] for g in GROUPS for t in g[4]}

# Sector buckets: Arabic label, icon, keywords (lower case, English and Arabic)
SECTORS = [
    ("الطاقة",                   "⚡", ["energy", "oil", "gas", "petrol", "fuel", "refin", "power", "electric", "nuclear",
                                         "renewable", "solar", "bioenergy", "الطاقة", "نفط", "كهرباء"]),
    ("التعدين والمعادن",          "⛏️", ["mining", "metal", "steel", "copper", "lithium", "niobium", "gold", "phosphat",
                                         "aluminium", "aluminum", "تعدين", "معادن"]),
    ("الصناعة والتصنيع",          "🏭", ["industrial", "manufactur", "cement", "chemical", "petrochemical", "automotive",
                                         "auto", "pulp", "paper", "textile", "plastic", "الصناعة", "الكيماويات", "تصنيع"]),
    ("الزراعة والأغذية",          "🌾", ["agri", "food", "beverage", "fertili", "dairy", "fish", "forestry", "الزراعة",
                                         "الغذائية", "أغذية"]),
    ("العقار والبناء",            "🏗️", ["real estate", "construction", "infrastructure", "property", "engineering",
                                         "العقار", "البناء", "تشييد"]),
    ("السياحة والضيافة",          "🏨", ["tourism", "hospitality", "hotel", "entertainment", "sport", "leisure",
                                         "السياحة", "الضيافة"]),
    ("الخدمات المالية",           "💰", ["financ", "bank", "invest", "fund", "fintech", "insurance", "capital", "asset",
                                         "المالية", "مصرف", "بنك"]),
    ("التقنية والاتصالات",        "💻", ["ict", "tech", "telecom", "digital", "data", "software", "e-commerce", "artificial intelligence",
                                         "التقنية", "الاتصالات"]),
    ("الصحة والأدوية",            "🩺", ["health", "pharma", "biotech", "medical", "life science", "hospital",
                                         "الصحة", "أدوية"]),
    ("النقل واللوجستيات",         "🚚", ["transport", "logistic", "maritime", "shipping", "port", "rail", "airport",
                                         "aviation", "النقل", "اللوجستي"]),
    ("الطيران والدفاع",           "✈️", ["aerospace", "defen", "space", "الدفاع", "الطيران"]),
    ("التجزئة والاستهلاك",        "🛍️", ["retail", "consumer", "restaurant", "distribution", "التجزئة"]),
    ("الخدمات المهنية والتعليم",   "🎓", ["consult", "law", "legal", "education", "marketing", "public affairs",
                                         "think", "professional", "خدمات مهنية", "تعليم"]),
    ("متعدد القطاعات",            "🧩", ["multi", "conglomerate", "diversified", "holding"]),
]
UNKNOWN_SECTOR = ("غير محدد", "❔")
SECTOR_ICON = {s[0]: s[1] for s in SECTORS} | {UNKNOWN_SECTOR[0]: UNKNOWN_SECTOR[1]}


def sector_bucket(text) -> str:
    t = (S.clean(text) or "").lower()
    if not t or t in ("not identified", "لم يُحدَّد", "غير محدد"):
        return UNKNOWN_SECTOR[0]
    for label, _, keys in SECTORS:
        if any(k in t for k in keys):
            return label
    return UNKNOWN_SECTOR[0]


def group_of(entity_type, fallback="other") -> str:
    return _TYPE_GROUP.get(S.clean(entity_type) or "", fallback)


def ensure_ids(dfs: dict) -> None:
    """Give stakeholders and councils stable IDs so cards, tasks and links can point at them."""
    for table, col, prefix in ((S.STAKEHOLDERS, "Stakeholder ID", "SH"), (S.COUNCILS, "Council ID", "CO")):
        df = S.get(dfs, table)
        changed = False
        for i in df.index:
            if not S.clean(df.at[i, col]):
                df.at[i, col] = S.next_id(df, col, prefix)
                changed = True
        if changed:
            S.put(dfs, table, df)


def frame(dfs: dict) -> pd.DataFrame:
    """Every entity as one row: Key, Name, Country, Group, Type, Sector, Table."""
    ensure_ids(dfs)
    rows = []
    for _, r in S.get(dfs, S.TARGETS).iterrows():
        et = S.clean(r.get("Entity Type")) or "شركة"
        rows.append({"Key": r["Target ID"], "Name": S.clean(r["Entity"]), "Country": S.clean(r["Country"]),
                     "Group": group_of(et, "company"), "Type": et, "Sector": sector_bucket(r.get("Sector")),
                     "Table": S.TARGETS, "Priority": S.clean(r.get("Priority")), "Status": S.clean(r.get("Status"))})
    for _, r in S.get(dfs, S.STAKEHOLDERS).iterrows():
        et = S.clean(r.get("Entity Type"))
        kind = S.clean(r.get("Type")) or ""
        g = group_of(et, "") or ("gov" if "حكوم" in kind else "council")
        rows.append({"Key": r["Stakeholder ID"], "Name": S.clean(r["Entity"]), "Country": S.clean(r["Country"]),
                     "Group": g, "Type": et or kind, "Sector": sector_bucket(r.get("Sector")),
                     "Table": S.STAKEHOLDERS, "Priority": None, "Status": None})
    for _, r in S.get(dfs, S.COUNCILS).iterrows():
        rows.append({"Key": r["Council ID"], "Name": S.clean(r["Council"]), "Country": S.clean(r["Country"]),
                     "Group": "council", "Type": "مجلس أعمال", "Sector": UNKNOWN_SECTOR[0],
                     "Table": S.COUNCILS, "Priority": None, "Status": None})
    f = pd.DataFrame(rows, columns=["Key", "Name", "Country", "Group", "Type", "Sector", "Table", "Priority", "Status"])
    return f[f["Name"].notna() & f["Country"].notna()]


def record(dfs: dict, key: str):
    """(table, index, row) of an entity by its key."""
    for table, col in ((S.TARGETS, "Target ID"), (S.STAKEHOLDERS, "Stakeholder ID"), (S.COUNCILS, "Council ID")):
        df = S.get(dfs, table)
        hit = df.index[df[col] == key]
        if len(hit):
            return table, hit[0], df.loc[hit[0]]
    return None, None, None


def _late(due, status) -> bool:
    d = pd.to_datetime(due, errors="coerce")
    return bool(pd.notna(d) and d.date() < date.today() and status not in ("مكتملة", "مغلق"))


def meetings(dfs: dict, key: str, name: str = "") -> pd.DataFrame:
    en = S.get(dfs, S.ENGAGEMENTS)
    m = (en["Entity Key"] == key) | (en["Linked Target"] == key)
    if name:
        m |= en["Counterpart"].astype(str).map(S.norm) == S.norm(name)
    return en[m].sort_values("Date", ascending=False)


def tasks(dfs: dict, key: str) -> pd.DataFrame:
    t = S.get(dfs, S.TASKS)
    t = t[t["Entity Key"] == key].copy()
    t["Late"] = [_late(d, s) for d, s in zip(t["Due Date"], t["Status"])]
    return t


def links(dfs: dict, key: str) -> pd.DataFrame:
    lk = S.get(dfs, S.LINKS)
    lk = lk[lk["Entity Key"] == key]
    op = S.get(dfs, S.OPPS)[["Opportunity ID", "Title", "City", "Value (USD m)", "Sector", "Opportunity Type"]]
    return lk.merge(op, on="Opportunity ID", how="left")


def relations(dfs: dict, financier_key: str) -> pd.DataFrame:
    r = S.get(dfs, S.RELATIONS)
    return r[r["Financier Key"] == financier_key]


def is_late(row) -> bool:
    """A target whose next step date has passed."""
    return _late(row.get("Next Step Date"), "مغلق" if row.get("Status") in ("صفقة",) else "")


def late_counts(dfs: dict) -> dict:
    """Entity key → number of overdue tasks (plus a passed next-step date on targets)."""
    out = {}
    t = S.get(dfs, S.TASKS)
    for k, d, s in zip(t["Entity Key"], t["Due Date"], t["Status"]):
        if S.clean(k) and _late(d, s):
            out[k] = out.get(k, 0) + 1
    for _, r in S.get(dfs, S.TARGETS).iterrows():
        if is_late(r):
            out[r["Target ID"]] = out.get(r["Target ID"], 0) + 1
    return out


# ── investor journey ─────────────────────────────────────────────────────────
_STATUS_STAGE = {"مهتم": 1, "اجتماع مؤكد": 1, "تم الاجتماع": 1, "متابعة": 1, "صفقة": 6}


def migrate(dfs: dict) -> None:
    """Move stage names saved before the journey was adopted onto the journey."""
    lk = S.get(dfs, S.LINKS)
    changed = False
    for i in lk.index:
        old = S.clean(lk.at[i, "Stage"])
        if old in S.OLD_STAGE:
            if old == "لم تناسبه" and not S.clean(lk.at[i, "Fit"]):
                lk.at[i, "Fit"] = "لم تناسبه"
            lk.at[i, "Stage"] = S.OLD_STAGE[old]
            changed = True
    if changed:
        S.put(dfs, S.LINKS, lk)


def journey(dfs: dict) -> dict:
    """Entity key → journey stage index (0-6), or -1 when the investor has not been introduced yet.
    The furthest of: the stage set on the card, the stages of its opportunity links, and what its status implies."""
    out = {}
    for _, r in S.get(dfs, S.TARGETS).iterrows():
        k, i = r["Target ID"], -1
        js = S.clean(r.get("Journey Stage"))
        if js in S.JOURNEY:
            i = S.JOURNEY.index(js)
        if S.clean(r.get("Contacted")) == "نعم":
            i = max(i, 0)
        i = max(i, _STATUS_STAGE.get(S.clean(r.get("Status")) or "", -1))
        out[k] = i
    for _, l in S.get(dfs, S.LINKS).iterrows():
        st_ = S.clean(l["Stage"])
        if st_ in S.JOURNEY:
            out[l["Entity Key"]] = max(out.get(l["Entity Key"], -1), S.JOURNEY.index(st_))
    return out


def funnel(stages: list) -> list:
    """How many reached each journey stage (cumulative), from a list of stage indexes."""
    return [sum(1 for s in stages if s >= i) for i in range(len(S.JOURNEY))]


INVESTOR_GROUPS = {"company", "investor", "family"}


def summary(dfs: dict, countries=None) -> dict:
    """The numbers every report uses, for all countries or a list of them."""
    f = frame(dfs)
    if countries:
        f = f[f["Country"].isin(countries)]
    inv = f[f["Group"].isin(INVESTOR_GROUPS) & (f["Table"] == S.TARGETS)]
    j = journey(dfs)
    stages = [j.get(k, -1) for k in inv["Key"]]
    lk = S.get(dfs, S.LINKS)
    lk = lk[lk["Entity Key"].isin(f["Key"])]
    matched = inv["Key"].isin(lk["Entity Key"]).sum()
    tg = S.get(dfs, S.TARGETS).set_index("Target ID")
    chal = sum(1 for k in inv["Key"] if k in tg.index and S.clean(tg.at[k, "Challenges"]))
    en = S.get(dfs, S.ENGAGEMENTS)
    if countries:
        en = en[en["Country"].isin(countries)]
    tk = S.get(dfs, S.TASKS)
    if countries:
        tk = tk[tk["Country"].isin(countries)]
    late = sum(_late(d, s) for d, s in zip(tk["Due Date"], tk["Status"]))
    return {
        "countries": int(f["Country"].nunique()), "entities": int(len(f)), "investors": int(len(inv)),
        "financiers": int((f["Group"] == "financier").sum()), "government": int((f["Group"] == "gov").sum()),
        "councils": int((f["Group"] == "council").sum()),
        "opportunities": int(lk["Opportunity ID"].nunique()), "links": int(len(lk)),
        "matched": int(matched), "matchmaking": (matched / len(inv) * 100) if len(inv) else 0.0,
        "funnel": funnel(stages), "challenges": int(chal), "meetings": int(len(en)),
        "tasks_open": int((tk["Status"] != "مكتملة").sum()), "tasks_late": int(late),
        "priority_a": int((inv["Priority"] == "A").sum()),
    }
