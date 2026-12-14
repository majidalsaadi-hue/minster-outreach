# Growing Investment from Targeted Countries (تنمية الاستثمارات من الدول المستهدفة)
# Table names, columns and small helpers shared by the loader, the pages and the reports.
#
# Every table lives in st.session_state["dfs"] beside the CRM sheets, so the existing
# auto-save (modules/persistence.py) keeps it between sessions with no extra work.

from datetime import date
import re

import pandas as pd

COUNTRIES    = "GI Countries"
TARGETS      = "GI Targets"
STAKEHOLDERS = "GI Stakeholders"
COUNCILS     = "GI Councils"
TRIPS        = "GI Trips"
ENGAGEMENTS  = "GI Engagements"
OPPS         = "GI Opportunities"
LINKS        = "GI Opportunity Links"
TASKS        = "GI Tasks"
RELATIONS    = "GI Relations"
# weekly follow-up of the initiative and the travel-readiness statement (modules/initiative/followup.py)
MILESTONES   = "GI Milestones"
KPIS         = "GI KPIs"
KPI_VALUES   = "GI KPI Values"
WEEKLOG      = "GI Weekly Log"
READY_TRIPS  = "GI Readiness Countries"
READINESS    = "GI Readiness"
STEPS        = "GI Country Steps"

ALL_TABLES = [COUNTRIES, TARGETS, STAKEHOLDERS, COUNCILS, TRIPS, ENGAGEMENTS, OPPS, LINKS, TASKS, RELATIONS,
              MILESTONES, KPIS, KPI_VALUES, WEEKLOG, READY_TRIPS, READINESS, STEPS]

COLUMNS = {
    COUNTRIES: [
        "Country", "Country (AR)", "Continent", "Importance", "Business Council",
        "Alternative Channel", "Phase", "FDI Stock KSA 2025 (SAR m)", "Targets",
        "Primary Targets", "Note",
        "Special File",            # set for a country handled outside the phases (see smart.py)
    ],
    TARGETS: [
        "Target ID", "Country", "Entity", "Classification", "Priority", "Score",
        "Relationship", "Stage", "Status", "Contacted", "Available for Meeting",
        "Prior Meeting", "Opportunity", "Opportunity Source", "Opportunity Owner",
        "Interested", "Next Step", "Next Step Date", "RM", "Contact Name", "Title",
        "Mobile", "Email", "Sector", "Saudi Priority Sector", "Saudi Link",
        "Wave", "Compliance", "Last Updated", "Notes",
        # added with the consolidated Master Tracker
        "Master ID", "In List", "Entity Type", "Type Source", "Role", "Quick Win", "Other Contacts",
        "KSA Presence", "Indicative Ticket", "Premium Residency", "Regional HQ", "Source File",
        # entity card
        "Challenges", "Residency Status", "Residency Notes", "Profile", "Journey Stage",
        # who recommended the target (the source stays where the target first came from)
        "Recommended By",
    ],
    STAKEHOLDERS: [
        "Country", "Entity", "Representative", "Title", "Type", "Email", "Mobile", "Note",
        "Master ID", "In List", "Entity Type",
        "Stakeholder ID", "Liaison Officer", "Liaison Contact", "Sector", "Profile",
    ],
    COUNCILS: [
        "Council", "Country", "Saudi Chair", "Chair Contact", "Counterpart",
        "Counterpart Head", "Counterpart Contact", "Secretary", "Secretary Contact",
        "Rating", "Email", "Notes", "Council ID",
    ],
    TRIPS: [
        "Trip ID", "Phase", "Window", "Start Date", "End Date", "Countries",
        "Status", "Lead", "Planned Targets", "A-Priority", "Existing Relationship",
        "Quick Wins", "Calendar to Avoid", "Notes",
    ],
    ENGAGEMENTS: [
        "Engagement ID", "Date", "Type", "Country", "Counterpart", "Counterpart Role",
        "Trip ID", "Linked Target", "Channel", "MISA Attendees", "Other Attendees",
        "Summary", "Decisions", "Next Steps", "Owner", "Due Date", "Status",
        "Entity Key", "Minutes File", "Source File",
    ],
    OPPS: [
        "Opportunity ID", "Title", "City", "Region", "Value (USD m)", "Opportunity Type", "Source", "Sector",
        "Owner Entity", "Owner Contact", "Sector Incentives", "Investor Incentives", "Offtaker",
        "Expected Return", "Payback", "Land / Site", "Status", "Summary", "Key Facts", "Source File",
        "Created", "Last Updated",
    ],
    LINKS: [
        "Link ID", "Opportunity ID", "Entity Key", "Entity", "Country", "Role", "Stage", "Presented On",
        "Fit", "Financing Amount (USD m)", "Financing Share %", "Notes", "Last Updated",
    ],
    TASKS: [
        "Task ID", "Entity Key", "Entity", "Country", "Task", "Owner", "Priority", "Due Date", "Status",
        "Engagement ID", "Created", "Done On", "Notes",
        "Follow Type", "Concerned", "Follow Owner", "Last Follow-up", "Follow Result", "Next Step", "Received Count",
        "Owner Entity",            # the agency, authority or team that carries the task out
    ],
    RELATIONS: [
        "Relation ID", "Financier Key", "Financier", "Company Key", "Company", "Relation", "Notes",
    ],
    MILESTONES: [
        "Milestone ID", "Track", "Milestone", "Journey Step", "Owner", "Role", "Status", "Current",
        "Next Step", "Waiting On", "Due Date", "Last Updated", "Notes",
    ],
    KPIS: ["KPI", "Track", "Target"],
    KPI_VALUES: ["KPI", "Week Start", "Value"],
    WEEKLOG: ["Week", "Date", "Milestone ID", "Milestone", "Status", "Update", "Next Step"],
    READY_TRIPS: ["Country", "Travel Date", "Notes"],
    STEPS: ["Country", "Step", "Status", "Note", "Updated"],
    READINESS: [
        "Country", "No", "Section", "Item", "Status", "Detail", "Owner", "Lead Days",
        "Linked Milestone", "Notes",
    ],
}

# The engagement stages of the operating model (Master Target Tracker, "6-month plan").
STAGES = [
    "1. Country selected",
    "2. Sectors mapped",
    "3. Opportunities shortlisted (PIF / offtaker / PPP / sector)",
    "4. RM contacted – interest & meeting agreed",
    "5. Multipliers, council, IPA & ambassadors informed",
    "6. Government & opportunity owners engaged",
    "7. Sector representatives linked (MISA / SIPA)",
    "8. Package designed (opportunity + incentives + services)",
    "9. Trip arranged – meeting held",
    "10. Outcomes documented – follow-up to close",
    "Deal closed",
]

# Status values of the daily tracking sheets.
STATUSES = ["لم يبدأ", "مهتم", "اجتماع مؤكد", "تم الاجتماع", "متابعة", "صفقة", "غير مهتم", "متوقف (امتثال)"]
YES_NO = ["نعم", "جارٍ", "لا"]
AVAILABILITY = ["نعم", "اجتماع عن بُعد", "لا", "لم يُحدَّد"]
INTEREST = ["نعم", "ربما", "لا", "لم يُحدَّد"]
OPP_SOURCES = ["القطاعات ذات الأولوية", "التوطين", "الشراكة مع القطاع الخاص", "الأصول القائمة",
               "صندوق الاستثمارات العامة", "المشترون", "أخرى"]
PRIORITIES = ["A", "B", "C"]
NOT_APPLICABLE = "لا ينطبق (جهة تمويلية)"
IN_LIST = ["ضمن القائمة", "خارج القائمة", NOT_APPLICABLE]
# Financiers are partners from any country: the 118-country list does not apply to them.
FINANCIER_TYPES = ["بنك", "جهة تمويل تنموية"]
ENTITY_TYPES = ["شركة", "شركة عائلية", "صندوق سيادي", "صندوق خاص", "مكتب عائلي", "بنك", "جهة تمويل تنموية",
                "جهة حكومية", "غرفة أو مجلس أو جمعية", "أخرى"]
TYPE_SOURCES = ["من المصدر", "آلي", "آلي – يحتاج تحقق", "افتراضي – يحتاج تحقق", "تم التحقق"]
RESIDENCY = ["لم يُطرح", "يرغب بها", "في مرحلة الإصدار", "صدرت", "لا يرغب بها"]
# The investor journey (رحلة المستثمر), used on cards, opportunity links and every report.
JOURNEY = ["تعريف المستثمر", "معرفة الاهتمام", "عرض الفرصة", "الاهتمام بالفرصة",
           "توقيع مذكرة حسن النوايا وإبداء الرغبات", "الحوافز", "إغلاق الفرصة"]
CLOSE_STAGES = JOURNEY          # kept as an alias for older code
# earlier stage names → journey stages (data saved before the journey was adopted)
OLD_STAGE = {"عُرضت": "عرض الفرصة", "أبدى اهتماماً": "الاهتمام بالفرصة", "زيارة أو دراسة": "الاهتمام بالفرصة",
             "عرض أو شروط مبدئية": "الحوافز", "اتفاقية أو مذكرة": "توقيع مذكرة حسن النوايا وإبداء الرغبات",
             "إغلاق": "إغلاق الفرصة", "لم تناسبه": "عرض الفرصة"}
FIT = ["لم تُعرض بعد", "قيد الدراسة", "ناسبته", "لم تناسبه"]
LINK_ROLES = ["مستثمر", "ممول", "شريك"]
OPP_TYPES = ["مشروع جديد", "استحواذ أو شراكة", "شراكة مع القطاع العام (PPP)", "توطين", "أصل قائم (Brownfield)",
             "تمويل", "أخرى"]
OPP_STATUSES = ["متاحة", "قيد التسويق", "محجوزة", "مغلقة"]
TASK_STATUSES = ["مفتوحة", "قيد التنفيذ", "بانتظار الطرف الآخر", "متوقفة", "مكتملة"]
TASK_PRIORITIES = ["عالية", "متوسطة", "منخفضة"]
RELATION_KINDS = ["يدير علاقتها", "مهتمة بالتمويل"]
TRIP_STATUSES = ["مخطط", "قيد التحضير", "مؤكد", "جارٍ", "منتهٍ", "مؤجل"]

# Who the meeting was with: the five kinds the initiative tracks.
ENGAGEMENT_TYPES = {
    "حكومي":            "Government",
    "داخلي":            "Internal",
    "أصحاب المصلحة":    "Stakeholders",
    "شركة أو مستثمر":   "Company / investor",
    "مجلس أعمال":       "Business council",
    "جهة تمويلية":      "Financing partner",
}
ENGAGEMENT_STATUSES = ["مفتوح", "قيد التنفيذ", "مغلق"]
CHANNELS = ["حضوري", "افتراضي", "مكالمة", "بريد"]

COUNTRY_AR = {}   # filled from the Countries table when it is loaded


def empty(table: str) -> pd.DataFrame:
    return pd.DataFrame(columns=COLUMNS[table])


def get(dfs: dict, table: str) -> pd.DataFrame:
    """The table with all its columns, in the expected order (extra columns kept at the end)."""
    df = (dfs or {}).get(table)
    if df is None or not isinstance(df, pd.DataFrame):
        return empty(table)
    df = df.copy()
    for c in COLUMNS[table]:
        if c not in df.columns:
            df[c] = None
    extra = [c for c in df.columns if c not in COLUMNS[table]]
    return df[COLUMNS[table] + extra]


def put(dfs: dict, table: str, df: pd.DataFrame) -> None:
    dfs[table] = df.reset_index(drop=True)


def norm(s) -> str:
    """A key for matching names across files: lower case, no punctuation or legal suffixes."""
    s = "" if s is None or (isinstance(s, float) and pd.isna(s)) else str(s)
    s = s.lower()
    s = re.sub(r"\(.*?\)", " ", s)
    s = re.sub(r"\b(public company limited|company limited|co\.?,? ltd\.?|pcl|plc|ltd|llc|inc|corp(oration)?|group|jsc|s\.?a\.?)\b", " ", s)
    s = re.sub(r"[^\w؀-ۿ]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def clean(v):
    if v is None:
        return None
    if isinstance(v, float) and pd.isna(v):
        return None
    if isinstance(v, (pd.Timestamp, date)):
        return pd.Timestamp(v).strftime("%Y-%m-%d")
    s = str(v).strip()
    if s.startswith("'") and s[1:].strip().isdigit():
        s = s[1:]
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    return s or None


def next_id(df: pd.DataFrame, col: str, prefix: str) -> str:
    nums = []
    for v in df.get(col, pd.Series(dtype=str)).dropna().astype(str):
        m = re.match(rf"{prefix}-(\d+)$", v)
        if m:
            nums.append(int(m.group(1)))
    return f"{prefix}-{(max(nums) + 1) if nums else 1:04d}"


def today() -> str:
    return date.today().strftime("%Y-%m-%d")


def has_data(dfs: dict) -> bool:
    return any(not get(dfs, t).empty for t in ALL_TABLES)
