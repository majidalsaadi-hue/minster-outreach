# Claude API helpers for the initiative: read any uploaded file, and turn it into
# an opportunity card, meeting minutes, or an entity briefing.
#
# The key is looked up in this order: the key typed in the app this session, the keys the
# other CRM pages already use, the ANTHROPIC_API_KEY environment variable, and a key the
# user chose to save on this computer (~/.misa_crm/settings.json — never in the repo).

import base64
import io
import json
import os
import re
from datetime import date
from pathlib import Path

MODEL = "claude-sonnet-5-5"
SETTINGS = Path.home() / ".misa_crm" / "settings.json"


# ── key ──────────────────────────────────────────────────────────────────────
def _settings() -> dict:
    try:
        return json.loads(SETTINGS.read_text(encoding="utf-8"))
    except Exception:
        return {}


def get_key(session=None) -> str:
    s = session or {}
    for k in ("gi_api_key", "ev_api_key", "rb_ar_api_key"):
        if (s.get(k) or "").strip():
            return s[k].strip()
    return os.environ.get("ANTHROPIC_API_KEY", "").strip() or _settings().get("anthropic_api_key", "")


def save_key(key: str) -> None:
    SETTINGS.parent.mkdir(parents=True, exist_ok=True)
    d = _settings()
    d["anthropic_api_key"] = key.strip()
    SETTINGS.write_text(json.dumps(d), encoding="utf-8")


def model() -> str:
    return _settings().get("model") or MODEL


# ── files → content blocks ───────────────────────────────────────────────────
_IMG = {"png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg", "gif": "image/gif", "webp": "image/webp"}


def text_of(name: str, data: bytes, limit: int = 60000) -> str:
    """Plain text of a Word, PowerPoint, Excel, CSV or text file (empty for PDF and images)."""
    ext = name.lower().rsplit(".", 1)[-1]
    out = []
    try:
        if ext == "docx":
            from docx import Document
            d = Document(io.BytesIO(data))
            out += [p.text for p in d.paragraphs if p.text.strip()]
            for t in d.tables:
                for r in t.rows:
                    cells = []
                    for c in r.cells:
                        if c.text.strip() and c.text.strip() not in cells:
                            cells.append(c.text.strip())
                    if cells:
                        out.append(" | ".join(cells))
        elif ext == "pptx":
            from pptx import Presentation
            p = Presentation(io.BytesIO(data))
            for i, s in enumerate(p.slides, 1):
                out.append(f"--- شريحة {i} ---")
                for sh in s.shapes:
                    if sh.has_text_frame and sh.text_frame.text.strip():
                        out.append(sh.text_frame.text.strip())
                    if getattr(sh, "has_table", False) and sh.has_table:
                        for r in sh.table.rows:
                            out.append(" | ".join(c.text.strip() for c in r.cells))
        elif ext in ("xlsx", "xlsm", "xls"):
            import pandas as pd
            for sheet, df in pd.read_excel(io.BytesIO(data), sheet_name=None, header=None).items():
                out.append(f"--- ورقة {sheet} ---")
                out.append(df.dropna(how="all").dropna(axis=1, how="all").head(300).to_csv(index=False, header=False))
        elif ext in ("csv", "txt", "md"):
            out.append(data.decode("utf-8", errors="ignore"))
    except Exception as e:  # a damaged file still lets the rest go through
        out.append(f"[تعذرت قراءة {name}: {e}]")
    return "\n".join(out)[:limit]


def blocks(files: list) -> list:
    """files: [(name, bytes)] → Anthropic content blocks."""
    content = []
    for name, data in files:
        ext = name.lower().rsplit(".", 1)[-1]
        if ext == "pdf":
            content.append({"type": "document", "source": {"type": "base64", "media_type": "application/pdf",
                                                          "data": base64.b64encode(data).decode()}})
        elif ext in _IMG:
            content.append({"type": "image", "source": {"type": "base64", "media_type": _IMG[ext],
                                                       "data": base64.b64encode(data).decode()}})
        else:
            content.append({"type": "text", "text": f"=== الملف: {name} ===\n{text_of(name, data)}"})
    return content


# ── call ─────────────────────────────────────────────────────────────────────
class NoKey(Exception):
    pass


def _parse_json(raw: str) -> dict:
    raw = re.sub(r"^```[a-zA-Z]*\s*|\s*```$", "", raw.strip())
    try:
        return json.loads(raw)
    except json.JSONDecodeError:
        m = re.search(r"\{.*\}", raw, re.S)
        if not m:
            raise
        return json.loads(m.group(0))


def ask_json(key: str, files: list, instruction: str, max_tokens: int = 6000) -> dict:
    if not key:
        raise NoKey()
    import anthropic
    client = anthropic.Anthropic(api_key=key)
    content = blocks(files) + [{"type": "text", "text": instruction}]
    resp = client.messages.create(
        model=model(), max_tokens=max_tokens,
        system=("أنت مساعد في مكتب معالي وزير الاستثمار السعودي، ضمن مبادرة تنمية الاستثمارات من الدول المستهدفة. "
                "تكتب بالعربية الرسمية الموجزة، وتستخدم الأرقام الإنجليزية (0-9). لا تخترع معلومات غير موجودة في "
                "المصادر؛ اترك الحقل فارغاً إذا لم تجده. لا تكتب عبارة «خط الأنابيب» واكتب بدلها «خطة التنفيذ». "
                "أجب بكائن JSON فقط، دون أي نص قبله أو بعده."),
        messages=[{"role": "user", "content": content}],
    )
    return _parse_json("".join(b.text for b in resp.content if getattr(b, "type", "") == "text"))


# ── tasks ────────────────────────────────────────────────────────────────────
def opportunity(key: str, files: list) -> dict:
    return ask_json(key, files, """استخرج فرصة الاستثمار (أو الفرص) من الملفات أعلاه.
أعد JSON بهذا الشكل بالضبط:
{"opportunities": [{
  "Title": "اسم الفرصة",
  "City": "المدينة",
  "Region": "المنطقة",
  "Value (USD m)": "القيمة بملايين الدولارات كرقم فقط، حوّل من الريال بسعر 3.75 إذا لزم",
  "Opportunity Type": "واحد من: مشروع جديد، استحواذ أو شراكة، شراكة مع القطاع العام (PPP)، توطين، أصل قائم (Brownfield)، تمويل، أخرى",
  "Source": "مصدر الفرصة (الجهة التي طرحتها)",
  "Sector": "القطاع",
  "Owner Entity": "الجهة المالكة",
  "Owner Contact": "جهة التواصل لدى المالك",
  "Sector Incentives": "الحوافز القطاعية، نقاط مختصرة يفصلها ؛",
  "Investor Incentives": "حوافز المستثمر، نقاط مختصرة يفصلها ؛",
  "Offtaker": "هل يوجد مشترٍ أو عقد شراء؟ ومن هو",
  "Expected Return": "معدل العائد أو الأرباح المتوقع (IRR وغيره)",
  "Payback": "فترة الاسترداد",
  "Land / Site": "الأرض أو الموقع",
  "Summary": "وصف الفرصة في سطرين أو ثلاثة",
  "Key Facts": "أهم 3-6 حقائق منطقية للمستثمر (الطلب، السوق، الطاقة الإنتاجية...)، يفصلها ؛"
}]}""")


def minutes(key: str, files: list, context: str = "") -> dict:
    today = date.today().strftime("%Y-%m-%d")
    return ask_json(key, files, f"""حوّل المستند أعلاه (محضر أو تفريغ أو ملاحظات اجتماع) إلى وقائع اجتماع بالنموذج المعتمد.
اليوم: {today}. {('سياق من المستخدم: ' + context) if context else ''}
أعد JSON بهذا الشكل:
{{
  "title": "موضوع الاجتماع في سطر",
  "location": "حضوري أو اجتماع افتراضي أو المكان",
  "day": "اليوم بالعربية",
  "date": "التاريخ مثل 6 ديسمبر 2026",
  "date_iso": "YYYY-MM-DD",
  "country": "الدولة بالإنجليزية إن وجدت",
  "counterpart": "الجهة الرئيسية المقابلة",
  "meeting_type": "واحد من: حكومي، داخلي، أصحاب المصلحة، شركة أو مستثمر، مجلس أعمال، جهة تمويلية",
  "points": ["• نقطة موجزة لكل محور، من قال ماذا، مع الأرقام"],
  "tasks": [["المهمة", "المسؤول", "الأولوية: عالية أو متوسطة أو منخفضة", "تاريخ الإنجاز المتوقع YYYY-MM-DD أو فارغ"]],
  "attendees": [["الاسم", "الوظيفة والجهة"]],
  "entities": ["أسماء الشركات والجهات المذكورة كما وردت"],
  "summary": "خلاصة في سطرين للبطاقة"
}}
اجعل النقاط 5-10، كل نقطة جملة أو جملتين. لا تضف حضوراً غير مذكور.""", max_tokens=8000)


def briefing(key: str, entity: dict, extra: str = "") -> dict:
    data = json.dumps(entity, ensure_ascii=False, default=str)[:40000]
    return ask_json(key, [], f"""هذه بيانات جهة من سجل المبادرة:
{data}
{extra}
أعد ملفاً تحضيرياً لأي شخص سيقابل هذه الجهة، بصيغة JSON:
{{
  "about": "نبذة عن الجهة في 3-4 أسطر (النشاط، الحجم، الحضور الدولي) من معرفتك العامة والبيانات، مع ذكر أن المعلومات العامة تحتاج تحققاً إن لم تكن متأكداً",
  "company_type": "نوع الجهة وطبيعة ملكيتها",
  "relationship": "وضع العلاقة مع الوزارة حتى الآن في سطرين",
  "fit_opportunities": ["الفرص الملائمة لها ولماذا، من الفرص المرفقة أولاً ثم القطاعات المناسبة"],
  "talking_points": ["5-7 نقاط حديث عملية"],
  "questions": ["3-5 أسئلة نطرحها عليهم"],
  "asks": ["ما نطلبه منهم في هذا اللقاء"],
  "watch_outs": ["تحديات أو حساسيات يجب الانتباه لها"]
}}""", max_tokens=5000)


def entities(key: str, files: list, country_hint: str = "") -> dict:
    return ask_json(key, files, f"""استخرج كل الجهات (شركات، مستثمرين، صناديق، مكاتب عائلية، بنوك وممولين، جهات حكومية،
غرف ومجالس) الواردة في الملفات أعلاه، مع الأشخاص وبيانات التواصل. {('الدولة المرجّحة: ' + country_hint) if country_hint else ''}
أعد JSON بهذا الشكل:
{{"entities": [{{
  "Entity": "اسم الجهة كما ورد (بالإنجليزية إن وُجد)",
  "Country": "الدولة بالإنجليزية",
  "Entity Type": "واحد من: شركة، شركة عائلية، صندوق سيادي، صندوق خاص، مكتب عائلي، بنك، جهة تمويل تنموية، جهة حكومية، غرفة أو مجلس أو جمعية، أخرى",
  "Sector": "القطاع",
  "Contact Name": "اسم الشخص",
  "Title": "المنصب",
  "Mobile": "الجوال",
  "Email": "البريد",
  "Notes": "أي معلومة مفيدة أخرى في سطر (الحجم، الاهتمام، العلاقة بالمملكة)"
}}]}}
جهة واحدة لكل سطر؛ إذا تكرر الشخص لنفس الجهة اجمعهم في سطر واحد واذكر البقية في Notes.""", max_tokens=12000)


def country_insights(key: str, files: list, country: str, data: dict) -> dict:
    facts = json.dumps(data, ensure_ascii=False, default=str)[:30000]
    return ask_json(key, files, f"""أعد محتوى عرض خارجي عن {country} ضمن مبادرة تنمية الاستثمارات من الدول المستهدفة،
يُعرض على مجلس الأعمال أو السفير أو الغرف التجارية. اعتمد على الملفات المرفقة (إن وُجدت) وعلى بيانات النظام التالية:
{facts}
أعد JSON:
{{
  "headline": "عنوان الشريحة الرئيسية في سطر: ما الذي فعلناه مع هذه الدولة وما الهدف",
  "context": "سطر يصف المناسبة أو الرحلة أو المنتدى",
  "highlights": ["3-5 حقائق عن الدولة وعلاقتها الاستثمارية بالمملكة (رصيد الاستثمار، القطاعات القوية، الاتفاقيات)"],
  "sectors": ["أبرز القطاعات المناسبة للاستثمار في المملكة"],
  "next_steps": ["4-6 خطوات قادمة مختصرة بصيغة: عنوان / تفصيل"],
  "asks_council": ["ما نطلبه من مجلس الأعمال"],
  "asks_embassy": ["ما نطلبه من السفارة"],
  "asks_chambers": ["ما نطلبه من الغرف التجارية والجهات الداعمة"]
}}""", max_tokens=6000)
