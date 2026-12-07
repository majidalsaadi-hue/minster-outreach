# Entity-type classification (نوع الجهة) and the inside / outside-the-118-list test.
# Shared by the Master Tracker builder and the CRM so both classify the same way.
# A rule-based first pass: anything it cannot place is marked «يحتاج تحقق» for the team.

TYPES = ["شركة", "شركة عائلية", "صندوق سيادي", "صندوق خاص", "مكتب عائلي", "بنك", "جهة تمويل تنموية",
         "جهة حكومية", "غرفة أو مجلس أو جمعية", "أخرى"]

SOVEREIGN = ["samruk-kazyna", "samruk kazyna", "sofaz", "state oil fund", "direct investment fund", "kazakhstan investment fund",
             "azerbaijan investment holding", "uzbekistan national investment fund", "uznif", "khazanah",
             "temasek", "gic ", "danantara", "national investment fund", "baiterek", "investment authority",
             "national wealth fund", "sovereign", "fund of national welfare", "kazakhstan investment",
             "brunei investment agency", "state capital investment corporation"]
DEV = ["development bank", "dbk", "damu", "development fund", "development support fund", "ebrd", " ifc ",
       " adb ", "aiib", "isdb", "development corporation", "export credit", "exim bank", "eximbank", "exim banca",
       "afreximbank"]
BANK = ["bank", "banca", "banque", "bancă", "ngân hàng", "kasikorn"]
PRIV = ["capital", "partners", "private equity", "asset management", "fund", "ventures capital", "investments ltd",
        "investment management", "invest group"]
FAMOFF = ["family office"]
ASSOC = ["chamber", "camera de comert", "council", "association", "asociatia", "asociația", "federation", "financial centre", "financial center", "confederation",
         "patronat", "مجلس", "غرفة", "جمعية", "society", "club", "forum", "board of investment", "promo", "agency"]
GOV = ["minister", "ministry", "ambassador", "embassy", "governor", "prime minister", "government", "president of",
       "وزير", "سفير", "وزارة", "hakimiyat", "akimat", "khokimiyat"]

def has(n, keys):
    return any(k in n for k in keys)

FIRMS = ["& partners", "and partners", "& asociatii", "si asociatii", "și asociații", "&partners", "& asociații"]

def classify(entity, role_en="", cls="", hint=""):
    n = " " + entity.lower() + " "
    if has(n, FIRMS):
        return "شركة", "آلي"
    if role_en in ("Government (G2G)",) or hint == "جهة حكومية" or has(n, GOV):
        return ("صندوق سيادي", "آلي") if has(n, SOVEREIGN) else ("جهة حكومية", "آلي")
    if has(n, FAMOFF):
        return "مكتب عائلي", "آلي"
    if has(n, SOVEREIGN):
        return "صندوق سيادي", "آلي"
    if has(n, DEV):
        return "جهة تمويل تنموية", "آلي"
    if has(n, BANK):
        return "بنك", "آلي"
    if has(n, ASSOC) or role_en in ("Focal point", "Support", "Multiplier") or hint in ("جهة داعمة", "مضاعف"):
        return "غرفة أو مجلس أو جمعية", "آلي"
    if has(n, PRIV) and "holding" not in n:
        return "صندوق خاص", "آلي – يحتاج تحقق"
    if cls == "Family business":
        return "شركة عائلية", "من المصدر"
    if hint == "تمويلي":
        return "جهة تمويل تنموية", "آلي – يحتاج تحقق"
    if cls == "Corporate":
        return "شركة", "من المصدر"
    return "شركة", "افتراضي – يحتاج تحقق"


def in_list(country_en, countries_en, entity_type=None) -> str:
    if entity_type in ("بنك", "جهة تمويل تنموية"):
        return "لا ينطبق (جهة تمويلية)"      # financiers can come from any country
    return "ضمن القائمة" if country_en and country_en in countries_en else "خارج القائمة"
