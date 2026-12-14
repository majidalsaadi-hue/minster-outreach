# Tests for the coordinating layer: who does what, today's attention list, conflicts, and the intake of a company list.
# Synthetic data only.
import io
from datetime import date

import pandas as pd
from pptx import Presentation
from pptx.util import Inches

from modules.initiative import guide as G
from modules.initiative import loader as LD
from modules.initiative import reports as R
from modules.initiative import smart as SM
from modules.initiative import store as S

TODAY = date(2026, 12, 14)


def _dfs():
    dfs = {}
    S.put(dfs, S.COUNTRIES, pd.DataFrame([{"Country": "Testland", "Country (AR)": "تستلاند", "Phase": "المرحلة 1", "Targets": 5},
                                          {"Country": "Outland", "Country (AR)": "أوتلاند", "Phase": "مستبعدة من الخطة"}]))
    S.put(dfs, S.TARGETS, pd.DataFrame([
        {"Target ID": "TG-0001", "Country": "Testland", "Entity": "Alpha Group", "Priority": "A", "Status": "تم الاجتماع", "Compliance": "مدرجة أمريكياً وأوروبياً"},
        {"Target ID": "TG-0002", "Country": "Testland", "Entity": "Alpha", "Priority": "C", "Status": "لم يبدأ"}]))
    S.put(dfs, S.ENGAGEMENTS, pd.DataFrame([{"Engagement ID": "EN-0001", "Date": "2026-12-10", "Type": "مجلس أعمال", "Country": "Testland", "Counterpart": "Council"}]))
    S.put(dfs, S.TASKS, pd.DataFrame([
        {"Task ID": "TK-0001", "Country": "Testland", "Entity": "Council", "Task": "إعداد بطاقة الفرص للقطاع المعني", "Owner": "A", "Status": "مفتوحة",
         "Due Date": "2026-12-01", "Engagement ID": "EN-0001"},
        {"Task ID": "TK-0002", "Country": "Testland", "Entity": "Council", "Task": "فحص الامتثال للشركات", "Owner": "B", "Status": "مفتوحة", "Due Date": "2026-12-16"},
        {"Task ID": "TK-0003", "Country": "Testland", "Entity": "Council", "Task": "تجهيز العرض", "Owner": "C", "Status": "مكتملة", "Engagement ID": "EN-0009"},
        {"Task ID": "TK-0004", "Country": "Testland", "Entity": "Council", "Task": "مراجعة العرض", "Owner": "C", "Status": "مفتوحة", "Owner Entity": "مكتب معالي الوزير"}]))
    S.put(dfs, S.READY_TRIPS, pd.DataFrame([{"Country": "Testland", "Travel Date": "2026-12-24"}]))
    S.put(dfs, S.TRIPS, pd.DataFrame([{"Trip ID": "TR-1", "Countries": "Testland", "Start Date": "2027-01-10", "End Date": "2027-01-12"}]))
    return dfs


def test_carrying_entity_comes_from_the_wording_unless_saved():
    tk = SM.task_frame(_dfs(), TODAY).set_index("Task ID")
    assert tk.at["TK-0001", "Owner Entity"] == "وكالة تطوير الاستثمار"
    assert tk.at["TK-0002", "Owner Entity"] == "الامتثال"
    assert tk.at["TK-0003", "Owner Entity"] == SM.TEAM
    assert tk.at["TK-0004", "Owner Entity"] == "مكتب معالي الوزير"            # a saved value wins
    assert SM.guess_owner_entity("تجهيز العرض", owner="اتحاد الغرف السعودية") == "اتحاد الغرف"   # the owner names the outside party
    board = SM.who_does_what(_dfs(), TODAY).set_index("الجهة المنفذة")
    assert board.at["وكالة تطوير الاستثمار", "متأخرة"] == 1 and board.index[0] == "وكالة تطوير الاستثمار"
    assert board.at[SM.TEAM, "مكتملة"] == 1


def test_saving_an_entity_ignores_the_suggestion_and_keeps_an_edit():
    dfs = _dfs()
    ed = pd.DataFrame([{"Task ID": "TK-0001", "Owner Entity": "وكالة تطوير الاستثمار"}, {"Task ID": "TK-0002", "Owner Entity": "اتحاد الغرف"}])
    assert SM.set_owner_entities(dfs, ed) == 1
    tk = S.get(dfs, S.TASKS).set_index("Task ID")
    assert tk.at["TK-0002", "Owner Entity"] == "اتحاد الغرف" and not S.clean(tk.at["TK-0001", "Owner Entity"])


def test_attention_puts_compliance_and_late_tasks_first():
    items = SM.attention(_dfs(), TODAY)
    titles = [i["title"] for i in items]
    assert items[0]["level"] == SM.HIGH
    assert any("بلا رأي امتثال" in t and "مدرجة" in t for t in titles)
    assert any(t == "وكالة تطوير الاستثمار: مهام متأخرة (1)" for t in titles)
    assert any("خلال 3 أيام" in t for t in titles)
    assert any("المتبقي بالأيام: 10" in t for t in titles)
    assert [i["level"] for i in items] == sorted((i["level"] for i in items), key=[SM.HIGH, SM.MID, SM.LOW].index)


def test_conflicts_are_found():
    kinds = [c["kind"] for c in SM.conflicts(_dfs(), TODAY)]
    for k in ("موعد الرحلة", "عدد المستهدفين", "جهة مكررة", "اجتماع غير مسجل", "أولوية وامتثال"):
        assert k in kinds, k
    texts = " ".join(c["text"] for c in SM.conflicts(_dfs(), TODAY))
    assert "TK-0003: مكتملة بلا تاريخ إنجاز" in texts and "اجتماع غير موجود (EN-0009)" in texts
    clean = {}
    S.put(clean, S.COUNTRIES, pd.DataFrame([{"Country": "Testland", "Country (AR)": "تستلاند", "Phase": "المرحلة 1"}]))
    assert SM.conflicts(clean, TODAY) == []


def test_intake_adds_targets_once_opens_tasks_once_and_marks_the_special_file():
    dfs = _dfs()
    rows = SM.parse_text("- Gamma Works. Heavy trucks and buses\n- Delta Optics: precision optics\nEpsilon")
    assert list(rows["Entity"]) == ["Gamma Works", "Delta Optics", "Epsilon"] and rows.at[0, "Offer"] == "Heavy trucks and buses"
    out = SM.intake(dfs, rows, "Outland", "قائمة الجانب النظير", "الجانب النظير", special=True, today=TODAY)
    assert out == {"added": 3, "updated": 0, "tasks": len(SM.INTAKE_TASKS)}
    tg = S.get(dfs, S.TARGETS)
    new = tg[tg["Country"] == "Outland"]
    assert list(new["Target ID"]) == ["TG-0003", "TG-0004", "TG-0005"] and set(new["Recommended By"]) == {"الجانب النظير"}
    assert set(new["Compliance"]) == {SM.COMPLIANCE[0]} and set(new["Source File"]) == {"قائمة الجانب النظير"}
    again = SM.intake(dfs, rows, "Outland", "قائمة الجانب النظير", "الاتحاد", special=True, today=TODAY)
    assert again == {"added": 0, "updated": 3, "tasks": 0}
    assert set(S.get(dfs, S.TARGETS).query("Country == 'Outland'")["Recommended By"]) == {"الجانب النظير"}      # the first value stays
    tk = SM.task_frame(dfs, TODAY)
    mine = tk[tk["Country"] == "Outland"]
    assert set(mine["Owner Entity"]) == {"الامتثال", "وكالة تطوير الاستثمار", "الجانب النظير", SM.TEAM}
    assert SM.special_countries(dfs) == ["Outland"]
    sp = SM.special_files(dfs, TODAY).iloc[0]
    assert sp["المستهدفون"] == 3 and sp["بلا رأي امتثال"] == 3 and sp["مهام مفتوحة"] == len(SM.INTAKE_TASKS)
    assert not any(c["kind"] == "دولة مستبعدة" for c in SM.conflicts(dfs, TODAY))


def test_list_file_is_read_by_its_headers():
    df = pd.DataFrame({"الشركة": ["Gamma", None, "Delta"], "القطاع": ["نقل", None, "بصريات"], "ما يطرحه الجانب النظير": ["حافلات", None, None], "مسار سريع": ["نعم", None, "لا"]})
    buf = io.BytesIO()
    df.to_excel(buf, index=False)
    rows = SM.parse_list(buf.getvalue(), "list.xlsx")
    assert list(rows["Entity"]) == ["Gamma", "Delta"] and rows.at[0, "Offer"] == "حافلات" and rows.at[0, "Fast"] == "نعم"


def test_list_workbook_has_the_compliance_and_opportunity_sheets():
    dfs = _dfs()
    SM.intake(dfs, SM.parse_text("Gamma Works. Trucks"), "Outland", "list", special=True, today=TODAY)
    xl = pd.ExcelFile(io.BytesIO(SM.list_workbook(dfs, "Outland")))
    assert {"المتابعة اليومية", "الامتثال", "الفرص للقطاع"} <= set(xl.sheet_names)
    opp = xl.parse("الفرص للقطاع", header=3)
    assert list(opp["الشركة"]) == ["Gamma Works"] and all(f in opp.columns for f in SM.OPP_FIELDS)


def test_cards_replace_the_template_card_and_keep_the_other_slides():
    prs = Presentation()
    blank = prs.slide_layouts[6]
    for texts in (["غلاف"], ["بطاقة شركة (1 من 1): Sample", "الامتثال: x", "قبل اللقاء"], ["شكراً"]):
        s = prs.slides.add_slide(blank)
        for i, t in enumerate(texts):
            s.shapes.add_textbox(Inches(1), Inches(1 + i), Inches(6), Inches(0.6)).text_frame.text = t
    buf = io.BytesIO()
    prs.save(buf)
    dfs = _dfs()
    SM.intake(dfs, SM.parse_text("Gamma Works. Trucks\nDelta Optics. Optics"), "Outland", "list", special=True, today=TODAY)
    out = Presentation(io.BytesIO(SM.cards_pptx(dfs, "Outland", buf.getvalue())))
    titles = [SM._title(s) for s in out.slides]
    assert titles[0] == "غلاف" and titles[-1] == "شكراً" and len(titles) == 4
    assert titles[1].startswith("بطاقة شركة (1 من 2): Gamma Works") and titles[2].startswith("بطاقة شركة (2 من 2): Delta Optics")


def test_carrying_entity_travels_in_the_follow_up_file_and_the_master():
    dfs = _dfs()
    raw = G.workbook_bytes(dfs, TODAY)
    d = pd.read_excel(io.BytesIO(raw), sheet_name=G.SHEET, header=3).set_index("معرف المهمة")
    assert d.at["TK-0001", "الجهة المنفذة"] == "وكالة تطوير الاستثمار" and d.at["TK-0004", "الجهة المنفذة"] == "مكتب معالي الوزير"
    heads = [c for c in pd.read_excel(io.BytesIO(raw), sheet_name="ملخص", header=3).columns]
    assert heads[2:7] == list(G.TO_FILE.values())                              # the summary counts sit under their own headings
    G.ingest(dfs, raw)
    assert S.get(dfs, S.TASKS).set_index("Task ID").at["TK-0002", "Owner Entity"] == "الامتثال"
    back = {}
    LD.ingest(back, R.master_bytes(dfs))
    tk = S.get(back, S.TASKS).set_index("Task")
    assert tk.at["مراجعة العرض", "Owner Entity"] == "مكتب معالي الوزير"


def test_compliance_and_the_offer_survive_the_master_round_trip():
    dfs = _dfs()
    SM.intake(dfs, SM.parse_text("Gamma Works. Trucks"), "Outland", "list", "الجانب النظير", special=True, today=TODAY)
    tg = S.get(dfs, S.TARGETS)
    tg.loc[tg["Entity"] == "Gamma Works", "Compliance"] = "مجاز بشروط"
    S.put(dfs, S.TARGETS, tg)
    back = {}
    LD.ingest(back, R.master_bytes(dfs))
    r = S.get(back, S.TARGETS).set_index("Entity").loc["Gamma Works"]
    assert r["Compliance"] == "مجاز بشروط" and r["Opportunity"] == "Trucks" and r["Opportunity Source"] == "list"
    assert SM.special_countries(back) == ["Outland"]
