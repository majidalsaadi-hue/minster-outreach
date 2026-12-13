# Tests for the ten-step guide and the follow-up file of tasks. Synthetic data only.
import io
from datetime import date

import pandas as pd

from modules.initiative import guide as G
from modules.initiative import home as H
from modules.initiative import loader as LD
from modules.initiative import store as S

TODAY = date(2026, 12, 13)


def _dfs():
    dfs = {}
    S.put(dfs, S.COUNTRIES, pd.DataFrame([{"Country": "Testland", "Country (AR)": "تستلاند", "Phase": "المرحلة 1"},
                                          {"Country": "Otherland", "Country (AR)": "أذرلاند", "Phase": "المرحلة 2"}]))
    S.put(dfs, S.TARGETS, pd.DataFrame([{"Target ID": "TG-0001", "Country": "Testland", "Entity": "Alpha", "Priority": "أ", "Role": "مستهدف", "Contacted": "لا"},
                                        {"Target ID": "TG-0002", "Country": "Testland", "Entity": "Beta", "Priority": "ج", "Role": "مستهدف", "Contacted": "لا"}]))
    S.put(dfs, S.ENGAGEMENTS, pd.DataFrame([{"Engagement ID": "EN-0001", "Date": "2026-12-10", "Type": "مجلس أعمال", "Country": "Testland"}]))
    S.put(dfs, S.TASKS, pd.DataFrame([
        {"Task ID": "TK-0001", "Country": "Testland", "Entity": "Council", "Task": "تزويد الوزارة بقائمة المستثمرين", "Owner": "A", "Priority": "عالية",
         "Status": "مفتوحة", "Engagement ID": "EN-0001", "Notes": "الموعد: قبل الزيارة"},
        {"Task ID": "TK-0002", "Country": "Testland", "Entity": "Council", "Task": "تأكيد موعد الزيارة مع الجانب النظير", "Owner": "B", "Priority": "متوسطة",
         "Status": "مفتوحة", "Engagement ID": "EN-0001"}]))
    return dfs


def test_steps_follow_the_data():
    dfs = _dfs()
    fr = G.steps(dfs, "Testland", TODAY).set_index("No")
    assert list(fr["Step"]) == G.STEPS
    assert fr.at[1, "Status"] == G.DONE and fr.at[2, "Status"] == G.DONE
    assert fr.at[3, "Status"] == G.RUNNING            # a council meeting held, its tasks still open
    assert fr.at[4, "Status"] == G.IDLE and fr.at[6, "Status"] == G.IDLE
    assert G.current_step(fr.reset_index()) == 3
    tg = S.get(dfs, S.TARGETS)
    tg.loc[0, "Contacted"] = "نعم"
    S.put(dfs, S.TARGETS, tg)
    assert G.steps(dfs, "Testland", TODAY).iloc[5]["Status"] == G.DONE      # every priority target contacted


def test_a_step_set_by_hand_wins_and_can_be_released():
    dfs = _dfs()
    G.set_step(dfs, "Testland", 4, G.DONE, "agreed offline")
    row = G.steps(dfs, "Testland", TODAY).iloc[3]
    assert row["Status"] == G.DONE and row["Manual"] and row["Auto"] == G.IDLE
    G.set_step(dfs, "Testland", 4, None)
    assert G.steps(dfs, "Testland", TODAY).iloc[3]["Status"] == G.IDLE
    assert list(G.overview(dfs, TODAY)["Country"]) == ["Testland", "Otherland"]


def test_follow_up_file_round_trip():
    dfs = _dfs()
    assert G.follow_frame(dfs, TODAY).iloc[0]["Follow Type"] == G.FOLLOW_TYPES[0]          # the list request comes first
    raw = G.workbook_bytes(dfs, TODAY)
    assert LD.detect(pd.ExcelFile(io.BytesIO(raw)).sheet_names) == ["gov"]
    # the team edits its copy: one task done, one new row without an ID
    from openpyxl import load_workbook
    wb = load_workbook(io.BytesIO(raw))
    ws = wb[G.SHEET]
    head = {c.value: c.column for c in ws[4]}
    rows = {ws.cell(r, head["معرف المهمة"]).value: r for r in range(5, 7)}
    ws.cell(rows["TK-0002"], head["الحالة"]).value = "منجزة"
    ws.cell(rows["TK-0002"], head["نتيجة آخر متابعة"]).value = "confirmed"
    ws.cell(7, head["الدولة"]).value = "تستلاند"
    ws.cell(7, head["المهمة"]).value = "مهمة جديدة من الفريق"
    ws.cell(7, head["الحالة"]).value = "جارية"
    q = wb[G.LISTS_SHEET]
    qh = {c.value: c.column for c in q[3]}
    q.cell(4, qh["الحالة"]).value = "استُلمت"
    q.cell(4, qh["عدد الجهات المستلمة"]).value = 12
    buf = io.BytesIO()
    wb.save(buf)
    rep = LD.ingest(dfs, buf.getvalue())
    tk = S.get(dfs, S.TASKS).set_index("Task ID")
    assert rep["tasks_added"] == 1 and len(tk) == 3
    assert tk.at["TK-0002", "Status"] == "مكتملة" and tk.at["TK-0002", "Follow Result"] == "confirmed"
    assert tk.at["TK-0001", "Status"] == "مكتملة" and tk.at["TK-0001", "Received Count"] == 12
    new = tk[tk["Task"] == "مهمة جديدة من الفريق"].iloc[0]
    assert new["Country"] == "Testland" and new["Status"] == "قيد التنفيذ"
    assert G.follow_summary(dfs, TODAY)["lists_received"] == 1


def test_saving_follow_ups_only_touches_edited_rows():
    dfs = _dfs()
    fr = G.follow_frame(dfs, TODAY)
    cols = ["Task ID", "Follow Type", "Owner", "Status", "Last Follow-up", "Follow Result", "Next Step", "Concerned", "Follow Owner"]
    ed = fr[cols].copy()
    assert H.save_followups(dfs, ed) == 0
    ed.loc[ed["Task ID"] == "TK-0002", "Follow Result"] = "called"
    assert H.save_followups(dfs, ed) == 1
    tk = S.get(dfs, S.TASKS).set_index("Task ID")
    assert tk.at["TK-0002", "Follow Result"] == "called" and tk.at["TK-0002", "Last Follow-up"] == S.today()
    assert not S.clean(tk.at["TK-0001", "Last Follow-up"])
