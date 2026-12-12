# Tests for the weekly follow-up and the travel-readiness statement. Synthetic data only.
#   python -m pytest tests/test_followup.py
from datetime import date

import pandas as pd

from modules.initiative import followup as F
from modules.initiative import loader as LD
from modules.initiative import store as S

TODAY = date(2026, 12, 12)


def _dfs():
    dfs = {}
    ms = pd.DataFrame([
        {"Milestone ID": "INI-01", "Track": F.TRACKS[0], "Milestone": "Methodology approved", "Owner": "A", "Status": "بانتظار اعتماد",
         "Waiting On": "Approval", "Due Date": "2026-12-10"},
        {"Milestone ID": "INI-04", "Track": F.TRACKS[0], "Milestone": "Chambers engaged", "Owner": "B", "Status": F.DONE},
        {"Milestone ID": "P1-01", "Track": F.TRACKS[1], "Milestone": "Lists", "Owner": "B", "Status": "قيد التنفيذ", "Due Date": "2026-12-20"},
    ], columns=S.COLUMNS[S.MILESTONES])
    S.put(dfs, S.MILESTONES, ms)
    return dfs


def test_weeks_start_on_1_december():
    assert F.week_no(date(2026, 12, 1)) == 1 and F.week_no(date(2026, 12, 7)) == 1 and F.week_no(date(2026, 12, 8)) == 2
    assert F.week_start(2) == date(2026, 12, 8)


def test_summary_counts_and_late():
    s = F.summary(S.get(_dfs(), S.MILESTONES), TODAY)
    assert (s["total"], s["done"], s["waiting"], s["running"], s["late"]) == (3, 1, 1, 1, 1)


def test_readiness_links_and_deadlines():
    dfs = _dfs()
    assert F.add_country(dfs, "Testland", date(2026, 12, 19)) and not F.add_country(dfs, "Testland")
    fr = F.readiness(dfs, "Testland", TODAY)
    assert len(fr) == sum(len(i) for _, i in F.TEMPLATE)
    by = fr.set_index("Linked Milestone")
    assert by.at["INI-04", "Status"] == F.YES and by.at["INI-04", "Deadline"] == "مكتمل"     # complete milestone = yes
    assert by.at["INI-01", "Status"] == F.NO and by.at["INI-01", "Due"] == date(2026, 12, 13)
    first = fr.iloc[0]                                                                        # 6 days before travel, not answered
    assert first["Deadline"] == "باقي 1 يوم"
    assert F.readiness(dfs, "Testland", date(2026, 12, 15)).iloc[0]["Deadline"] == "متأخر 2 يوم"
    # completing the milestone flips the linked item and raises the score
    before = F.score(fr)["pct"]
    ms = S.get(dfs, S.MILESTONES)
    ms.loc[ms["Milestone ID"] == "INI-01", "Status"] = F.DONE
    S.put(dfs, S.MILESTONES, ms)
    assert F.score(F.readiness(dfs, "Testland", TODAY))["pct"] > before


def test_score_ignores_not_applicable_and_verdicts():
    dfs = _dfs()
    F.add_country(dfs, "T", date(2026, 12, 30))
    rd = S.get(dfs, S.READINESS)
    rd["Linked Milestone"] = None
    rd["Status"] = [F.YES] * 27 + [F.NA] * 6 + [F.NO] * 3
    S.put(dfs, S.READINESS, rd)
    sc = F.score(F.readiness(dfs, "T", TODAY))
    assert round(sc["pct"], 2) == 0.9 and sc["verdict"] == "جاهز للسفر" and sc["open"] == 3


def test_kpis_and_weekly_log():
    dfs = _dfs()
    S.put(dfs, S.KPIS, pd.DataFrame([{"KPI": "Meetings", "Track": F.TRACKS[1], "Target": 10}]))
    F.set_kpi(dfs, "Meetings", 4, 1)
    F.set_kpi(dfs, "Meetings", 6, 2)
    F.set_kpi(dfs, "Meetings", 7, 2)                      # same week: replaced, not added
    k = F.kpi_table(dfs).iloc[0]
    assert (k["Last"], k["Change"], k["Achieved"]) == (7, 3, 0.7)
    assert F.snapshot_week(dfs, TODAY) == 3 and F.snapshot_week(dfs, TODAY) == 3
    assert len(S.get(dfs, S.WEEKLOG)) == 3                # closing the same week twice keeps one copy
    log = S.get(dfs, S.WEEKLOG)
    log["Week"] = "الأسبوع 2 · 8–14 ديسمبر 2026"          # the same week, labelled as the workbook writes it
    S.put(dfs, S.WEEKLOG, log)
    F.snapshot_week(dfs, TODAY)
    assert len(S.get(dfs, S.WEEKLOG)) == 3


def test_workbook_round_trip_through_the_uploader():
    dfs = _dfs()
    F.add_country(dfs, "Testland", date(2026, 12, 19))
    S.put(dfs, S.KPIS, pd.DataFrame([{"KPI": "Meetings", "Track": F.TRACKS[1], "Target": 10}]))
    F.set_kpi(dfs, "Meetings", 6, 2)
    F.snapshot_week(dfs, TODAY)
    raw = F.workbook_bytes(dfs, TODAY)
    kinds = LD.detect(pd.ExcelFile(__import__("io").BytesIO(raw)).sheet_names)
    assert "followup" in kinds and "readiness" in kinds
    new = {}
    rep = LD.ingest(new, raw)
    assert rep["milestones"] == 3 and rep["kpis"] == 1 and rep["readiness_countries"] == 1
    assert F.travel_date(new, "Testland") == date(2026, 12, 19)
    a, b = F.readiness(dfs, "Testland", TODAY), F.readiness(new, "Testland", TODAY)
    assert list(a["Status"].fillna("")) == list(b["Status"].fillna("")) and list(a["Due"]) == list(b["Due"])
    assert list(a["Linked Milestone"].fillna("")) == list(b["Linked Milestone"].fillna(""))
    assert F.kpi_table(new).iloc[0]["Last"] == 6
    LD.ingest(new, raw)                                   # loading the same file again does not duplicate anything
    assert len(S.get(new, S.MILESTONES)) == 3 and len(S.get(new, S.READINESS)) == len(a) and len(S.get(new, S.WEEKLOG)) == 3
