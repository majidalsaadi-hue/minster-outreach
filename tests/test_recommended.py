# "Recommended By" travels with a target through the Master Tracker and the daily file. Synthetic data only.
import io

import pandas as pd

from modules.initiative import loader as LD
from modules.initiative import reports as R
from modules.initiative import store as S


def _dfs():
    dfs = {}
    S.put(dfs, S.COUNTRIES, pd.DataFrame([{"Country": "Testland", "Country (AR)": "تستلاند", "Phase": "المرحلة 1"}]))
    S.put(dfs, S.TARGETS, pd.DataFrame([
        {"Target ID": "TG-0001", "Country": "Testland", "Entity": "Alpha", "Priority": "A", "Source File": "first list",
         "Recommended By": "Chambers"},
        {"Target ID": "TG-0002", "Country": "Testland", "Entity": "Beta", "Priority": "C", "Source File": "first list"}]))
    return dfs


def test_master_keeps_source_and_recommender():
    raw = R.master_bytes(_dfs())
    back = {}
    LD.ingest(back, raw)
    tg = S.get(back, S.TARGETS).set_index("Entity")
    assert tg.at["Alpha", "Recommended By"] == "Chambers" and tg.at["Alpha", "Source File"] == "first list"
    assert not S.clean(tg.at["Beta", "Recommended By"])


def test_daily_file_shows_and_reads_the_recommender():
    dfs = _dfs()
    raw = R.daily_bytes(dfs, ["Testland"])
    d = pd.read_excel(io.BytesIO(raw), sheet_name="المتابعة اليومية", header=3)
    assert list(d.columns[-2:]) == ["المصدر", "موصى به من"]
    assert "اعتماد القطاع" not in d.columns and "تواصل مالك الفرصة" not in d.columns
    assert d.set_index("الجهة").at["Alpha", "موصى به من"] == "Chambers"
    # a daily file without the column leaves the stored value alone
    LD.ingest(dfs, raw)
    assert S.get(dfs, S.TARGETS).set_index("Entity").at["Alpha", "Recommended By"] == "Chambers"


def test_daily_file_class_is_arabic_and_reads_back_in_english():
    dfs = _dfs()
    tg = S.get(dfs, S.TARGETS)
    tg.loc[tg["Entity"] == "Alpha", "Classification"] = "Family business"
    S.put(dfs, S.TARGETS, tg)
    raw = R.daily_bytes(dfs, ["Testland"])
    d = pd.read_excel(io.BytesIO(raw), sheet_name="المتابعة اليومية", header=3)
    assert d.set_index("الجهة").at["Alpha", "الفئة"] == "شركة عائلية"
    LD.ingest(dfs, raw)
    assert S.get(dfs, S.TARGETS).set_index("Entity").at["Alpha", "Classification"] == "Family business"
