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
    d = pd.read_excel(io.BytesIO(raw), sheet_name=R.FINAL_SHEET, header=3)   # Alpha is recommended, so it sits in the final list
    assert list(d.columns[-3:]) == ["المصدر", "موصى به من", "لديها مقر بالسعودية؟"]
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
    d = pd.read_excel(io.BytesIO(raw), sheet_name=R.FINAL_SHEET, header=3)
    assert d.set_index("الجهة").at["Alpha", "الفئة"] == "شركة عائلية"
    LD.ingest(dfs, raw)
    assert S.get(dfs, S.TARGETS).set_index("Entity").at["Alpha", "Classification"] == "Family business"


def test_recommended_targets_get_their_own_sheet_and_are_read_back():
    dfs = _dfs()
    raw = R.daily_bytes(dfs, ["Testland"])
    xl = pd.ExcelFile(io.BytesIO(raw))
    final = pd.read_excel(xl, R.FINAL_SHEET, header=3)
    rest = pd.read_excel(xl, "المتابعة اليومية", header=3)
    assert list(final["الجهة"]) == ["Alpha"] and list(rest["الجهة"]) == ["Beta"]
    assert list(final["#"]) == [1] and list(rest["#"]) == [1]
    # an edit made in the final list reaches the store on upload
    from openpyxl import load_workbook
    wb = load_workbook(io.BytesIO(raw))
    ws = wb[R.FINAL_SHEET]
    col = [c.value for c in ws[4]].index("مدير العلاقة") + 1
    ws.cell(5, col, "Sara")
    buf = io.BytesIO()
    wb.save(buf)
    LD.ingest(dfs, buf.getvalue())
    tg = S.get(dfs, S.TARGETS).set_index("Entity")
    assert tg.at["Alpha", "RM"] == "Sara" and len(tg) == 2


def test_no_final_sheet_when_nothing_is_recommended():
    dfs = _dfs()
    tg = S.get(dfs, S.TARGETS)
    tg["Recommended By"] = None
    S.put(dfs, S.TARGETS, tg)
    assert R.FINAL_SHEET not in pd.ExcelFile(io.BytesIO(R.daily_bytes(dfs, ["Testland"]))).sheet_names


def test_companies_already_in_the_kingdom_sit_apart_and_stay_out_of_the_final_list():
    dfs = _dfs()
    tg = S.get(dfs, S.TARGETS)
    tg = pd.concat([tg, pd.DataFrame([{"Target ID": "TG-0003", "Country": "Testland", "Entity": "Gamma", "Priority": "B",
                                       "Recommended By": "Chambers", "KSA Presence": "active licence · Riyadh"}])], ignore_index=True)
    S.put(dfs, S.TARGETS, tg)
    raw = R.daily_bytes(dfs, ["Testland"])
    xl = pd.ExcelFile(io.BytesIO(raw))
    assert list(pd.read_excel(xl, R.FINAL_SHEET, header=3)["الجهة"]) == ["Alpha"]
    here = pd.read_excel(xl, R.KSA_SHEET, header=3)
    assert list(here["الجهة"]) == ["Gamma"] and list(here["لديها مقر بالسعودية؟"]) == ["نعم"]
    # uploading keeps the stored detail; answering لا in the file clears it
    LD.ingest(dfs, raw)
    assert S.get(dfs, S.TARGETS).set_index("Entity").at["Gamma", "KSA Presence"] == "active licence · Riyadh"
    from openpyxl import load_workbook
    wb = load_workbook(io.BytesIO(raw))
    ws = wb[R.KSA_SHEET]
    ws.cell(5, [c.value for c in ws[4]].index("لديها مقر بالسعودية؟") + 1, "لا")
    buf = io.BytesIO()
    wb.save(buf)
    LD.ingest(dfs, buf.getvalue())
    assert not S.clean(S.get(dfs, S.TARGETS).set_index("Entity").at["Gamma", "KSA Presence"])
    # and the master keeps the field
    S.put(dfs, S.TARGETS, tg)
    back = {}
    LD.ingest(back, R.master_bytes(dfs))
    assert S.get(back, S.TARGETS).set_index("Entity").at["Gamma", "KSA Presence"] == "active licence · Riyadh"
