# Tests for the files library: listing, linking minutes to meetings, searching, and taking in a zip package safely.
# Synthetic data only.
import io
import zipfile

from modules.initiative import library as LIB
from modules.initiative import store as S


def _zip(entries):
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as zf:
        for name, data in entries:
            zf.writestr(name, data)
    return buf.getvalue()


def test_package_lands_in_its_folders_and_is_listed(tmp_path):
    rep = LIB.add_package(_zip([("files/meetings/minutes/وقائع_اجتماع.docx", b"a"), ("files/countries/Azerbaijan/deck.pptx", b"bb"),
                                ("initiative/tracker.xlsx", b"c")]), tmp_path)
    assert rep == {"added": 3, "same": 0, "skipped": []}
    df = LIB.index(tmp_path)
    assert set(df["Path"]) == {"meetings/minutes/وقائع_اجتماع.docx", "countries/Azerbaijan/deck.pptx", "initiative/tracker.xlsx"}
    row = df[df["Name"] == "deck.pptx"].iloc[0]
    assert (row["Section"], row["Group"], row["Kind"]) == ("ملفات الدول", "Azerbaijan", "PowerPoint")
    assert LIB.read("countries/Azerbaijan/deck.pptx", tmp_path) == b"bb"


def test_same_file_is_not_duplicated_and_a_changed_one_keeps_both(tmp_path):
    LIB.add_package(_zip([("files/initiative/a.xlsx", b"one")]), tmp_path)
    assert LIB.add_package(_zip([("files/initiative/a.xlsx", b"one")]), tmp_path)["same"] == 1
    assert LIB.add_package(_zip([("files/initiative/a.xlsx", b"two")]), tmp_path)["added"] == 1
    assert sorted(LIB.index(tmp_path)["Name"]) == ["a.xlsx", "a_2.xlsx"]


def test_package_cannot_write_outside_the_files_folder(tmp_path):
    root = tmp_path / "files"
    rep = LIB.add_package(_zip([("../evil.txt", b"x"), ("/abs/evil.txt", b"x"), ("files/../../evil.txt", b"x"), ("files/.hidden/x.txt", b"x"),
                                ("files/entities/ok.pdf", b"x")]), root)
    assert rep["added"] == 1 and len(rep["skipped"]) == 4
    assert [p.name for p in tmp_path.rglob("*") if p.is_file()] == ["ok.pdf"]
    assert LIB.read("../evil.txt", root) is None


def test_minutes_show_their_meeting_and_search_narrows(tmp_path):
    LIB.add_files([("m1.docx", b"a")], "meetings/minutes", tmp_path)
    LIB.add_files([("Baku deck.pptx", b"b")], "countries/Azerbaijan", tmp_path)
    dfs = {}
    en = S.get(dfs, S.ENGAGEMENTS)
    en.loc[0, ["Engagement ID", "Date", "Country", "Minutes File"]] = ["EN-0001", "2026-12-14", "Azerbaijan", "meetings/minutes/m1.docx"]
    S.put(dfs, S.ENGAGEMENTS, en)
    assert LIB.linked(dfs) == {"meetings/minutes/m1.docx": "EN-0001 · 2026-12-14 · Azerbaijan"}
    df = LIB.index(tmp_path)
    assert list(LIB.search(df, "baku")["Name"]) == ["Baku deck.pptx"]
    assert list(LIB.search(df, "", section="وقائع الاجتماعات")["Name"]) == ["m1.docx"]
    assert len(LIB.search(df, "deck m1")) == 0
