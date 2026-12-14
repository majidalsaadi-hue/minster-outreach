# The files library: every document kept on this computer (~/.misa_crm/files), shown in one place.
# Minutes, country decks, company cards and follow-up workbooks can be found, downloaded and added here.
# Files never leave this computer and are never part of the repository.

import io
import re
import zipfile
from datetime import datetime
from pathlib import Path, PurePosixPath

import pandas as pd
import streamlit as st

from modules.initiative import docgen as D
from modules.initiative import store as S
from modules.initiative.cards import _L

SECTIONS = {"meetings/minutes": "وقائع الاجتماعات", "meetings/source": "مستندات الاجتماعات", "countries": "ملفات الدول",
            "entities": "ملفات الجهات والشركات", "opportunities": "ملفات الفرص", "initiative": "عروض المبادرة وملفات المتابعة",
            "templates": "القوالب والعروض الأساسية"}
KINDS = {".docx": "Word", ".pptx": "PowerPoint", ".xlsx": "Excel", ".pdf": "PDF", ".csv": "CSV", ".txt": "نص",
         ".png": "صورة", ".jpg": "صورة", ".jpeg": "صورة"}
COLS = ["Section", "Group", "Name", "Kind", "Size KB", "Modified", "Path"]
MAX_FILE = 200 * 1024 * 1024


def _root(root=None) -> Path:
    return Path(root) if root else D.FILES


def _section(rel: str):
    """('وقائع الاجتماعات', group) for a path relative to the files folder."""
    parts = PurePosixPath(rel).parts
    for key, label in SECTIONS.items():
        k = tuple(key.split("/"))
        if parts[:len(k)] == k:
            rest = parts[len(k):-1]
            return label, " / ".join(rest)
    return "أخرى", " / ".join(parts[:-1])


def index(root=None) -> pd.DataFrame:
    """Every kept file, newest first."""
    base, rows = _root(root), []
    if base.exists():
        for p in base.rglob("*"):
            if not p.is_file() or p.name.startswith("."):
                continue
            rel = p.relative_to(base).as_posix()
            sec, grp = _section(rel)
            stt = p.stat()
            rows.append({"Section": sec, "Group": grp, "Name": p.name, "Kind": KINDS.get(p.suffix.lower(), p.suffix.lstrip(".").upper()),
                         "Size KB": round(stt.st_size / 1024), "Modified": datetime.fromtimestamp(stt.st_mtime).strftime("%Y-%m-%d %H:%M"),
                         "Path": rel})
    df = pd.DataFrame(rows, columns=COLS)
    return df.sort_values(["Modified", "Name"], ascending=[False, True]).reset_index(drop=True)


def linked(dfs: dict) -> dict:
    """Minutes path -> 'EN-0003 · 2026-12-09 · Azerbaijan', so a file shows the meeting it belongs to."""
    out, en = {}, S.get(dfs, S.ENGAGEMENTS)
    for _, r in en.iterrows():
        rel = S.clean(r.get("Minutes File"))
        if rel:
            out[str(rel).replace("\\", "/")] = " · ".join(str(x) for x in (S.clean(r.get("Engagement ID")), S.clean(r.get("Date")), S.clean(r.get("Country"))) if x)
    return out


def search(df: pd.DataFrame, text="", section=None, group=None) -> pd.DataFrame:
    out = df
    if section:
        out = out[out["Section"] == section]
    if group:
        out = out[out["Group"] == group]
    for w in str(text or "").split():
        out = out[out["Path"].str.contains(re.escape(w), case=False, regex=True)]
    return out


def _safe(name: str):
    """A clean relative path under the files folder, or None when the entry must be skipped."""
    parts = [x for x in PurePosixPath(str(name).replace("\\", "/")).parts if x not in ("", ".")]
    if parts and parts[0] == "files":
        parts = parts[1:]
    if not parts or any(x == ".." or x.startswith(".") or ":" in x for x in parts) or str(name).startswith("/"):
        return None
    return [re.sub(r'[\\:*?"<>|]+', "_", x).strip() or "file" for x in parts]


def add_package(data: bytes, root=None) -> dict:
    """Unpack a zip of files into the files folder. Same name and same content is skipped; a different file keeps both."""
    base, rep = _root(root), {"added": 0, "same": 0, "skipped": []}
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        for info in zf.infolist():
            if info.is_dir():
                continue
            parts = _safe(info.filename)
            if parts is None or info.file_size > MAX_FILE or (info.external_attr >> 16) & 0o170000 == 0o120000:
                rep["skipped"].append(info.filename)
                continue
            blob = zf.read(info)
            target = base.joinpath(*parts)
            if target.exists() and target.read_bytes() == blob:
                rep["same"] += 1
                continue
            D_keep(base, "/".join(parts[:-1]), parts[-1], blob)
            rep["added"] += 1
    return rep


def D_keep(base: Path, kind: str, name: str, data: bytes) -> str:
    folder = base / kind if kind else base
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / name
    stem, suf, n = path.stem, path.suffix, 1
    while path.exists():
        n += 1
        path = folder / f"{stem}_{n}{suf}"
    path.write_bytes(data)
    return path.relative_to(base).as_posix()


def add_files(payload: list, kind: str, root=None) -> list:
    """payload: [(name, bytes)] saved under one folder, e.g. 'countries/Azerbaijan'."""
    kind = "/".join(_safe(kind) or ["other"])
    return [D_keep(_root(root), kind, (_safe(n) or ["file"])[-1], b) for n, b in payload]


def read(rel: str, root=None):
    parts = _safe(rel)
    if parts is None:
        return None
    p = _root(root).joinpath(*parts)
    return p.read_bytes() if p.is_file() else None


def folder_choices(dfs: dict) -> dict:
    """Label -> folder, for adding files by hand."""
    out = {"عروض المبادرة وملفات المتابعة": "initiative", "وقائع الاجتماعات": "meetings/minutes", "ملفات الجهات والشركات": "entities"}
    cs = S.get(dfs, S.COUNTRIES)
    if not cs.empty:
        cs = cs[cs["Phase"].astype(str).str.strip().ne("") & cs["Phase"].notna()] if "Phase" in cs else cs
        for _, r in cs.iterrows():
            c = S.clean(r.get("Country"))
            if c:
                out[f"دولة: {S.clean(r.get('Country (AR)')) or c}"] = f"countries/{c}"
    return out


# ── the page ─────────────────────────────────────────────────────────────────
def render(dfs, lang):
    st.caption(_L(lang, "كل ما حُفظ على هذا الجهاز من وقائع وعروض وبطاقات وملفات متابعة. الملفات تبقى على جهازك ولا تُرفع إلى أي مكان.",
                  "Everything kept on this computer. Files stay on this computer."))
    with st.expander(_L(lang, "➕ إضافة ملفات", "➕ Add files"), expanded=index().empty):
        pk = st.file_uploader(_L(lang, "حزمة ملفات مضغوطة (zip): تُوزَّع على مجلداتها تلقائياً", "A zip package"), type=["zip"], key="gi_lib_zip")
        if pk is not None and st.button(_L(lang, "📦 إدخال الحزمة", "📦 Add the package"), key="gi_lib_zip_go", type="primary"):
            try:
                rep = add_package(pk.getvalue())
                st.success(_L(lang, f"أُضيف {rep['added']} ملفاً، و{rep['same']} موجودة من قبل.", f"Added {rep['added']}, {rep['same']} already there."))
                if rep["skipped"]:
                    st.warning(_L(lang, "لم تُدخل: ", "Skipped: ") + "، ".join(rep["skipped"][:10]))
            except zipfile.BadZipFile:
                st.error(_L(lang, "الملف ليس حزمة zip سليمة.", "Not a valid zip."))
        choices = folder_choices(dfs)
        a, b = st.columns([2, 3])
        where = a.selectbox(_L(lang, "أو ملفات مفردة إلى", "Or single files to"), list(choices), key="gi_lib_where")
        ups = b.file_uploader(_L(lang, "الملفات", "Files"), accept_multiple_files=True, key="gi_lib_files",
                              type=["pdf", "docx", "pptx", "xlsx", "csv", "txt", "png", "jpg", "jpeg"])
        if ups and st.button(_L(lang, "💾 حفظ الملفات", "💾 Save"), key="gi_lib_files_go"):
            n = len(add_files([(f.name, f.getvalue()) for f in ups], choices[where]))
            st.success(_L(lang, f"حُفظ {n} ملفاً.", f"Saved {n}."))
    df = index()
    if df.empty:
        st.info(_L(lang, "لا ملفات محفوظة بعد. أدخل حزمة الملفات من «إضافة ملفات».", "No files yet."))
        return
    m = st.columns(4)
    m[0].metric(_L(lang, "الملفات", "Files"), len(df))
    m[1].metric(_L(lang, "وقائع الاجتماعات", "Minutes"), int((df["Section"] == SECTIONS["meetings/minutes"]).sum()))
    m[2].metric(_L(lang, "ملفات الدول", "Country files"), int((df["Section"] == SECTIONS["countries"]).sum()))
    m[3].metric(_L(lang, "الحجم (MB)", "Size (MB)"), round(df["Size KB"].sum() / 1024, 1))
    f = st.columns([2, 2, 3])
    ALL = _L(lang, "الكل", "All")
    sec = f[0].selectbox(_L(lang, "القسم", "Section"), [ALL] + sorted(df["Section"].unique()), key="gi_lib_sec")
    pool = df if sec == ALL else df[df["Section"] == sec]
    grp = f[1].selectbox(_L(lang, "الدولة أو المجلد", "Country or folder"), [ALL] + sorted(x for x in pool["Group"].unique() if x), key="gi_lib_grp")
    txt = f[2].text_input(_L(lang, "بحث في الاسم", "Search by name"), key="gi_lib_q")
    hit = search(df, txt, None if sec == ALL else sec, None if grp == ALL else grp)
    links = linked(dfs)
    st.caption(_L(lang, f"{len(hit)} ملفاً", f"{len(hit)} files"))
    for (s, g), part in hit.groupby(["Section", "Group"], sort=True):
        st.markdown(f"**{s}{' · ' + g if g else ''}** ({len(part)})")
        for _, r in part.iterrows():
            c = st.columns([6, 2, 2])
            note = links.get(r["Path"])
            c[0].markdown(f"{r['Name']}" + (f"  \n:gray[{note}]" if note else ""))
            c[1].caption(f"{r['Kind']} · {r['Size KB']:,} KB · {r['Modified'][:10]}")
            # A file is read only when asked for, so the page stays light with large decks.
            if st.session_state.get("gi_lib_open") == r["Path"]:
                data = read(r["Path"])
                if data is not None:
                    c[2].download_button(_L(lang, "⬇️ حفظ الملف", "⬇️ Save file"), data=data, file_name=r["Name"], key="gi_lib_dl_" + r["Path"], type="primary")
            elif c[2].button(_L(lang, "تجهيز للتنزيل", "Prepare download"), key="gi_lib_get_" + r["Path"]):
                st.session_state["gi_lib_open"] = r["Path"]
                st.rerun()
