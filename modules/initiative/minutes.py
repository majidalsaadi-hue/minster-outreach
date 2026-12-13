# Meeting document (any format) → approved «وقائع» minutes, the meeting on the entity card,
# and its actions as tasks. Both the source and the minutes are kept on this computer.

from datetime import date

import pandas as pd
import streamlit as st

from modules.initiative import store as S
from modules.initiative import entities as E
from modules.initiative import ai as AI
from modules.initiative import docgen as D
from modules.initiative.cards import add_task, _save, _L, _v
from modules.initiative.decks import today_ar

DRAFT = "gi_min_draft"
_DAYS = ["الاثنين", "الثلاثاء", "الأربعاء", "الخميس", "الجمعة", "السبت", "الأحد"]


def _match(ents: pd.DataFrame, names: list, country: str):
    """Best entity key for the names the minutes mention (same country first)."""
    norm = {k: S.norm(n) for k, n in zip(ents["Key"], ents["Name"])}
    want = [S.norm(n) for n in names or [] if S.clean(n)]
    pool = ents if not country else pd.concat([ents[ents["Country"] == country], ents[ents["Country"] != country]])
    for w in want:
        for k in pool["Key"]:
            v = norm[k]
            if v and w and (v == w or (len(v) > 3 and (v in w or w in v))):
                return k
    return ""


def render(dfs: dict, lang: str):
    st.markdown(_L(lang, "### 📝 تحويل مستند اجتماع إلى وقائع", "### 📝 Turn a meeting document into minutes"))
    st.caption(_L(lang, "ارفع التفريغ أو الملاحظات أو المحضر بأي صيغة. تخرج الوقائع على النموذج المعتمد، "
                        "وتنتقل المهام لبطاقة الجهة وللماستر، وتُحفظ نسخة دائمة.",
                  "Upload notes or a transcript in any format; minutes follow the approved template."))
    files = st.file_uploader(_L(lang, "مستند الاجتماع", "Meeting document"), accept_multiple_files=True,
                             type=["docx", "pdf", "txt", "pptx", "xlsx", "png", "jpg", "jpeg", "md"], key="gi_min_files")
    ctx = st.text_input(_L(lang, "سياق إضافي (اختياري)", "Extra context (optional)"), key="gi_min_ctx")
    key = AI.get_key(st.session_state)
    if st.button(_L(lang, "✨ إعداد الوقائع", "✨ Draft minutes"), key="gi_min_go", disabled=not files or not key,
                 help=None if key else _L(lang, "أدخل مفتاح Claude API في تبويب الإعدادات", "Add the API key in Settings")):
        payload = [(f.name, f.getvalue()) for f in files]
        with st.spinner(_L(lang, "جارٍ إعداد الوقائع…", "Drafting…")):
            try:
                res = AI.minutes(key, payload, ctx)
                res["_src"] = "؛ ".join(D.keep("meetings/source", n, b) for n, b in payload)
                st.session_state[DRAFT] = res
            except Exception as e:
                st.error(_L(lang, f"تعذر إعداد الوقائع: {e}", f"Failed: {e}"))
    if st.button(_L(lang, "✍️ إدخال يدوي دون رفع مستند", "✍️ Type it in without a document"), key="gi_min_manual"):
        today = date.today()
        st.session_state[DRAFT] = {"title": "", "location": "اجتماع افتراضي", "day": _DAYS[today.weekday()],
                                   "date": today_ar(),
                                   "date_iso": today.isoformat(), "points": [], "tasks": [], "attendees": [],
                                   "country": st.session_state.get("gi_home_country") or ""}
    d = st.session_state.get(DRAFT)
    if d:
        review(dfs, d, lang)

    with st.expander(_L(lang, "📎 رفع وقائع معتمدة جاهزة (Word بالنموذج المعتمد)", "📎 Upload approved minutes (Word)")):
        st.caption(_L(lang, "لا يحتاج ذكاءً اصطناعياً: يُقرأ النموذج مباشرة، ويُسجل الاجتماع وتُضاف مهامه.",
                          "Read directly from the template; no AI needed."))
        ups = st.file_uploader(_L(lang, "ملفات الوقائع", "Minutes files"), type=["docx"], accept_multiple_files=True, key="gi_min_ready")
        ents = E.frame(dfs)
        labels = {"": _L(lang, "تعرّف تلقائي على المجلس", "Detect the council")} | {k: f"{n} · {c}" for k, n, c in zip(ents["Key"], ents["Name"], ents["Country"])}
        ent = st.selectbox(_L(lang, "الجهة المرتبطة", "Linked entity"), list(labels), format_func=labels.get, key="gi_min_ready_ent")
        if st.button(_L(lang, "تسجيل", "Load"), key="gi_min_ready_go", disabled=not ups):
            from modules.initiative import loader as LD
            n_m = n_t = 0
            for f in ups:
                kept = D.keep("meetings/minutes", f.name, f.getvalue())
                rep = LD.ingest_minutes(dfs, f.getvalue(), f.name, ent or None, kept)
                n_m += rep["meetings"]
                n_t += rep["tasks"]
            _save(dfs)
            st.success(_L(lang, f"سُجّل {n_m} اجتماع و{n_t} مهمة", f"{n_m} meetings, {n_t} tasks"))


def review(dfs: dict, d: dict, lang: str):
    ents = E.frame(dfs)
    with st.container(border=True):
        st.markdown(_L(lang, "**راجع الوقائع قبل الاعتماد**", "**Review before approving**"))
        c = st.columns([3, 1, 1, 1])
        title = c[0].text_input(_L(lang, "الموضوع", "Subject"), value=_v(d.get("title"), ""), key="gi_min_t")
        loc = c[1].text_input(_L(lang, "الموقع", "Location"), value=_v(d.get("location"), ""), key="gi_min_l")
        day = c[2].text_input(_L(lang, "اليوم", "Day"), value=_v(d.get("day"), ""), key="gi_min_d")
        dt = c[3].text_input(_L(lang, "التاريخ", "Date"), value=_v(d.get("date"), ""), key="gi_min_dt")
        pts = st.text_area(_L(lang, "أبرز النقاط (نقطة في كل سطر)", "Key points (one per line)"),
                           value="\n".join(d.get("points") or []), height=220, key="gi_min_p")
        st.markdown(_L(lang, "**التوجيهات والمهام**", "**Actions**"))
        tasks = pd.DataFrame([(list(t) + ["", "", "", ""])[:4] for t in d.get("tasks") or []] or [["", "", "", ""]],
                             columns=["المهمة", "المسؤول", "الأولوية", "تاريخ الإنجاز"])
        tasks = st.data_editor(tasks, num_rows="dynamic", hide_index=True, use_container_width=True, key="gi_min_tk",
                               column_config={"الأولوية": st.column_config.SelectboxColumn(options=S.TASK_PRIORITIES),
                                              "المهمة": st.column_config.TextColumn(width="large")})
        st.markdown(_L(lang, "**الحضور**", "**Attendees**"))
        att = pd.DataFrame([(list(a) + ["", ""])[:2] for a in d.get("attendees") or []] or [["", ""]], columns=["الاسم", "الوظيفة"])
        att = st.data_editor(att, num_rows="dynamic", hide_index=True, use_container_width=True, key="gi_min_att")
        c = st.columns(3)
        types = list(S.ENGAGEMENT_TYPES)
        mtype = c[0].selectbox(_L(lang, "نوع الاجتماع", "Meeting type"), types,
                               index=types.index(d["meeting_type"]) if d.get("meeting_type") in types else 0, key="gi_min_ty")
        guess = _match(ents, (d.get("entities") or []) + [d.get("counterpart") or ""], S.clean(d.get("country")) or "")
        labels = {"": "—"} | {k: f"{n} · {c_}" for k, n, c_ in zip(ents["Key"], ents["Name"], ents["Country"])}
        keys = list(labels)
        ent = c[1].selectbox(_L(lang, "الجهة المرتبطة (بطاقتها تُحدَّث)", "Linked entity (its card updates)"), keys,
                             index=keys.index(guess) if guess in keys else 0, format_func=labels.get, key="gi_min_ent")
        iso = c[2].text_input(_L(lang, "التاريخ (YYYY-MM-DD)", "Date (YYYY-MM-DD)"),
                              value=_v(d.get("date_iso"), date.today().isoformat()), key="gi_min_iso")
        spec = {"title": title, "location": loc, "day": day, "date": dt,
                "points": [p.strip() for p in pts.split("\n") if p.strip()],
                "tasks": [[_v(r["المهمة"], ""), _v(r["المسؤول"], ""), _v(r["الأولوية"], ""), _v(r["تاريخ الإنجاز"], "")]
                          for _, r in tasks.iterrows() if S.clean(r["المهمة"])],
                "attendees": [[_v(r["الاسم"], ""), _v(r["الوظيفة"], "")] for _, r in att.iterrows() if S.clean(r["الاسم"])]}
        a, b = st.columns(2)
        if a.button(_L(lang, "✅ اعتماد وحفظ", "✅ Approve and save"), key="gi_min_ok", type="primary"):
            eid = approve(dfs, spec, d, ent, mtype, iso)
            st.session_state[DRAFT] = None
            st.session_state["gi_min_last"] = eid
            st.success(_L(lang, f"حُفظت الوقائع ({eid}) وأضيفت {len(spec['tasks'])} مهمة", f"Saved {eid}"))
            st.rerun()
        if b.button(_L(lang, "إلغاء", "Discard"), key="gi_min_cancel"):
            st.session_state[DRAFT] = None
            st.rerun()
    last = st.session_state.get("gi_min_last")
    if last:
        en = S.get(dfs, S.ENGAGEMENTS)
        hit = en[en["Engagement ID"] == last]
        if not hit.empty and D.load(S.clean(hit.iloc[0]["Minutes File"])):
            st.download_button(_L(lang, "⬇️ تنزيل الوقائع (Word)", "⬇️ Download minutes"), data=D.load(hit.iloc[0]["Minutes File"]),
                               file_name=hit.iloc[0]["Minutes File"].split("/")[-1], key="gi_min_dl_last")


def approve(dfs, spec, d, ent_key, mtype, iso) -> str:
    """Write the minutes, keep a copy, log the meeting, turn actions into tasks, update the card."""
    doc = D.minutes_docx(spec)
    name = f"وقائع_{iso}_{(spec['title'] or 'اجتماع')[:60]}.docx"
    rel = D.keep("meetings/minutes", name, doc)
    table, idx, r = E.record(dfs, ent_key) if ent_key else (None, None, None)
    ent_name = (S.clean(r.get("Entity")) or S.clean(r.get("Council"))) if r is not None else S.clean(d.get("counterpart"))
    country = S.clean(r.get("Country")) if r is not None else S.clean(d.get("country"))
    en = S.get(dfs, S.ENGAGEMENTS)
    eid = S.next_id(en, "Engagement ID", "EN")
    row = {c: None for c in en.columns}
    row.update({"Engagement ID": eid, "Date": iso, "Type": mtype, "Country": country, "Counterpart": ent_name or spec["title"],
                "Linked Target": ent_key if table == S.TARGETS else None, "Entity Key": ent_key or None,
                "Channel": "افتراضي" if "افتراض" in (spec["location"] or "") else "حضوري",
                "MISA Attendees": "، ".join(a[0] for a in spec["attendees"]) or None,
                "Summary": S.clean(d.get("summary")) or (spec["points"][0] if spec["points"] else None),
                "Decisions": "\n".join(spec["points"]) or None,
                "Next Steps": "\n".join(t[0] for t in spec["tasks"]) or None,
                "Status": "مفتوح" if spec["tasks"] else "مغلق", "Minutes File": rel, "Source File": d.get("_src")})
    S.put(dfs, S.ENGAGEMENTS, pd.concat([en, pd.DataFrame([row])], ignore_index=True))
    for t in spec["tasks"]:
        due = t[3] if len(str(t[3])) == 10 and str(t[3])[4] == "-" else None
        add_task(dfs, ent_key or None, ent_name, country, t[0], t[1] or None, due, t[2] or None, eid)
    if table == S.TARGETS:
        tg = S.get(dfs, S.TARGETS)
        tg.at[idx, "Status"] = "تم الاجتماع" if tg.at[idx, "Status"] in (None, "", "لم يبدأ", "مهتم", "اجتماع مؤكد") or pd.isna(tg.at[idx, "Status"]) else tg.at[idx, "Status"]
        tg.at[idx, "Contacted"] = "نعم"
        if spec["tasks"]:
            tg.at[idx, "Next Step"] = spec["tasks"][0][0]
            if spec["tasks"][0][3]:
                tg.at[idx, "Next Step Date"] = spec["tasks"][0][3]
        tg.at[idx, "Last Updated"] = S.today()
        S.put(dfs, S.TARGETS, tg)
    _save(dfs)
    return eid
