# The home page: where the day starts. One country at a time is guided by the ten approved steps,
# and three actions cover the daily work: record a meeting, update follow-ups, get the outputs.

from datetime import date, timedelta

import pandas as pd
import streamlit as st

from modules.initiative import store as S
from modules.initiative import guide as G
from modules.initiative import followup as F
from modules.initiative import minutes as MINUTES
from modules.initiative import reports as R
from modules.initiative import decks as K
from modules.initiative import smart as SM
from modules.initiative import library as LIB
from modules.initiative.cards import _save, _L

XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
PPTX = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
ICON = {G.DONE: "✅", G.RUNNING: "🟡", G.IDLE: "⚪"}


def render(dfs, lang):
    today = date.today()
    sm = G.follow_summary(dfs, today)
    en = S.get(dfs, S.ENGAGEMENTS)
    start = F.week_start(F.week_no(today))
    week = sum(1 for d in en["Date"].map(F._d) if d and start <= d < start + timedelta(days=7))
    st.markdown(f"### 🏠 {_L(lang, 'اليوم', 'Today')} · {F.week_label()}")
    k = st.columns(5)
    k[0].metric(_L(lang, "مهام مفتوحة", "Open tasks"), sm["open"])
    k[1].metric(_L(lang, "متأخرة عن موعدها", "Past due"), sm["late"])
    k[2].metric(_L(lang, "بلا متابعة منذ 3 أيام", "No follow-up for 3 days"), sm["stale"])
    k[3].metric(_L(lang, "قوائم الشركات المستلمة", "Lists received"), f"{sm['lists_received']} / {sm['lists']}")
    k[4].metric(_L(lang, "اجتماعات هذا الأسبوع", "Meetings this week"), week)

    _attention(dfs, lang, today)
    _guide(dfs, lang, today)
    st.markdown("---")
    a, b, d, e, c, g = st.tabs([_L(lang, "📝 سجّل اجتماعاً", "📝 Record a meeting"), _L(lang, "✅ متابعة اليوم", "✅ Today's follow-ups"),
                             _L(lang, "👥 من يعمل ماذا", "👥 Who does what"), _L(lang, "📥 استقبال قائمة شركات", "📥 Take in a company list"),
                             _L(lang, "📤 المخرجات", "📤 Outputs"), _L(lang, "📚 مكتبة الملفات", "📚 Files library")])
    with g:
        LIB.render(dfs, lang)
    with d:
        _who(dfs, lang, today)
    with e:
        _intake(dfs, lang, today)
    with a:
        st.caption(_L(lang, "إدخال واحد يكفي: تخرج الوقائع على القالب المعتمد، وتدخل مهامها في متابعة اليوم وملف المتابعة، وتتحدث بطاقة الجهة وخطوات الدولة.",
                          "One entry: minutes, tasks, the entity card and the country steps all update."))
        MINUTES.render(dfs, lang)
    with b:
        _followups(dfs, lang, today)
    with c:
        _outputs(dfs, lang)


# ── what needs attention, what disagrees, and the special files ──────────────
_MARK = {SM.HIGH: "🔴", SM.MID: "🟠", SM.LOW: "⚪"}


def _attention(dfs, lang, today):
    items = SM.attention(dfs, today)
    st.markdown(_L(lang, "#### 🔔 ما يحتاج انتباهك اليوم", "#### 🔔 What needs your attention today"))
    if not items:
        st.success(_L(lang, "لا شيء عاجل اليوم.", "Nothing pressing today."))
    for it in items[:8]:
        st.markdown(f"{_MARK[it['level']]} **{it['title']}**  \n{it['detail']} · _{it['where']}_")
    if len(items) > 8:
        st.caption(_L(lang, f"و{len(items) - 8} بند آخر أقل أولوية.", f"{len(items) - 8} more, lower priority."))
    sp = SM.special_files(dfs, today)
    if len(sp):
        with st.expander(_L(lang, f"🗂 ملفات خاصة خارج المراحل ({len(sp)})", f"🗂 Special files outside the phases ({len(sp)})")):
            st.caption(_L(lang, "دول مستبعدة من ترتيب المراحل وتُدار ملفاً خاصاً، ولا تدخل في مؤشرات المراحل.", "Countries handled outside the phases."))
            st.dataframe(sp, hide_index=True, use_container_width=True)
    cf = SM.conflicts(dfs, today)
    if cf:
        with st.expander(_L(lang, f"⚠️ كشف التعارض ({len(cf)})", f"⚠️ Conflicts in the data ({len(cf)})")):
            st.dataframe(pd.DataFrame(cf).rename(columns={"kind": "النوع", "text": "التعارض", "fix": "المطلوب"}), hide_index=True, use_container_width=True)
    st.markdown("---")


# ── who does what ────────────────────────────────────────────────────────────
def _who(dfs, lang, today):
    board = SM.who_does_what(dfs, today)
    if board.empty:
        st.caption(_L(lang, "تظهر اللوحة فور تسجيل أول مهمة.", "The board shows once a task exists."))
        return
    st.caption(_L(lang, "كل مهمة لها جهة منفذة: وكالة أو هيئة أو اتحاد أو فريق. الجهة تُقترح من نص المهمة، وتعدّلها من الجدول أدناه.",
                      "Each task has a carrying entity, suggested from its wording and editable below."))
    st.dataframe(board, hide_index=True, use_container_width=True)
    tk = SM.task_frame(dfs, today)
    names = G.country_names(dfs)
    f = st.columns(3)
    pick = f[0].multiselect(_L(lang, "الجهة المنفذة", "Carrying entity"), list(board["الجهة المنفذة"]), key="gi_who_e")
    only = f[1].radio(_L(lang, "العرض", "Show"), ["open", "late", "all"], horizontal=True, key="gi_who_s",
                      format_func=lambda x: {"open": _L(lang, "المفتوحة", "Open"), "late": _L(lang, "المتأخرة", "Late"), "all": _L(lang, "الكل", "All")}[x])
    v = tk if only == "all" else tk[tk["Late"]] if only == "late" else tk[tk["Open"]]
    if pick:
        v = v[v["Owner Entity"].isin(pick)]
    e = v[["Task ID", "Owner Entity", "Owner", "Country", "Entity", "Task", "Due Date", "Status"]].copy()
    e["Country"] = e["Country"].map(lambda x: names.get(x, x))
    e["Task"] = [("⏰ " if l else "") + str(t) for t, l in zip(e["Task"], v["Late"])]
    ed = st.data_editor(e.astype(object).where(e.notna(), None), hide_index=True, use_container_width=True, key=f"gi_who_ed_{only}",
                        disabled=["Task ID", "Owner", "Country", "Entity", "Task", "Due Date", "Status"],
                        column_config={"Task ID": st.column_config.TextColumn("المعرف", width="small"),
                                       "Owner Entity": st.column_config.SelectboxColumn("الجهة المنفذة", options=SM.OWNER_ENTITIES),
                                       "Owner": st.column_config.TextColumn("المسؤول"), "Country": st.column_config.TextColumn("الدولة"),
                                       "Entity": st.column_config.TextColumn("الجهة أو الاجتماع"), "Task": st.column_config.TextColumn("المهمة", width="large"),
                                       "Due Date": st.column_config.TextColumn("الموعد"), "Status": st.column_config.TextColumn("الحالة")})
    if st.button(_L(lang, "💾 حفظ الجهات المنفذة", "💾 Save carrying entities"), key="gi_who_save", type="primary"):
        n = SM.set_owner_entities(dfs, ed)
        _save(dfs)
        st.success(_L(lang, f"حُدّثت {n} مهمة", f"{n} tasks updated"))
        st.rerun()


# ── intake of a company list ─────────────────────────────────────────────────
def _intake(dfs, lang, today):
    st.caption(_L(lang, "وصلتك قائمة شركات من مجلس أو نظير؟ ارفعها أو الصقها: تُضاف الشركات مستهدفين، وتُفتح مهامها على الجهات المنفذة، "
                        "ويخرج ملف المتابعة بصفحتي الامتثال والفرص، وبطاقة لكل شركة على العرض المعتمد.",
                      "Upload or paste a company list: targets, tasks, the workbook and a card per company follow."))
    cs = S.get(dfs, S.COUNTRIES)
    names = G.country_names(dfs)
    f = st.columns([2, 3, 2])
    country = f[0].selectbox(_L(lang, "الدولة", "Country"), list(cs["Country"]), format_func=lambda x: names.get(x, x), key="gi_in_c")
    source = f[1].text_input(_L(lang, "مصدر القائمة", "Source of the list"), key="gi_in_src", placeholder="قائمة الجانب النظير في مجلس الأعمال")
    rec = f[2].selectbox(_L(lang, "موصى به من", "Recommended by"), [""] + R.RECOMMENDERS, key="gi_in_rec")
    special = st.checkbox(_L(lang, "ملف خاص خارج المراحل (دولة مستبعدة من الخطة)", "Special file outside the phases"), key="gi_in_sp",
                          value=bool(country) and "مستبعد" in str(cs.set_index("Country").at[country, "Phase"] if country in set(cs["Country"]) else ""))
    up = st.file_uploader(_L(lang, "ملف القائمة (Excel أو CSV): الشركة، القطاع، ما يطرحه، ملاحظات، مسار سريع، الامتثال", "The list (Excel or CSV)"),
                          type=["xlsx", "csv"], key="gi_in_up")
    text = st.text_area(_L(lang, "أو الصق القائمة: شركة في كل سطر، ثم نقطة أو نقطتان وما تطرحه", "Or paste it: one company per line"), key="gi_in_txt", height=120)
    rows = None
    try:
        rows = SM.parse_list(up.getvalue(), up.name) if up is not None else SM.parse_text(text) if text.strip() else None
    except Exception as ex:
        st.error(_L(lang, f"تعذرت قراءة القائمة: {ex}", f"Cannot read the list: {ex}"))
    if rows is not None and len(rows):
        st.dataframe(rows.rename(columns={"Entity": "الشركة", "Sector": "القطاع", "Offer": "ما يطرحه", "Note": "ملاحظات", "Fast": "مسار سريع", "Compliance": "الامتثال"}),
                     hide_index=True, use_container_width=True)
        if st.button(_L(lang, f"➕ أضف {len(rows)} شركة وافتح مهامها", f"➕ Add {len(rows)} companies and open their tasks"), key="gi_in_go", type="primary",
                     disabled=not source.strip()):
            out = SM.intake(dfs, rows, country, source.strip(), rec or None, special, today)
            _save(dfs)
            st.success(_L(lang, f"أضيفت {out['added']} شركة، وحُدّثت {out['updated']}، وفُتحت {out['tasks']} مهمة.",
                              f"{out['added']} added, {out['updated']} updated, {out['tasks']} tasks opened."))
        if not source.strip():
            st.caption(_L(lang, "اكتب مصدر القائمة أولاً: يُحفظ مع كل شركة ولا يتغير لاحقاً.", "Enter the source first."))
    st.markdown(_L(lang, "##### مخرجات القائمة", "##### Outputs of the list"))
    n = int((S.get(dfs, S.TARGETS)["Country"] == country).sum())
    o = st.columns(2)
    with o[0]:
        _offer("in_x", _L(lang, "📊 ملف المتابعة مع الامتثال والفرص", "📊 Workbook with compliance and opportunities"),
               lambda: SM.list_workbook(dfs, country), f"المتابعة_اليومية_{names.get(country, country)}.xlsx", XLSX, lang, disabled=n == 0)
    with o[1]:
        base = st.file_uploader(_L(lang, "عرض البطاقات المعتمد (فيه صفحة عنوانها «بطاقة شركة»)", "The approved cards deck"), type=["pptx"], key="gi_in_base")
        _offer("in_p", _L(lang, "🗂 بطاقات الشركات", "🗂 Company cards"),
               lambda: SM.cards_pptx(dfs, country, base.getvalue()), f"بطاقات_شركات_{names.get(country, country)}.pptx", PPTX, lang,
               disabled=n == 0 or base is None, help_=_L(lang, "العرض يبقى على جهازك ولا يُحفظ في المستودع.", "The deck stays on your computer."))


# ── the ten steps ────────────────────────────────────────────────────────────
def _guide(dfs, lang, today):
    names = G.country_names(dfs)
    options = G.active_countries(dfs)
    if not options:
        st.info(_L(lang, "حدّد مراحل الدول في «الدول والمراحل» لتظهر خطواتها هنا.", "Set country phases to see their steps here."))
        return
    st.markdown(_L(lang, "#### 🧭 أين وصلنا: الخطوات العشر", "#### 🧭 Where we are: the ten steps"))
    c = st.columns([2, 5])
    country = c[0].selectbox(_L(lang, "الدولة", "Country"), options, format_func=lambda x: names.get(x, x), key="gi_home_country")
    fr = G.steps(dfs, country, today)
    n = G.current_step(fr)
    cur = fr.iloc[n - 1]
    c[1].info(_L(lang, f"**الخطوة الحالية: {n}. {cur['Step']}**  \nالمطلوب الآن: {cur['Action']}  \nمكانها في البرنامج: {cur['Where']}",
                     f"**Current step: {n}. {cur['Step']}**  \nNext: {cur['Action']}"))
    done = int((fr["Status"] == G.DONE).sum())
    st.progress(done / 10, text=_L(lang, f"اكتمل {done} من 10", f"{done} of 10 complete"))
    view = pd.DataFrame({"#": fr["No"], "الخطوة": fr["Step"], "الحالة": [f"{ICON[s]} {s}" for s in fr["Status"]],
                         "الوضع": fr["Evidence"], "المطلوب": [("" if s == G.DONE else a) for s, a in zip(fr["Status"], fr["Action"])],
                         "ملاحظة": fr["Note"]})
    st.dataframe(view, hide_index=True, use_container_width=True, column_config={"#": st.column_config.NumberColumn(width="small")})
    with st.expander(_L(lang, "تعديل حالة خطوة يدوياً", "Set a step by hand")):
        st.caption(_L(lang, "الحالة تُحسب من البيانات. عدّلها هنا فقط إذا كان الواقع مختلفاً، مثل اجتماع لم يُسجَّل بعد.",
                          "States come from the data. Override only when reality differs."))
        e = st.columns([2, 2, 4, 1])
        step = e[0].selectbox(_L(lang, "الخطوة", "Step"), list(range(1, 11)), format_func=lambda i: f"{i}. {G.STEPS[i - 1]}", index=n - 1, key="gi_home_step")
        auto = _L(lang, "حسب البيانات", "From the data")
        status = e[1].selectbox(_L(lang, "الحالة", "State"), [auto] + G.STATES, key="gi_home_step_s")
        note = e[2].text_input(_L(lang, "ملاحظة", "Note"), key="gi_home_step_n")
        e[3].write("")
        if e[3].button(_L(lang, "حفظ", "Save"), key="gi_home_step_go"):
            G.set_step(dfs, country, step, None if status == auto else status, note or None)
            _save(dfs)
            st.rerun()
    with st.expander(_L(lang, "كل الدول: الخطوة الحالية لكل دولة", "All countries")):
        st.dataframe(G.overview(dfs, today).drop(columns=["Country"]), hide_index=True, use_container_width=True,
                     column_config={"المكتمل": st.column_config.ProgressColumn(format="%d / 10", min_value=0, max_value=10)})


# ── today's follow-ups ───────────────────────────────────────────────────────
def _followups(dfs, lang, today):
    fr = G.follow_frame(dfs, today)
    if fr.empty:
        st.caption(_L(lang, "تظهر هنا المهام فور تسجيل أول اجتماع.", "Tasks show here once a meeting is recorded."))
        return
    names = G.country_names(dfs)
    f = st.columns(4)
    show = f[0].radio(_L(lang, "العرض", "Show"), ["due", "open", "all"], horizontal=True, key="gi_home_fshow",
                      format_func=lambda x: {"due": _L(lang, "يحتاج متابعة", "Needs follow-up"), "open": _L(lang, "المفتوحة", "Open"),
                                             "all": _L(lang, "الكل", "All")}[x])
    cty = f[1].multiselect(_L(lang, "الدولة", "Country"), sorted(fr["Country"].dropna().astype(str).unique()), format_func=lambda x: names.get(x, x), key="gi_home_fc")
    typ = f[2].multiselect(_L(lang, "نوع المتابعة", "Follow-up type"), G.FOLLOW_TYPES, key="gi_home_ft")
    who = f[3].multiselect(_L(lang, "مسؤول التنفيذ", "Owner"), sorted(fr["Owner"].dropna().astype(str).unique()), key="gi_home_fo")
    v = fr
    if show == "due":
        v = v[v["Stale"] | v["Late"]]
    elif show == "open":
        v = v[v["Status"] != "مكتملة"]
    if cty:
        v = v[v["Country"].astype(str).isin(cty)]
    if typ:
        v = v[v["Follow Type"].isin(typ)]
    if who:
        v = v[v["Owner"].astype(str).isin(who)]
    st.caption(_L(lang, f"{len(v)} مهمة · عدّل الحالة وتاريخ آخر متابعة والنتيجة والخطوة التالية ثم احفظ. ⏰ متأخرة عن موعدها.",
                      f"{len(v)} tasks · edit and save."))
    cols = ["Task ID", "Country", "Entity", "Task", "Follow Type", "Owner", "Status", "Last Follow-up", "Follow Result", "Next Step", "Concerned", "Follow Owner"]
    e = v[cols].copy()
    e["Country"] = e["Country"].map(lambda x: names.get(x, x))
    e["Task"] = [("⏰ " if l else "") + str(t) for t, l in zip(e["Task"], v["Late"])]
    e["Last Follow-up"] = pd.to_datetime(e["Last Follow-up"].map(F._d), errors="coerce").dt.date
    ed = st.data_editor(e.astype(object).where(e.notna(), None), hide_index=True, use_container_width=True, key=f"gi_home_fed_{show}",
                        disabled=["Task ID", "Country", "Entity", "Task"],
                        column_config={"Task ID": st.column_config.TextColumn("المعرف", width="small"), "Country": st.column_config.TextColumn("الدولة"),
                                       "Entity": st.column_config.TextColumn("الجهة أو الاجتماع"), "Task": st.column_config.TextColumn("المهمة", width="large"),
                                       "Follow Type": st.column_config.SelectboxColumn("نوع المتابعة", options=G.FOLLOW_TYPES),
                                       "Owner": st.column_config.TextColumn("مسؤول التنفيذ"),
                                       "Status": st.column_config.SelectboxColumn("الحالة", options=S.TASK_STATUSES),
                                       "Last Follow-up": st.column_config.DateColumn("آخر متابعة", format="DD/MM/YYYY"),
                                       "Follow Result": st.column_config.TextColumn("نتيجة المتابعة", width="large"),
                                       "Next Step": st.column_config.TextColumn("الخطوة التالية", width="large"),
                                       "Concerned": st.column_config.TextColumn("الجهة المعنية"),
                                       "Follow Owner": st.column_config.TextColumn("مسؤول المتابعة")})
    if st.button(_L(lang, "💾 حفظ المتابعة", "💾 Save follow-ups"), key="gi_home_fsave", type="primary"):
        n = save_followups(dfs, ed)
        _save(dfs)
        st.success(_L(lang, f"حُدّثت {n} مهمة", f"{n} tasks updated"))
        st.rerun()
    with st.expander(_L(lang, "📥 استلام تحديث الفريق (ملف المتابعة اليومي للجهات)", "📥 Read the team's follow-up file")):
        st.caption(_L(lang, "يرسل الفريق نسخته من الملف بعد تحديث الخانات الصفراء. تُحدَّث المهام بمعرفها، والصف الجديد دون معرف يُضاف مهمة جديدة.",
                          "Tasks update by ID; a row without an ID becomes a new task."))
        up = st.file_uploader(_L(lang, "ملف المتابعة", "Follow-up file"), type=["xlsx"], key="gi_home_fup")
        if up is not None and st.button(_L(lang, "تحديث من الملف", "Update from the file"), key="gi_home_fup_go"):
            try:
                rep = G.ingest(dfs, up.getvalue())
                _save(dfs)
                st.success(_L(lang, f"حُدّثت {rep['tasks_updated']} مهمة وأضيفت {rep['tasks_added']}", f"{rep['tasks_updated']} updated, {rep['tasks_added']} added"))
            except Exception as ex:
                st.error(_L(lang, f"تعذرت قراءة الملف: {ex}", f"Cannot read the file: {ex}"))


def save_followups(dfs, ed: pd.DataFrame) -> int:
    """Write the edited follow-up fields back to the tasks; a changed row with no follow-up date gets today's."""
    tk = S.get(dfs, S.TASKS)
    pos = {str(v): i for i, v in tk["Task ID"].items()}
    n = 0
    for _, x in ed.iterrows():
        i = pos.get(str(x["Task ID"]))
        if i is None:
            continue
        new = {"Follow Type": S.clean(x["Follow Type"]), "Owner": S.clean(x["Owner"]), "Status": S.clean(x["Status"]) or "مفتوحة",
               "Last Follow-up": F._iso(x["Last Follow-up"]), "Follow Result": S.clean(x["Follow Result"]), "Next Step": S.clean(x["Next Step"]),
               "Concerned": S.clean(x["Concerned"]), "Follow Owner": S.clean(x["Follow Owner"])}
        old = {k: (F._iso(tk.at[i, k]) if k == "Last Follow-up" else S.clean(tk.at[i, k])) for k in new}
        if not S.clean(tk.at[i, "Follow Type"]) and new["Follow Type"] == G.guess_type(tk.at[i, "Task"]):
            old["Follow Type"] = new["Follow Type"]                      # the default shown is not an edit
        if (old["Status"] or "مفتوحة") == new["Status"]:
            old["Status"] = new["Status"]
        if new == old:
            continue
        if new["Last Follow-up"] == old["Last Follow-up"] and (new["Follow Result"] != old["Follow Result"] or new["Status"] != old["Status"]):
            new["Last Follow-up"] = S.today()
        for k_, v_ in new.items():
            tk.at[i, k_] = v_
        if new["Status"] == "مكتملة" and not S.clean(tk.at[i, "Done On"]):
            tk.at[i, "Done On"] = S.today()
        n += 1
    S.put(dfs, S.TASKS, tk)
    return n


# ── outputs ──────────────────────────────────────────────────────────────────
def _offer(key, label, build, name, mime, lang, disabled=False, help_=None):
    if st.button(label, key=f"{key}_go", disabled=disabled, help=help_, use_container_width=True):
        try:
            st.session_state[f"{key}_out"] = build()
        except Exception as ex:
            st.error(_L(lang, f"تعذر الإصدار: {ex}", f"Failed: {ex}"))
    if st.session_state.get(f"{key}_out"):
        st.download_button(_L(lang, "⬇️ تنزيل", "⬇️ Download"), st.session_state[f"{key}_out"], name, mime, key=f"{key}_dl", use_container_width=True)


def _outputs(dfs, lang):
    st.caption(_L(lang, "الملفات تصدر من بيانات البرنامج. يعدّل الفريق ملف المتابعة ويعيده، وبقية الملفات للاطلاع.",
                      "Files are produced from the app's data."))
    names = G.country_names(dfs)
    stamp = f"{date.today():%Y%m%d}"
    c = st.columns(3)
    with c[0]:
        st.markdown(_L(lang, "**للفريق**", "**For the team**"))
        _offer("gi_out_gov", _L(lang, "📋 ملف المتابعة اليومي للجهات", "📋 Follow-up file"), lambda: G.workbook_bytes(dfs),
               f"ملف_المتابعة_اليومي_الجهات_الحكومية_{stamp}.xlsx", XLSX, lang)
        pick = st.multiselect(_L(lang, "دول المتابعة اليومية للشركات", "Countries for the companies tracker"), G.active_countries(dfs),
                              format_func=lambda x: names.get(x, x), key="gi_out_daily_c")
        _offer("gi_out_daily", _L(lang, "🏢 المتابعة اليومية للشركات", "🏢 Companies daily tracker"), lambda: R.daily_bytes(dfs, pick),
               f"المتابعة_اليومية_للشركات_{stamp}.xlsx", XLSX, lang, disabled=not pick)
    with c[1]:
        st.markdown(_L(lang, "**للإدارة**", "**For management**"))
        _offer("gi_out_week", _L(lang, "📈 متابعة المبادرة وجاهزية السفر", "📈 Weekly follow-up and readiness"), lambda: F.workbook_bytes(dfs),
               f"متابعة_المبادرة_وجاهزية_السفر_{stamp}.xlsx", XLSX, lang)
        _offer("gi_out_master", _L(lang, "🗄️ الماستر تراكر", "🗄️ Master tracker"), lambda: R.master_bytes(dfs), f"Master_Tracker_{stamp}.xlsx", XLSX, lang)
    with c[2]:
        st.markdown(_L(lang, "**العروض**", "**Decks**"))
        country = st.selectbox(_L(lang, "الدولة", "Country"), G.active_countries(dfs), format_func=lambda x: names.get(x, x), key="gi_out_deck_c")
        ok = K.has_base("external")
        _offer("gi_out_deck", _L(lang, "🎤 عرض مجلس الأعمال", "🎤 Business council deck"), lambda: K.country_external(dfs, country),
               f"عرض_مجلس_الأعمال_{names.get(country, country)}_{stamp}.pptx", PPTX, lang, disabled=not ok,
               help_=None if ok else _L(lang, "احفظ العرض الأساسي الخارجي من الإعدادات أولاً", "Save the external base deck in Settings first"))
        st.caption(_L(lang, "عرض الشركات ذات الفرص يُضاف في المرحلة القادمة.", "The companies-with-opportunities deck comes next."))
