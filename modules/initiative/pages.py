# The initiative page: «تنمية الاستثمارات من الدول المستهدفة»
# Five tabs: countries & phases · targets & follow-up · trips · meetings · reports.

import re
from datetime import date

import pandas as pd
import streamlit as st

from modules.initiative import store as S
from modules.initiative import reports as R
from modules.initiative import loader as LD
from modules.initiative import cards as CARDS
from modules.initiative import opps as OPPS
from modules.initiative import minutes as MINUTES
from modules.initiative import ai as AI
from modules.initiative import entities as E
from modules.initiative import decks_ui as DU
from modules.initiative import followup_ui as FU
from modules.initiative import home as HOME
from modules.persistence import save_session

MET = R.MET


def _L(lang, ar, en):
    return ar if lang == "ar" else en


def _save(dfs):
    st.session_state["dfs"] = dfs
    save_session(dfs)


def _opts(values, base):
    """Dropdown options: the fixed list plus any value already in the data, so nothing is lost."""
    extra = [v for v in pd.Series(values).dropna().astype(str).unique() if v and v not in base]
    return list(base) + sorted(extra)


def _phase_of(dfs):
    c = S.get(dfs, S.COUNTRIES)
    return dict(zip(c["Country"], c["Phase"]))


def _country_label(dfs):
    c = S.get(dfs, S.COUNTRIES)
    return {r["Country"]: (f"{r['Country (AR)']} · {r['Country']}" if S.clean(r["Country (AR)"]) else r["Country"]) for _, r in c.iterrows()}


def _all_countries(dfs):
    names = set(S.get(dfs, S.COUNTRIES)["Country"].dropna()) | set(S.get(dfs, S.TARGETS)["Country"].dropna())
    return sorted(names)


def _trip_countries(dfs, text):
    """The countries a trip's 'Countries' text names, matched to the country list."""
    if not S.clean(text):
        return []
    known = _all_countries(dfs)
    parts = [p.strip() for p in re.split(r"[,()+]", str(text)) if p.strip()]
    return [k for k in known if any(S.norm(k) == S.norm(p) for p in parts)]


# ── page ─────────────────────────────────────────────────────────────────────
def render(dfs: dict, lang: str):
    dfs = dfs if dfs is not None else {}
    st.markdown(f"### 🌍 {_L(lang, 'تنمية الاستثمارات من الدول المستهدفة', 'Growing Investment from Targeted Countries')}")

    if not S.has_data(dfs):
        st.info(_L(lang,
            "ارفع ملفات المبادرة من «رفع ملف Excel» في الشريط الجانبي: ملف المستهدفين الرئيسي (Master Target Tracker)، "
            "وملفات المتابعة اليومية لكل دولة أو إقليم (بعد تنزيلها Excel)، وقائمة مجالس الأعمال، وملف المتابعة الأسبوعية وجاهزية السفر. "
            "كل ملف يُدمج مع الموجود، ولا يُحذف شيء مما أدخلته في البرنامج.",
            "Upload the initiative workbooks from the sidebar: the Master Target Tracker, the daily tracking "
            "workbooks (downloaded as Excel) and the business councils list. Each upload merges into what is here."))
        return

    E.migrate(dfs)
    sections = {"home": _L(lang, "🏠 اليوم", "🏠 Today"), "entities": _L(lang, "🗂️ الجهات والفرص", "🗂️ Entities & opportunities"),
                "follow": _L(lang, "📈 المتابعة", "📈 Follow-up"), "outputs": _L(lang, "📤 العروض والتقارير", "📤 Decks & reports"),
                "settings": _L(lang, "⚙️ الإعدادات", "⚙️ Settings")}
    section = st.radio(_L(lang, "القسم", "Section"), list(sections), format_func=sections.get, horizontal=True,
                       label_visibility="collapsed", key="gi_section")
    if section == "home":
        HOME.render(dfs, lang)
    elif section == "entities":
        t = st.tabs([_L(lang, "🗂️ بطاقات الجهات", "🗂️ Entity cards"), _L(lang, "💼 الفرص", "💼 Opportunities"),
                     _L(lang, "🎯 جدول المستهدفين", "🎯 Targets table"), _L(lang, "🗺️ الدول والمراحل", "🗺️ Countries & phases"),
                     _L(lang, "🏢 مستثمرو النظام", "🏢 CRM investors")])
        with t[0]:
            CARDS.render(dfs, lang)
        with t[1]:
            OPPS.render(dfs, lang)
        with t[2]:
            _targets_tab(dfs, lang)
        with t[3]:
            _countries_tab(dfs, lang)
        with t[4]:
            _crm_tab(dfs, lang)
    elif section == "follow":
        t = st.tabs([_L(lang, "📈 المتابعة الأسبوعية", "📈 Weekly follow-up"), _L(lang, "🧳 جاهزية السفر", "🧳 Travel readiness"),
                     _L(lang, "🤝 الاجتماعات والمهام", "🤝 Meetings & tasks"), _L(lang, "✈️ الرحلات", "✈️ Trips")])
        with t[0]:
            FU.render_followup(dfs, lang)
        with t[1]:
            FU.render_readiness(dfs, lang)
        with t[2]:
            _tasks_tracker(dfs, lang)
            st.markdown("---")
            _meetings_tab(dfs, lang)
        with t[3]:
            _trips_tab(dfs, lang)
    elif section == "outputs":
        DU.render_decks(dfs, lang)
        st.markdown("---")
        _reports_tab(dfs, lang)
    else:
        _settings_tab(lang)
        st.markdown("---")
        DU.render_bases(lang)


def _tasks_tracker(dfs, lang):
    t = S.get(dfs, S.TASKS)
    st.markdown(_L(lang, f"### 📋 متابعة المهام ({len(t)})", f"### 📋 Task tracker ({len(t)})"))
    if t.empty:
        st.caption(_L(lang, "تظهر هنا المهام من الوقائع وبطاقات الجهات.", "Tasks from minutes and cards show here."))
        return
    t = t.assign(Late=[E._late(d, s) for d, s in zip(t["Due Date"], t["Status"])])
    k = st.columns(4)
    k[0].metric(_L(lang, "مفتوحة", "Open"), int((t["Status"] != "مكتملة").sum()))
    k[1].metric(_L(lang, "متأخرة", "Overdue"), int(t["Late"].sum()))
    k[2].metric(_L(lang, "قيد التنفيذ", "In progress"), int((t["Status"] == "قيد التنفيذ").sum()))
    k[3].metric(_L(lang, "مكتملة", "Done"), int((t["Status"] == "مكتملة").sum()))
    f = st.columns(4)
    stt = f[0].multiselect(_L(lang, "الحالة", "Status"), S.TASK_STATUSES, default=["مفتوحة", "قيد التنفيذ"], key="gi_tt_s")
    own = f[1].multiselect(_L(lang, "المسؤول", "Owner"), sorted(t["Owner"].dropna().unique()), key="gi_tt_o")
    cty = f[2].multiselect(_L(lang, "الدولة", "Country"), sorted(t["Country"].dropna().unique()), key="gi_tt_c")
    late = f[3].checkbox(_L(lang, "المتأخرة فقط", "Overdue only"), key="gi_tt_l")
    v = t
    if stt:
        v = v[v["Status"].isin(stt)]
    if own:
        v = v[v["Owner"].isin(own)]
    if cty:
        v = v[v["Country"].isin(cty)]
    if late:
        v = v[v["Late"]]
    v = v.sort_values(["Late", "Due Date"], ascending=[False, True])
    v = v.assign(Task=[("⏰ " if l else "") + str(x) for x, l in zip(v["Task"], v["Late"])])
    cols = ["Task ID", "Entity", "Country", "Task", "Owner", "Priority", "Due Date", "Status", "Notes", "Engagement ID"]
    ed = st.data_editor(v[cols].astype(object).where(v[cols].notna(), None), hide_index=True, use_container_width=True,
                        disabled=["Task ID", "Entity", "Country", "Engagement ID"], key="gi_tt_ed",
                        column_config=CARDS.colcfg(lang, cols, {"Status": ("select", S.TASK_STATUSES),
                                                                "Priority": ("select", S.TASK_PRIORITIES), "Task": ("wide",)}))
    if st.button(_L(lang, "💾 حفظ المهام", "💾 Save tasks"), key="gi_tt_save"):
        CARDS.save_tasks(dfs, ed)
        st.rerun()


def _settings_tab(lang):
    st.markdown(_L(lang, "### ⚙️ ربط Claude API", "### ⚙️ Claude API"))
    st.caption(_L(lang, "يُستخدم لاستخراج الفرص من الملفات، وإعداد الوقائع، والملفات التحضيرية. المستندات المرفوعة تُرسل إلى خدمة "
                        "Claude عند الضغط على الزر فقط.", "Used to extract opportunities, draft minutes and briefings."))
    have = AI.get_key(st.session_state)
    st.write(_L(lang, "الحالة: ", "Status: ") + ("✅ " + _L(lang, "المفتاح متوفر", "key found") if have else "❌ " + _L(lang, "لا يوجد مفتاح", "no key")))
    k = st.text_input(_L(lang, "المفتاح (sk-ant-…)", "Key (sk-ant-…)"), type="password", key="gi_api_key")
    keep = st.checkbox(_L(lang, "احفظ المفتاح على هذا الجهاز", "Save the key on this computer"), key="gi_api_keep")
    if st.button(_L(lang, "حفظ واختبار", "Save and test"), key="gi_api_test", disabled=not k):
        if keep:
            AI.save_key(k)
        try:
            import anthropic
            anthropic.Anthropic(api_key=k.strip()).messages.create(model=AI.model(), max_tokens=5,
                                                                     messages=[{"role": "user", "content": "ping"}])
            st.success(_L(lang, "✅ الاتصال يعمل", "✅ Connected"))
        except Exception as e:
            st.error(_L(lang, f"تعذر الاتصال: {e}", f"Failed: {e}"))


# ── 1. countries & phases ────────────────────────────────────────────────────
def _crm_tab(dfs, lang):
    v = LD.crm_investors(dfs)
    if v.empty:
        st.info(_L(lang, "لا توجد بيانات مستثمرين في النظام بعد. ارفع ملف الـ CRM أولاً.",
                   "No CRM investors yet. Upload the CRM workbook first."))
        return
    st.caption(_L(lang, "المستثمرون المسجلون سابقاً في النظام، موزعون على الدول (ضمن أو خارج قائمة الـ 118) ومصنفون حسب نوع الجهة. "
                        "التصنيف آلي، وتعديله يتم بعد إضافتهم للمبادرة. لا يتغير سجل المستثمر الأصلي.",
                  "Investors already in the CRM, placed inside or outside the 118 list and typed. The original record is not changed."))
    m = st.columns(4)
    m[0].metric(_L(lang, "مستثمرو النظام", "CRM investors"), len(v))
    m[1].metric(_L(lang, "ضمن القائمة", "In the list"), int((v["In List"] == "ضمن القائمة").sum()))
    m[2].metric(_L(lang, "خارج القائمة", "Outside"), int((v["In List"] == "خارج القائمة").sum()))
    m[3].metric(_L(lang, "مضافون للمبادرة", "In the initiative"), int((v["In Initiative"] == "نعم").sum()))
    f = st.columns(3)
    il = f[0].multiselect(_L(lang, "ضمن القائمة (118)", "In the 118 list"), S.IN_LIST, key="gi_crm_il")
    et = f[1].multiselect(_L(lang, "نوع الجهة", "Entity type"), _opts(v["Entity Type"], S.ENTITY_TYPES), key="gi_crm_et")
    co = f[2].multiselect(_L(lang, "الدولة", "Country"), sorted(v["Country"].dropna().unique()), key="gi_crm_co")
    if il:
        v = v[v["In List"].isin(il)]
    if et:
        v = v[v["Entity Type"].isin(et)]
    if co:
        v = v[v["Country"].isin(co)]
    st.dataframe(v, hide_index=True, use_container_width=True, height=380)
    st.markdown(_L(lang, "**حسب الدولة**", "**By country**"))
    st.dataframe(v.groupby(["Country", "In List"]).size().reset_index(name="#").sort_values("#", ascending=False),
                 hide_index=True, use_container_width=True)
    todo = v[v["In Initiative"] == "لا"]
    pick = st.multiselect(_L(lang, "أضف إلى مستهدفي المبادرة", "Add to the initiative targets"),
                          todo["Investor ID"].tolist(),
                          format_func=lambda i: f'{i} · {todo.set_index("Investor ID").at[i, "Company Name"]}',
                          key="gi_crm_pick")
    c = st.columns(2)
    if c[0].button(_L(lang, "إضافة المختارين", "Add selected"), key="gi_crm_add", disabled=not pick):
        n = LD.add_crm_investors(dfs, pick); _save(dfs)
        st.success(_L(lang, f"أضيف {n} مستثمر للمبادرة", f"{n} added")); st.rerun()
    inside_ids = todo[todo["In List"] == "ضمن القائمة"]["Investor ID"].tolist()
    if c[1].button(_L(lang, f"إضافة كل من هم ضمن القائمة ({len(inside_ids)})", f"Add all inside the list ({len(inside_ids)})"),
                   key="gi_crm_addall", disabled=not inside_ids):
        n = LD.add_crm_investors(dfs, inside_ids); _save(dfs)
        st.success(_L(lang, f"أضيف {n} مستثمر للمبادرة", f"{n} added")); st.rerun()


def _kpis(tg, en, lang):
    k = st.columns(6)
    k[0].metric(_L(lang, "المستهدفون", "Targets"), len(tg))
    k[1].metric(_L(lang, "أولوية أ و ب", "Priority A & B"), int(tg["Priority"].isin(["A", "B"]).sum()))
    k[2].metric(_L(lang, "سبق اللقاء", "Met before"), int(tg["Relationship"].astype(str).str.startswith("Yes – met").sum()))
    k[3].metric(_L(lang, "تم التواصل", "Contacted"), int((tg["Contacted"] == "نعم").sum()))
    k[4].metric(_L(lang, "تمت اللقاءات", "Meetings held"), int(tg["Status"].isin(MET).sum()))
    k[5].metric(_L(lang, "اجتماعات مسجلة", "Meetings logged"), len(en))


def _countries_tab(dfs, lang):
    c = S.get(dfs, S.COUNTRIES)
    tg = S.get(dfs, S.TARGETS)
    en = S.get(dfs, S.ENGAGEMENTS)
    _kpis(tg, en, lang)

    g = tg.groupby("Country").agg(
        n=("Entity", "size"),
        ab=("Priority", lambda s: int(s.isin(["A", "B"]).sum())),
        contacted=("Contacted", lambda s: int((s == "نعم").sum())),
        met=("Status", lambda s: int(s.isin(MET).sum())),
    ).reset_index()
    view = c.merge(g, on="Country", how="left").fillna({"n": 0, "ab": 0, "contacted": 0, "met": 0})

    f1, f2, f3 = st.columns(3)
    ph = f1.multiselect(_L(lang, "المرحلة", "Phase"), sorted(view["Phase"].dropna().unique()), key="gi_c_ph")
    im = f2.multiselect(_L(lang, "التصنيف", "Importance"), sorted(view["Importance"].dropna().unique()), key="gi_c_im")
    co = f3.multiselect(_L(lang, "القارة", "Continent"), sorted(view["Continent"].dropna().unique()), key="gi_c_co")
    if ph:
        view = view[view["Phase"].isin(ph)]
    if im:
        view = view[view["Importance"].isin(im)]
    if co:
        view = view[view["Continent"].isin(co)]

    st.markdown(f"**{_L(lang, 'حسب المرحلة', 'By phase')}**")
    by = view.groupby("Phase").agg(countries=("Country", "size"), targets=("n", "sum"), ab=("ab", "sum"),
                                   contacted=("contacted", "sum"), met=("met", "sum")).reset_index()
    st.dataframe(by.rename(columns={"Phase": _L(lang, "المرحلة", "Phase"), "countries": _L(lang, "الدول", "Countries"),
                                    "targets": _L(lang, "المستهدفون", "Targets"), "ab": "A+B",
                                    "contacted": _L(lang, "تم التواصل", "Contacted"), "met": _L(lang, "تمت اللقاءات", "Met")}),
                 hide_index=True, use_container_width=True)

    st.dataframe(view[["Country (AR)", "Country", "Phase", "Importance", "Business Council", "FDI Stock KSA 2025 (SAR m)", "n", "ab", "contacted", "met"]]
                 .rename(columns={"n": _L(lang, "المستهدفون", "Targets"), "ab": "A+B", "contacted": _L(lang, "تم التواصل", "Contacted"),
                                  "met": _L(lang, "تمت اللقاءات", "Met")}),
                 hide_index=True, use_container_width=True, height=360)

    st.markdown("---")
    labels = _country_label(dfs)
    pick = st.selectbox(_L(lang, "ملف دولة", "Country profile"), [""] + _all_countries(dfs),
                        format_func=lambda x: labels.get(x, x) if x else "—", key="gi_c_pick")
    if pick:
        _country_profile(dfs, pick, lang)


def _country_profile(dfs, country, lang):
    tg = S.get(dfs, S.TARGETS)
    tg = tg[tg["Country"] == country]
    cn = S.get(dfs, S.COUNCILS)
    cn = cn[cn["Country"] == country]
    sh = S.get(dfs, S.STAKEHOLDERS)
    sh = sh[sh["Country"] == country]
    en = S.get(dfs, S.ENGAGEMENTS)
    en = en[en["Country"] == country]

    a, b = st.columns([1, 1])
    with a:
        st.markdown(f"**{_L(lang, 'مجلس الأعمال', 'Business council')}**")
        if cn.empty:
            st.caption(_L(lang, "لا يوجد مجلس مسجل", "No council on file"))
        for _, r in cn.iterrows():
            st.markdown(f"{r['Council']}  \n{_L(lang, 'الرئيس', 'Chair')}: **{S.clean(r['Saudi Chair']) or '—'}** {S.clean(r['Chair Contact']) or ''}  \n"
                        f"{_L(lang, 'النظير', 'Counterpart')}: {S.clean(r['Counterpart']) or '—'} · {S.clean(r['Counterpart Head']) or ''}  \n"
                        f"{_L(lang, 'الأمين', 'Secretary')}: {S.clean(r['Secretary']) or '—'} {S.clean(r['Secretary Contact']) or ''}")
    with b:
        st.markdown(f"**{_L(lang, 'حالة المستهدفين', 'Target status')}**")
        if not tg.empty:
            st.bar_chart(tg["Status"].fillna("—").value_counts())
    st.markdown(f"**{_L(lang, 'المستهدفون', 'Targets')}** ({len(tg)})")
    st.dataframe(tg[["Target ID", "Entity", "Priority", "Status", "Contacted", "Next Step", "Next Step Date", "RM", "Relationship"]]
                 .sort_values(["Priority", "Entity"]), hide_index=True, use_container_width=True)
    if not sh.empty:
        st.markdown(f"**{_L(lang, 'الجهات الحكومية والداعمة', 'Government & support')}** ({len(sh)})")
        st.dataframe(sh[["Entity", "Representative", "Title", "Type", "Note"]], hide_index=True, use_container_width=True)
    if not en.empty:
        st.markdown(f"**{_L(lang, 'الاجتماعات', 'Meetings')}** ({len(en)})")
        st.dataframe(en[["Date", "Type", "Counterpart", "Summary", "Next Steps", "Owner", "Status"]].sort_values("Date", ascending=False),
                     hide_index=True, use_container_width=True)


# ── 2. targets & follow-up ───────────────────────────────────────────────────
_EDIT_COLS = ["Target ID", "Country", "Entity", "In List", "Entity Type", "Type Source", "Priority", "Status", "Contacted", "Available for Meeting", "Stage",
              "Opportunity", "Opportunity Source", "Interested", "Next Step", "Next Step Date", "RM",
              "Contact Name", "Title", "Mobile", "Email", "Notes"]


def _targets_tab(dfs, lang):
    tg = S.get(dfs, S.TARGETS)
    phase = _phase_of(dfs)
    tg["_phase"] = tg["Country"].map(phase)

    g = st.columns(3)
    il = g[0].multiselect(_L(lang, "ضمن القائمة (118)", "In the 118 list"), S.IN_LIST, key="gi_t_il")
    et = g[1].multiselect(_L(lang, "نوع الجهة", "Entity type"), _opts(tg["Entity Type"], S.ENTITY_TYPES), key="gi_t_et")
    vf = g[2].checkbox(_L(lang, "تصنيف يحتاج تحقق فقط", "Only types to verify"), key="gi_t_vf")
    f = st.columns(5)
    ph = f[0].multiselect(_L(lang, "المرحلة", "Phase"), sorted(tg["_phase"].dropna().unique()), key="gi_t_ph")
    co = f[1].multiselect(_L(lang, "الدولة", "Country"), sorted(tg["Country"].dropna().unique()), key="gi_t_co")
    pr = f[2].multiselect(_L(lang, "الأولوية", "Priority"), ["A", "B", "C"], key="gi_k1")
    stt = f[3].multiselect(_L(lang, "الحالة", "Status"), _opts(tg["Status"], S.STATUSES), key="gi_k2")
    q = f[4].text_input(_L(lang, "بحث", "Search"), key="gi_k3")
    v = tg
    if il:
        v = v[v["In List"].isin(il)]
    if et:
        v = v[v["Entity Type"].isin(et)]
    if vf:
        v = v[v["Type Source"].astype(str).str.contains("يحتاج تحقق", na=False)]
    if ph:
        v = v[v["_phase"].isin(ph)]
    if co:
        v = v[v["Country"].isin(co)]
    if pr:
        v = v[v["Priority"].isin(pr)]
    if stt:
        v = v[v["Status"].isin(stt)]
    if q:
        mask = v[["Entity", "Contact Name", "Sector", "Notes"]].astype(str).apply(lambda s: s.str.contains(q, case=False, na=False)).any(axis=1)
        v = v[mask]

    m = st.columns(4)
    m[0].metric(_L(lang, "المعروض", "Shown"), len(v))
    m[1].metric(_L(lang, "تم التواصل", "Contacted"), int((v["Contacted"] == "نعم").sum()))
    m[2].metric(_L(lang, "مهتم", "Interested"), int((v["Interested"] == "نعم").sum()))
    m[3].metric(_L(lang, "تمت اللقاءات", "Met"), int(v["Status"].isin(MET).sum()))

    st.caption(_L(lang, "عدّل مباشرة في الجدول ثم اضغط «حفظ التعديلات». الأعمدة الثلاثة الأولى للقراءة فقط.",
                  "Edit in the table, then press Save. The first three columns are read-only."))
    ed = st.data_editor(
        v[_EDIT_COLS].astype(object).where(v[_EDIT_COLS].notna(), None),
        key="gi_targets_editor", hide_index=True, use_container_width=True, height=480,
        disabled=["Target ID", "Country", "Entity"],
        column_config={
            "In List": st.column_config.SelectboxColumn(options=S.IN_LIST),
            "Entity Type": st.column_config.SelectboxColumn(options=_opts(tg["Entity Type"], S.ENTITY_TYPES)),
            "Type Source": st.column_config.SelectboxColumn(options=_opts(tg["Type Source"], S.TYPE_SOURCES)),
            "Priority": st.column_config.SelectboxColumn(options=_opts(tg["Priority"], S.PRIORITIES)),
            "Status": st.column_config.SelectboxColumn(options=_opts(tg["Status"], S.STATUSES)),
            "Contacted": st.column_config.SelectboxColumn(options=_opts(tg["Contacted"], S.YES_NO)),
            "Available for Meeting": st.column_config.SelectboxColumn(options=_opts(tg["Available for Meeting"], S.AVAILABILITY)),
            "Stage": st.column_config.SelectboxColumn(options=_opts(tg["Stage"], S.STAGES), width="medium"),
            "Opportunity Source": st.column_config.SelectboxColumn(options=_opts(tg["Opportunity Source"], S.OPP_SOURCES)),
            "Interested": st.column_config.SelectboxColumn(options=_opts(tg["Interested"], S.INTEREST)),
            "Opportunity": st.column_config.TextColumn(width="large"),
            "Next Step": st.column_config.TextColumn(width="large"),
            "Notes": st.column_config.TextColumn(width="large"),
        },
    )
    if st.button(_L(lang, "💾 حفظ التعديلات", "💾 Save changes"), key="gi_targets_save", type="primary"):
        n = _apply_edits(dfs, ed)
        st.success(_L(lang, f"حُفظ {n} صف", f"Saved {n} rows"))
        st.rerun()

    with st.expander(_L(lang, "➕ إضافة مستهدف", "➕ Add target")):
        with st.form("gi_add_target", clear_on_submit=True):
            a, b, c = st.columns(3)
            country = a.selectbox(_L(lang, "الدولة", "Country"), _all_countries(dfs), key="gi_k4")
            entity = b.text_input(_L(lang, "الجهة", "Entity"), key="gi_k5")
            prio = c.selectbox(_L(lang, "الأولوية", "Priority"), S.PRIORITIES, index=1, key="gi_k6")
            a, b, c = st.columns(3)
            cls = a.selectbox(_L(lang, "الفئة", "Classification"), ["Family business", "HNW", "Corporate", "Corporate (verify)", "Fund"], key="gi_k7")
            contact = b.text_input(_L(lang, "جهة الاتصال", "Contact"), key="gi_k8")
            rm = c.text_input(_L(lang, "مدير العلاقة", "RM"), key="gi_k9")
            sector = st.text_input(_L(lang, "القطاع", "Sector"), key="gi_k10")
            notes = st.text_area(_L(lang, "ملاحظات", "Notes"), key="gi_k11")
            if st.form_submit_button(_L(lang, "إضافة", "Add")) and entity.strip():
                df = S.get(dfs, S.TARGETS)
                row = {c_: None for c_ in df.columns}
                row.update({"Target ID": S.next_id(df, "Target ID", "TG"), "Country": country, "Entity": entity.strip(),
                            "Priority": prio, "Classification": cls, "Contact Name": contact or None, "RM": rm or None,
                            "Sector": sector or None, "Notes": notes or None, "Status": "لم يبدأ", "Contacted": "لا",
                            "Last Updated": S.today()})
                S.put(dfs, S.TARGETS, pd.concat([df, pd.DataFrame([row])], ignore_index=True))
                _save(dfs)
                st.success(_L(lang, "أُضيف المستهدف", "Target added"))


def _apply_edits(dfs, edited: pd.DataFrame) -> int:
    df = S.get(dfs, S.TARGETS)
    pos = {tid: i for i, tid in df["Target ID"].items()}
    changed = 0
    for _, r in edited.iterrows():
        i = pos.get(r["Target ID"])
        if i is None:
            continue
        diff = False
        for c in _EDIT_COLS[3:]:
            new = S.clean(r[c])
            if new != S.clean(df.at[i, c]):
                df.at[i, c] = new
                diff = True
        if diff:
            df.at[i, "Last Updated"] = S.today()
            changed += 1
    S.put(dfs, S.TARGETS, df)
    _save(dfs)
    return changed


# ── 3. trips ─────────────────────────────────────────────────────────────────
def _trips_tab(dfs, lang):
    tr = S.get(dfs, S.TRIPS)
    cols = ["Trip ID", "Phase", "Window", "Countries", "Status", "Lead", "Start Date", "End Date", "Planned Targets", "Notes"]
    ed = st.data_editor(
        tr[cols].astype(object).where(tr[cols].notna(), None), key="gi_trips_editor", hide_index=True,
        use_container_width=True, num_rows="dynamic",
        column_config={"Status": st.column_config.SelectboxColumn(options=_opts(tr["Status"], S.TRIP_STATUSES)),
                       "Countries": st.column_config.TextColumn(width="large"), "Notes": st.column_config.TextColumn(width="large")},
    )
    if st.button(_L(lang, "💾 حفظ الرحلات", "💾 Save trips"), key="gi_trips_save"):
        out = ed.copy()
        for i in out.index:
            if not S.clean(out.at[i, "Trip ID"]):
                out.at[i, "Trip ID"] = S.next_id(out, "Trip ID", "TR")
        keep = tr.set_index("Trip ID")
        for c in [c for c in S.COLUMNS[S.TRIPS] if c not in cols]:
            out[c] = out["Trip ID"].map(keep[c]) if c in keep.columns else None
        S.put(dfs, S.TRIPS, out[S.COLUMNS[S.TRIPS]])
        _save(dfs)
        st.success(_L(lang, "حُفظت الرحلات", "Trips saved"))
        st.rerun()

    st.markdown("---")
    ids = tr["Trip ID"].dropna().tolist()
    if not ids:
        return
    pick = st.selectbox(_L(lang, "تفاصيل رحلة", "Trip details"), ids,
                        format_func=lambda x: f"{x} · {tr.set_index('Trip ID').at[x, 'Phase']}", key="gi_tr_pick")
    row = tr.set_index("Trip ID").loc[pick]
    countries = _trip_countries(dfs, row["Countries"])
    st.caption(f"{_L(lang, 'النافذة', 'Window')}: {S.clean(row['Window']) or '—'} · {_L(lang, 'الدول', 'Countries')}: {', '.join(countries) or '—'}")

    tg = S.get(dfs, S.TARGETS)
    tg = tg[tg["Country"].isin(countries)]
    k = st.columns(5)
    k[0].metric(_L(lang, "المستهدفون", "Targets"), len(tg))
    k[1].metric("A+B", int(tg["Priority"].isin(["A", "B"]).sum()))
    k[2].metric(_L(lang, "تم التواصل", "Contacted"), int((tg["Contacted"] == "نعم").sum()))
    k[3].metric(_L(lang, "لقاءات مؤكدة", "Confirmed"), int((tg["Status"] == "اجتماع مؤكد").sum()))
    k[4].metric(_L(lang, "تمت اللقاءات", "Held"), int(tg["Status"].isin(MET).sum()))

    cn = S.get(dfs, S.COUNCILS)
    cn = cn[cn["Country"].isin(countries)]
    st.markdown(f"**{_L(lang, 'جاهزية الرحلة', 'Trip readiness')}**")
    ready = [
        (_L(lang, "رئيس مجلس الأعمال معروف لكل دولة", "Council chair known for each country"), len(cn[cn["Saudi Chair"].notna()]) >= len(countries) and len(countries) > 0),
        (_L(lang, "أمين أو ضابط اتصال من المجلس", "Council secretary / liaison named"), bool(cn["Secretary"].notna().any())),
        (_L(lang, "تواصل مع كل المستهدفين ذوي الأولوية", "All A/B targets contacted"),
         bool(len(tg[tg["Priority"].isin(["A", "B"])]) and (tg[tg["Priority"].isin(["A", "B"])]["Contacted"] == "نعم").all())),
        (_L(lang, "فرصة معروضة لكل مستهدف ذي أولوية", "An opportunity for each A/B target"),
         bool(len(tg[tg["Priority"].isin(["A", "B"])]) and tg[tg["Priority"].isin(["A", "B"])]["Opportunity"].notna().all())),
        (_L(lang, "لقاءات مؤكدة", "Meetings confirmed"), int((tg["Status"] == "اجتماع مؤكد").sum()) > 0),
    ]
    for label, ok in ready:
        st.markdown(f"{'✅' if ok else '⬜'} {label}")

    st.markdown(f"**{_L(lang, 'المستهدفون ذوو الأولوية', 'Priority targets')}**")
    st.dataframe(tg[tg["Priority"].isin(["A", "B"])][["Country", "Entity", "Priority", "Status", "Contacted", "Opportunity", "Next Step", "RM"]]
                 .sort_values(["Priority", "Country"]), hide_index=True, use_container_width=True)
    en = S.get(dfs, S.ENGAGEMENTS)
    en = en[(en["Trip ID"] == pick) | en["Country"].isin(countries)]
    if not en.empty:
        st.markdown(f"**{_L(lang, 'اجتماعات مرتبطة', 'Linked meetings')}**")
        st.dataframe(en[["Date", "Type", "Country", "Counterpart", "Summary", "Next Steps", "Status"]], hide_index=True, use_container_width=True)


# ── 4. meetings: government, internal, stakeholders, companies ──────────────
def _meetings_tab(dfs, lang):
    en = S.get(dfs, S.ENGAGEMENTS)
    tg = S.get(dfs, S.TARGETS)
    tr = S.get(dfs, S.TRIPS)
    labels = _country_label(dfs)

    with st.expander(_L(lang, "➕ تسجيل اجتماع", "➕ Log a meeting"), expanded=en.empty):
        country = st.selectbox(_L(lang, "الدولة (اختياري)", "Country (optional)"), [""] + _all_countries(dfs),
                               format_func=lambda x: labels.get(x, x) if x else "—", key="gi_m_country")
        tlist = tg[tg["Country"] == country] if country else tg.iloc[0:0]
        with st.form("gi_add_meeting", clear_on_submit=True):
            a, b, c = st.columns(3)
            d = a.date_input(_L(lang, "التاريخ", "Date"), value=date.today(), key="gi_k12")
            typ = b.selectbox(_L(lang, "نوع الاجتماع", "Type"), list(S.ENGAGEMENT_TYPES), key="gi_k13")
            ch = c.selectbox(_L(lang, "الطريقة", "Channel"), S.CHANNELS, key="gi_k14")
            a, b = st.columns(2)
            cp = a.text_input(_L(lang, "الجهة أو الشخص", "Counterpart"), key="gi_k15")
            role = b.text_input(_L(lang, "المنصب", "Role"), key="gi_k16")
            a, b = st.columns(2)
            trip = a.selectbox(_L(lang, "الرحلة", "Trip"), [""] + tr["Trip ID"].dropna().tolist(), key="gi_k17")
            link = b.selectbox(_L(lang, "المستهدف المرتبط", "Linked target"), [""] + [f"{r['Target ID']} · {r['Entity']}" for _, r in tlist.iterrows()], key="gi_k18")
            a, b = st.columns(2)
            ours = a.text_input(_L(lang, "الحضور من الوزارة", "MISA attendees"), key="gi_k19")
            theirs = b.text_input(_L(lang, "الحضور الآخرون", "Other attendees"), key="gi_k20")
            summary = st.text_area(_L(lang, "أبرز النقاط", "Key points"), key="gi_k21")
            decisions = st.text_area(_L(lang, "القرارات", "Decisions"), key="gi_k22")
            nxt = st.text_area(_L(lang, "الخطوات التالية", "Next steps"), key="gi_k23")
            a, b, c = st.columns(3)
            owner = a.text_input(_L(lang, "المسؤول", "Owner"), key="gi_k24")
            due = b.date_input(_L(lang, "الموعد", "Due date"), value=None, key="gi_k25")
            stat = c.selectbox(_L(lang, "الحالة", "Status"), S.ENGAGEMENT_STATUSES, key="gi_k26")
            mark = st.checkbox(_L(lang, "حدّث حالة المستهدف المرتبط إلى «تم الاجتماع»", "Set the linked target to 'met'"), value=True, key="gi_k27")
            if st.form_submit_button(_L(lang, "حفظ الاجتماع", "Save meeting")) and cp.strip():
                df = S.get(dfs, S.ENGAGEMENTS)
                tid = link.split(" · ")[0] if link else None
                row = {c_: None for c_ in df.columns}
                row.update({"Engagement ID": S.next_id(df, "Engagement ID", "EN"), "Date": d.strftime("%Y-%m-%d"), "Type": typ,
                            "Country": country or None, "Counterpart": cp.strip(), "Counterpart Role": role or None,
                            "Trip ID": trip or None, "Linked Target": tid, "Channel": ch, "MISA Attendees": ours or None,
                            "Other Attendees": theirs or None, "Summary": summary or None, "Decisions": decisions or None,
                            "Next Steps": nxt or None, "Owner": owner or None,
                            "Due Date": due.strftime("%Y-%m-%d") if due else None, "Status": stat})
                S.put(dfs, S.ENGAGEMENTS, pd.concat([df, pd.DataFrame([row])], ignore_index=True))
                if tid and mark:
                    t = S.get(dfs, S.TARGETS)
                    i = t.index[t["Target ID"] == tid]
                    if len(i):
                        t.loc[i, "Status"] = "تم الاجتماع"
                        t.loc[i, "Contacted"] = "نعم"
                        if nxt:
                            t.loc[i, "Next Step"] = nxt
                        t.loc[i, "Last Updated"] = S.today()
                        S.put(dfs, S.TARGETS, t)
                _save(dfs)
                st.success(_L(lang, "حُفظ الاجتماع", "Meeting saved"))
                st.rerun()

    en = S.get(dfs, S.ENGAGEMENTS)
    if en.empty:
        st.info(_L(lang, "لا توجد اجتماعات مسجلة بعد.", "No meetings logged yet."))
        return

    k = st.columns(len(S.ENGAGEMENT_TYPES))
    for i, typ in enumerate(S.ENGAGEMENT_TYPES):
        k[i].metric(typ, int((en["Type"] == typ).sum()))

    f = st.columns(3)
    ty = f[0].multiselect(_L(lang, "النوع", "Type"), list(S.ENGAGEMENT_TYPES), key="gi_k28")
    co = f[1].multiselect(_L(lang, "الدولة", "Country"), sorted(en["Country"].dropna().unique()), key="gi_m_co")
    stt = f[2].multiselect(_L(lang, "الحالة", "Status"), S.ENGAGEMENT_STATUSES, key="gi_k29")
    v = en
    if ty:
        v = v[v["Type"].isin(ty)]
    if co:
        v = v[v["Country"].isin(co)]
    if stt:
        v = v[v["Status"].isin(stt)]

    cols = ["Engagement ID", "Date", "Type", "Country", "Counterpart", "Summary", "Decisions", "Next Steps", "Owner", "Due Date", "Status"]
    ed = st.data_editor(v[cols].astype(object).where(v[cols].notna(), None).sort_values("Date", ascending=False),
                        key="gi_meet_editor", hide_index=True, use_container_width=True, disabled=["Engagement ID", "Type"],
                        column_config={"Status": st.column_config.SelectboxColumn(options=S.ENGAGEMENT_STATUSES),
                                       "Summary": st.column_config.TextColumn(width="large"),
                                       "Next Steps": st.column_config.TextColumn(width="large")})
    if st.button(_L(lang, "💾 حفظ", "💾 Save"), key="gi_meet_save"):
        df = S.get(dfs, S.ENGAGEMENTS)
        pos = {e: i for i, e in df["Engagement ID"].items()}
        for _, r in ed.iterrows():
            i = pos.get(r["Engagement ID"])
            if i is not None:
                for c in cols[1:]:
                    df.at[i, c] = S.clean(r[c])
        S.put(dfs, S.ENGAGEMENTS, df)
        _save(dfs)
        st.success(_L(lang, "حُفظ", "Saved"))
        st.rerun()

    op = en[en["Status"] != "مغلق"].copy()
    op = op[op["Next Steps"].notna()]
    if not op.empty:
        op["_d"] = pd.to_datetime(op["Due Date"], errors="coerce")
        late = op[op["_d"].notna() & (op["_d"] < pd.Timestamp(date.today()))]
        st.markdown(f"**{_L(lang, 'المهام المفتوحة', 'Open follow-ups')}** ({len(op)}) · "
                    f"{_L(lang, 'متأخرة', 'overdue')}: {len(late)}")
        st.dataframe(op.sort_values("_d")[["Due Date", "Owner", "Next Steps", "Counterpart", "Type", "Status"]],
                     hide_index=True, use_container_width=True)


# ── 5. reports ───────────────────────────────────────────────────────────────
def _reports_tab(dfs, lang):
    st.markdown(f"**{_L(lang, 'تصدير كل بيانات المبادرة', 'Export all initiative data')}**")
    st.download_button(_L(lang, "⬇️ ملف Excel للمبادرة", "⬇️ Initiative workbook (.xlsx)"), data=R.excel_bytes(dfs),
                       file_name=f"تنمية_الاستثمارات_{date.today():%Y%m%d}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="gi_xlsx")

    st.markdown("---")
    st.markdown(f"**{_L(lang, 'إحاطة دولة أو رحلة (Word)', 'Country or trip brief (Word)')}**")
    tr = S.get(dfs, S.TRIPS)
    labels = _country_label(dfs)
    mode = st.radio(_L(lang, "حسب", "By"), [_L(lang, "رحلة", "Trip"), _L(lang, "دولة", "Country")], horizontal=True, key="gi_brief_mode")
    if mode in ("رحلة", "Trip"):
        trip = st.selectbox(_L(lang, "الرحلة", "Trip"), tr["Trip ID"].dropna().tolist(), key="gi_brief_trip")
        countries = _trip_countries(dfs, tr.set_index("Trip ID").at[trip, "Countries"]) if trip else []
        title = f"إحاطة الرحلة: {tr.set_index('Trip ID').at[trip, 'Phase']}" if trip else ""
    else:
        countries = st.multiselect(_L(lang, "الدول", "Countries"), _all_countries(dfs), format_func=lambda x: labels.get(x, x), key="gi_brief_cty")
        title = "إحاطة: " + "، ".join(labels.get(c, c).split(" · ")[0] for c in countries)
    if countries:
        st.download_button(_L(lang, "⬇️ تنزيل الإحاطة", "⬇️ Download brief"), data=R.brief_bytes(dfs, countries, title),
                           file_name=f"إحاطة_{date.today():%Y%m%d}.docx", key="gi_brief_dl",
                           mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")

    st.markdown("---")
    st.markdown(f"**{_L(lang, 'تحديث دوري لمعالي الوزير (Word)', 'Periodic update for the Minister (Word)')}**")
    s0, e0 = R.default_period()
    a, b = st.columns(2)
    s = a.date_input(_L(lang, "من", "From"), value=s0, key="gi_up_s")
    e = b.date_input(_L(lang, "إلى", "To"), value=e0, key="gi_up_e")
    st.download_button(_L(lang, "⬇️ تنزيل التحديث", "⬇️ Download update"), data=R.update_bytes(dfs, s, e),
                       file_name=f"تحديث_المبادرة_{e:%Y%m%d}.docx", key="gi_up_dl",
                       mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
