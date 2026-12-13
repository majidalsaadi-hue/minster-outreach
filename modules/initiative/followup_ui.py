# Screens for the weekly follow-up and the travel-readiness statements.

from datetime import date

import pandas as pd
import streamlit as st

from modules.initiative import store as S
from modules.initiative import followup as F
from modules.initiative.cards import _save, _L

XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def _download(dfs, lang, key):
    if st.button(_L(lang, "📑 تصدير ملف المتابعة وجاهزية السفر (Excel)", "📑 Export the follow-up workbook"), key=f"{key}_go"):
        st.session_state[f"{key}_out"] = F.workbook_bytes(dfs)
    if st.session_state.get(f"{key}_out"):
        st.download_button(_L(lang, "⬇️ تنزيل الملف", "⬇️ Download"), st.session_state[f"{key}_out"],
                           f"متابعة_المبادرة_وجاهزية_السفر_{date.today():%Y%m%d}.xlsx", XLSX, key=f"{key}_dl")


def _dates(df, cols):
    df = df.copy()
    for c in cols:
        df[c] = pd.to_datetime(df[c].map(F._d), errors="coerce").dt.date
    return df


def _sig(row):
    """What a milestone row says, without the update stamp: used to tell which rows were changed."""
    return "|".join((F._iso(row[c]) or "") if c == "Due Date" else F._txt(row[c]) for c in S.COLUMNS[S.MILESTONES] if c != "Last Updated")


# ── weekly follow-up ─────────────────────────────────────────────────────────
def render_followup(dfs, lang):
    ms = S.get(dfs, S.MILESTONES)
    st.markdown(f"### 📈 {_L(lang, 'متابعة أداء المبادرة', 'Initiative follow-up')} · {F.week_label()}")
    if ms.empty:
        st.info(_L(lang, "ارفع ملف «متابعة المبادرة وجاهزية السفر» من الشريط الجانبي، أو أضف المستهدفات في الجدول أدناه.",
                       "Upload the follow-up workbook from the sidebar, or add milestones in the table below."))
    else:
        sm = F.summary(ms)
        k = st.columns(6)
        k[0].metric(_L(lang, "المستهدفات", "Milestones"), sm["total"])
        k[1].metric(_L(lang, "مكتمل", "Complete"), sm["done"], f"{sm['pct']:.0%}")
        k[2].metric(_L(lang, "قيد التنفيذ", "In progress"), sm["running"])
        k[3].metric(_L(lang, "بانتظار", "Waiting"), sm["waiting"])
        k[4].metric(_L(lang, "متعثر", "Blocked"), sm["blocked"])
        k[5].metric(_L(lang, "متأخر عن موعده", "Past due"), sm["late"])
        c = st.columns(2)
        with c[0]:
            st.markdown(_L(lang, "**حسب المسار**", "**By track**"))
            st.dataframe(F.by_group(ms, "Track").rename(columns={"Track": "المسار"}), hide_index=True, use_container_width=True,
                         column_config={"نسبة الإنجاز": st.column_config.ProgressColumn(format="percent", min_value=0, max_value=1)})
        with c[1]:
            st.markdown(_L(lang, "**حسب المالك**", "**By owner**"))
            st.dataframe(F.by_group(ms, "Owner").rename(columns={"Owner": "المالك"}), hide_index=True, use_container_width=True,
                         column_config={"نسبة الإنجاز": st.column_config.ProgressColumn(format="percent", min_value=0, max_value=1)})
        wl = F.waiting_list(ms)
        if len(wl):
            st.markdown(_L(lang, f"**قرارات وجهات بانتظارها ({len(wl)})**", f"**Waiting on ({len(wl)})**"))
            st.dataframe(wl.rename(columns={"Milestone": "المستهدف", "Owner": "المالك", "Waiting On": "بانتظار", "Status": "الحالة",
                                            "Due Date": "التاريخ المستهدف"}), hide_index=True, use_container_width=True)

    st.markdown("---")
    st.markdown(_L(lang, "#### ✏️ تحديث المستهدفات", "#### ✏️ Update milestones"))
    st.caption(_L(lang, "عدّل الحالة والوضع الحالي والخطوة القادمة ثم احفظ. المستهدف المكتمل يحدّث بنود جاهزية السفر المرتبطة به آلياً.",
                      "Edit, then save. A completed milestone updates the readiness items linked to it."))
    ed = st.data_editor(
        _dates(ms, ["Due Date", "Last Updated"]), key="gi_fu_ms", num_rows="dynamic", hide_index=True, use_container_width=True,
        column_config={
            "Milestone ID": st.column_config.TextColumn("المعرف", width="small"),
            "Track": st.column_config.SelectboxColumn("المسار", options=F.TRACKS),
            "Milestone": st.column_config.TextColumn("المستهدف", width="large"),
            "Journey Step": st.column_config.TextColumn("خطوة الرحلة"),
            "Owner": st.column_config.TextColumn("المالك"),
            "Role": st.column_config.TextColumn("الدور"),
            "Status": st.column_config.SelectboxColumn("الحالة", options=F.STATUSES),
            "Current": st.column_config.TextColumn("الوضع الحالي", width="large"),
            "Next Step": st.column_config.TextColumn("الخطوة القادمة", width="large"),
            "Waiting On": st.column_config.TextColumn("بانتظار (جهة / قرار)"),
            "Due Date": st.column_config.DateColumn("التاريخ المستهدف", format="DD/MM/YYYY"),
            "Last Updated": st.column_config.DateColumn("آخر تحديث", format="DD/MM/YYYY"),
            "Notes": st.column_config.TextColumn("ملاحظات")})
    c = st.columns(3)
    if c[0].button(_L(lang, "💾 حفظ المستهدفات", "💾 Save"), key="gi_fu_save", type="primary"):
        ed = ed[ed["Milestone"].notna() & (ed["Milestone"].astype(str).str.strip() != "")].copy()
        old = {str(r["Milestone ID"]): _sig(r) for _, r in ms.iterrows()}
        for i in ed.index:
            if not S.clean(ed.at[i, "Milestone ID"]):
                used = set(ed["Milestone ID"].dropna().astype(str))
                n = 1
                while f"M-{n:02d}" in used:
                    n += 1
                ed.at[i, "Milestone ID"] = f"M-{n:02d}"
        for col in ("Due Date", "Last Updated"):
            ed[col] = ed[col].map(F._iso)
        for i in ed.index:                                  # a changed row is stamped with today's date
            if old.get(str(ed.at[i, "Milestone ID"])) != _sig(ed.loc[i]):
                ed.at[i, "Last Updated"] = date.today().isoformat()
        S.put(dfs, S.MILESTONES, ed[S.COLUMNS[S.MILESTONES]].reset_index(drop=True))
        _save(dfs)
        st.success(_L(lang, "حُفظت المستهدفات", "Saved"))
        st.rerun()
    if c[1].button(_L(lang, "🗓️ إقفال الأسبوع في السجل", "🗓️ Close the week into the log"), key="gi_fu_snap", disabled=ms.empty):
        n = F.snapshot_week(dfs)
        _save(dfs)
        st.success(_L(lang, f"سُجلت حالة {n} مستهدفاً في {F.week_label()}", f"{n} milestones logged"))
    with c[2]:
        _download(dfs, lang, "gi_fu_x")

    st.markdown("---")
    _kpis(dfs, lang)

    log = S.get(dfs, S.WEEKLOG)
    if len(log):
        with st.expander(_L(lang, f"السجل الأسبوعي ({log['Week'].nunique()} أسبوع)", "Weekly log")):
            wk = st.selectbox(_L(lang, "الأسبوع", "Week"), list(dict.fromkeys(log["Week"].astype(str)))[::-1], key="gi_fu_logw")
            st.dataframe(log[log["Week"].astype(str) == wk].drop(columns=["Week"]).rename(columns={
                "Date": "تاريخ التحديث", "Milestone ID": "المعرف", "Milestone": "المستهدف", "Status": "الحالة", "Update": "التحديث",
                "Next Step": "الخطوة القادمة"}), hide_index=True, use_container_width=True)


def _kpis(dfs, lang):
    st.markdown(_L(lang, "#### 🔢 المؤشرات الرقمية", "#### 🔢 KPIs"))
    week = st.number_input(_L(lang, "أسبوع الإدخال", "Week"), 1, 104, max(1, F.week_no()), key="gi_fu_kw")
    st.caption(_L(lang, f"{F.week_label(int(week))} · القيم تراكمية. عدد الاجتماعات الموثقة في النظام حالياً: {len(S.get(dfs, S.ENGAGEMENTS))}",
                      f"{F.week_label(int(week))} · cumulative values. Meetings recorded in the app: {len(S.get(dfs, S.ENGAGEMENTS))}"))
    t = F.kpi_table(dfs)
    vals = S.get(dfs, S.KPI_VALUES)
    ws = F.week_start(int(week)).isoformat()
    this = {r["KPI"]: r["Value"] for _, r in vals.iterrows() if F._iso(r["Week Start"]) == ws}
    view = pd.DataFrame({"KPI": t["KPI"], "Track": t["Track"], "Target": pd.to_numeric(t["Target"], errors="coerce"),
                         "This Week": pd.to_numeric(t["KPI"].map(this), errors="coerce"),
                         "Last": pd.to_numeric(t["Last"], errors="coerce"), "Change": pd.to_numeric(t["Change"], errors="coerce"),
                         "Achieved": pd.to_numeric(t["Achieved"], errors="coerce")})
    ed = st.data_editor(view, key=f"gi_fu_kpi_{int(week)}", num_rows="dynamic", hide_index=True, use_container_width=True,
                        disabled=["Last", "Change", "Achieved"],
                        column_config={"KPI": st.column_config.TextColumn("المؤشر", width="large"),
                                       "Track": st.column_config.SelectboxColumn("المسار", options=F.TRACKS),
                                       "Target": st.column_config.NumberColumn("المستهدف"),
                                       "This Week": st.column_config.NumberColumn("قيمة الأسبوع"),
                                       "Last": st.column_config.NumberColumn("آخر قيمة"),
                                       "Change": st.column_config.NumberColumn("التغيير"),
                                       "Achieved": st.column_config.ProgressColumn("نسبة التحقق", format="percent", min_value=0, max_value=1)})
    if st.button(_L(lang, "💾 حفظ المؤشرات", "💾 Save KPIs"), key="gi_fu_ksave"):
        ed = ed[ed["KPI"].notna() & (ed["KPI"].astype(str).str.strip() != "")]
        S.put(dfs, S.KPIS, ed[["KPI", "Track", "Target"]].reset_index(drop=True))
        keep = S.get(dfs, S.KPI_VALUES)
        S.put(dfs, S.KPI_VALUES, keep[keep["KPI"].isin(set(ed["KPI"]))])
        for _, r in ed.iterrows():
            F.set_kpi(dfs, r["KPI"], None if pd.isna(r["This Week"]) else float(r["This Week"]), int(week))
        _save(dfs)
        st.success(_L(lang, "حُفظت المؤشرات", "Saved"))
        st.rerun()


# ── travel readiness ─────────────────────────────────────────────────────────
def render_readiness(dfs, lang):
    st.markdown(f"### 🧳 {_L(lang, 'بيان جاهزية السفر', 'Travel readiness')}")
    summary = F.readiness_summary(dfs)
    if summary.empty:
        st.info(_L(lang, "ارفع ملف «متابعة المبادرة وجاهزية السفر» من الشريط الجانبي، أو أضف دولة من الأسفل ليُنشأ لها بيان من النموذج.",
                       "Upload the follow-up workbook, or add a country below to start a statement from the template."))
    else:
        st.dataframe(summary, hide_index=True, use_container_width=True,
                     column_config={"الجاهزية": st.column_config.ProgressColumn(format="percent", min_value=0, max_value=1),
                                    "تاريخ السفر": st.column_config.DateColumn(format="DD/MM/YYYY")})
        st.caption(_L(lang, f"الجاهزية = «نعم» ÷ (البنود − «لا ينطبق»). جاهز للسفر من {F.READY_AT:.0%}، شبه جاهز من {F.NEAR_AT:.0%}.",
                          "Readiness = yes ÷ (items − not applicable)."))

    with st.expander(_L(lang, "➕ إضافة دولة", "➕ Add a country"), expanded=summary.empty):
        c = st.columns([2, 1, 1])
        name = c[0].text_input(_L(lang, "الدولة", "Country"), key="gi_rd_new")
        when = c[1].date_input(_L(lang, "تاريخ السفر", "Travel date"), value=None, key="gi_rd_new_d", format="DD/MM/YYYY")
        c[2].write("")
        if c[2].button(_L(lang, "إنشاء البيان", "Create"), key="gi_rd_add", disabled=not name.strip()):
            if F.add_country(dfs, name.strip(), when):
                _save(dfs)
                st.rerun()
            else:
                st.warning(_L(lang, "لهذه الدولة بيان قائم", "This country already has a statement"))
    if summary.empty:
        return

    st.markdown("---")
    country = st.selectbox(_L(lang, "الدولة", "Country"), list(summary["الدولة"]), key="gi_rd_c")
    fr = F.readiness(dfs, country)
    sc = F.score(fr)
    trip = F.travel_date(dfs, country)
    k = st.columns(5)
    new_date = k[0].date_input(_L(lang, "تاريخ السفر", "Travel date"), value=trip, key=f"gi_rd_d_{country}", format="DD/MM/YYYY")
    k[1].metric(_L(lang, "الجاهزية", "Readiness"), f"{sc['pct']:.0%}", sc["verdict"], delta_color="off")
    k[2].metric(_L(lang, "الأيام المتبقية", "Days left"), max(0, (trip - date.today()).days) if trip else "—")
    k[3].metric(_L(lang, "بنود متأخرة", "Late"), sc["late"])
    k[4].metric(_L(lang, "بنود غير مكتملة", "Open"), sc["open"])
    if new_date != trip:
        t = S.get(dfs, S.READY_TRIPS)
        t.loc[t["Country"].astype(str) == country, "Travel Date"] = F._iso(new_date)
        S.put(dfs, S.READY_TRIPS, t)
        _save(dfs)
        st.rerun()

    st.dataframe(F.by_section(fr), hide_index=True, use_container_width=True,
                 column_config={"الجاهزية": st.column_config.ProgressColumn(format="percent", min_value=0, max_value=1)})

    st.caption(_L(lang, "البنود التي بجانبها معرف مستهدف تأخذ حالتها آلياً من المتابعة الأسبوعية (مكتمل = نعم)، والباقي يُدخل يدوياً.",
                      "Items with a milestone ID take their status from the follow-up; the rest are entered here."))
    view = fr[["No", "Section", "Item", "Status", "Detail", "Owner", "Lead Days", "Due", "Deadline", "Linked Milestone", "Notes"]].copy()
    view["Lead Days"] = pd.to_numeric(view["Lead Days"], errors="coerce")
    ms_ids = [""] + list(S.get(dfs, S.MILESTONES)["Milestone ID"].dropna().astype(str))
    ed = st.data_editor(
        view, key=f"gi_rd_ed_{country}", num_rows="dynamic", hide_index=True, use_container_width=True, disabled=["Due", "Deadline"],
        column_config={
            "No": st.column_config.NumberColumn("#", width="small"),
            "Section": st.column_config.SelectboxColumn("القسم", options=[s for s, _ in F.TEMPLATE] + sorted(
                set(view["Section"].dropna().astype(str)) - {s for s, _ in F.TEMPLATE})),
            "Item": st.column_config.TextColumn("البند", width="large"),
            "Status": st.column_config.SelectboxColumn("الحالة", options=F.ANSWERS),
            "Detail": st.column_config.TextColumn("التفاصيل", width="large"),
            "Owner": st.column_config.TextColumn("المسؤول"),
            "Lead Days": st.column_config.NumberColumn("قبل السفر بـ (يوم)", min_value=0, max_value=120, step=1),
            "Due": st.column_config.DateColumn("تاريخ الجاهزية المطلوب", format="DD/MM/YYYY"),
            "Deadline": st.column_config.TextColumn("وضع الموعد"),
            "Linked Milestone": st.column_config.SelectboxColumn("مرتبط بمستهدف", options=ms_ids),
            "Notes": st.column_config.TextColumn("ملاحظات")})
    c = st.columns(3)
    if c[0].button(_L(lang, "💾 حفظ البيان", "💾 Save"), key=f"gi_rd_save_{country}", type="primary"):
        ed = ed[ed["Item"].notna() & (ed["Item"].astype(str).str.strip() != "")].copy()
        ed["No"] = pd.to_numeric(ed["No"], errors="coerce")
        top = int(ed["No"].max()) if ed["No"].notna().any() else 0
        for i in ed.index[ed["No"].isna()]:
            top += 1
            ed.at[i, "No"] = top
        ed["Country"] = country
        ed["Linked Milestone"] = ed["Linked Milestone"].map(lambda v: S.clean(v))
        rest = S.get(dfs, S.READINESS)
        rest = rest[rest["Country"].astype(str) != country]
        S.put(dfs, S.READINESS, pd.concat([rest, ed[S.COLUMNS[S.READINESS]]], ignore_index=True))
        _save(dfs)
        st.success(_L(lang, "حُفظ البيان", "Saved"))
        st.rerun()
    with c[1]:
        _download(dfs, lang, "gi_rd_x")
    with c[2]:
        if st.checkbox(_L(lang, "حذف بيان هذه الدولة", "Delete this statement"), key=f"gi_rd_del_{country}"):
            if st.button(_L(lang, "تأكيد الحذف", "Confirm delete"), key=f"gi_rd_delgo_{country}"):
                for tname in (S.READINESS, S.READY_TRIPS):
                    t = S.get(dfs, tname)
                    S.put(dfs, tname, t[t["Country"].astype(str) != country])
                _save(dfs)
                st.rerun()
