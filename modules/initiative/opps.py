# Opportunities: upload any file → Claude extracts the opportunity → review → card,
# linked to investors and financiers, and exported as PowerPoint slides.

import pandas as pd
import streamlit as st

from modules.initiative import store as S
from modules.initiative import entities as E
from modules.initiative import ai as AI
from modules.initiative import docgen as D
from modules.initiative.cards import link_opportunity, _save, _L, _v

FIELDS = [  # (column, Arabic label, kind)
    ("Title", "اسم الفرصة", "text"), ("City", "المدينة", "text"), ("Region", "المنطقة", "text"),
    ("Value (USD m)", "القيمة (مليون دولار)", "text"), ("Opportunity Type", "نوع الفرصة", "type"),
    ("Source", "المصدر", "text"), ("Sector", "القطاع", "text"), ("Owner Entity", "الجهة المالكة", "text"),
    ("Owner Contact", "التواصل لدى المالك", "text"), ("Offtaker", "هل يوجد مشترٍ؟", "text"),
    ("Expected Return", "العائد أو معدل الأرباح", "text"), ("Payback", "فترة الاسترداد", "text"),
    ("Land / Site", "الأرض أو الموقع", "text"), ("Status", "الحالة", "status"),
    ("Summary", "نبذة", "area"), ("Key Facts", "أهم الحقائق (يفصلها ؛)", "area"),
    ("Sector Incentives", "الحوافز القطاعية (يفصلها ؛)", "area"), ("Investor Incentives", "حوافز المستثمر (يفصلها ؛)", "area"),
]
DRAFTS = "gi_opp_drafts"


def render(dfs: dict, lang: str):
    _upload(dfs, lang)
    st.markdown("---")
    _list(dfs, lang)


def _form(prefix, o, lang):
    vals = {}
    c = st.columns(3)
    i = 0
    for col, label, kind in FIELDS:
        if kind == "area":
            continue
        box = c[i % 3]
        i += 1
        if kind == "type":
            opts = S.OPP_TYPES + ([o.get(col)] if S.clean(o.get(col)) and o.get(col) not in S.OPP_TYPES else [])
            vals[col] = box.selectbox(label, opts, index=opts.index(o[col]) if o.get(col) in opts else len(S.OPP_TYPES) - 1,
                                      key=f"{prefix}_{col}")
        elif kind == "status":
            vals[col] = box.selectbox(label, S.OPP_STATUSES, index=S.OPP_STATUSES.index(o[col]) if o.get(col) in S.OPP_STATUSES else 0,
                                      key=f"{prefix}_{col}")
        else:
            vals[col] = box.text_input(label, value=_v(o.get(col), ""), key=f"{prefix}_{col}")
    for col, label, kind in FIELDS:
        if kind == "area":
            vals[col] = st.text_area(label, value=_v(o.get(col), ""), key=f"{prefix}_{col}", height=80)
    return vals


def save_opportunity(dfs, vals: dict, source_file=None) -> str:
    df = S.get(dfs, S.OPPS)
    row = {c: None for c in df.columns}
    row.update({k: (S.clean(v) if not isinstance(v, (list, dict)) else "؛ ".join(map(str, v))) for k, v in vals.items() if k in df.columns})
    row["Opportunity ID"] = S.next_id(df, "Opportunity ID", "OP")
    row["Status"] = row.get("Status") or "متاحة"
    row["Source File"] = source_file
    row["Created"] = row["Last Updated"] = S.today()
    S.put(dfs, S.OPPS, pd.concat([df, pd.DataFrame([row])], ignore_index=True))
    return row["Opportunity ID"]


def _upload(dfs, lang):
    st.markdown(_L(lang, "### ➕ إضافة فرصة من ملف", "### ➕ Add an opportunity from a file"))
    st.caption(_L(lang, "ارفع الفرصة بأي صيغة: Excel أو PowerPoint أو Word أو PDF أو صورة. يستخرج Claude البيانات، "
                        "وتراجعها قبل الحفظ.", "Upload Excel, PowerPoint, Word, PDF or an image; review before saving."))
    files = st.file_uploader(_L(lang, "ملفات الفرصة", "Opportunity files"), accept_multiple_files=True,
                             type=["xlsx", "xls", "pptx", "docx", "pdf", "png", "jpg", "jpeg", "csv", "txt"], key="gi_opp_files")
    key = AI.get_key(st.session_state)
    c = st.columns(2)
    if c[0].button(_L(lang, "✨ استخراج الفرصة", "✨ Extract"), key="gi_opp_extract", disabled=not files or not key,
                   help=None if key else _L(lang, "أدخل مفتاح Claude API في تبويب الإعدادات", "Add the API key in Settings")):
        payload = [(f.name, f.getvalue()) for f in files]
        with st.spinner(_L(lang, "جارٍ قراءة الملفات…", "Reading…")):
            try:
                res = AI.opportunity(key, payload)
                kept = "؛ ".join(D.keep("opportunities", n, b) for n, b in payload)
                st.session_state[DRAFTS] = [dict(o, _src=kept) for o in res.get("opportunities", [])]
                if not st.session_state[DRAFTS]:
                    st.warning(_L(lang, "لم أجد فرصة في الملفات.", "No opportunity found."))
            except Exception as e:
                st.error(_L(lang, f"تعذر الاستخراج: {e}", f"Extraction failed: {e}"))
    if c[1].button(_L(lang, "✍️ إدخال يدوي", "✍️ Manual entry"), key="gi_opp_manual"):
        st.session_state[DRAFTS] = [{"_src": None}]

    drafts = st.session_state.get(DRAFTS) or []
    for n, o in enumerate(drafts):
        with st.container(border=True):
            st.markdown(_L(lang, f"**مسودة الفرصة {n + 1}** · راجع ثم احفظ", f"**Draft {n + 1}**"))
            vals = _form(f"gi_draft_{n}", o, lang)
            a, b = st.columns(2)
            if a.button(_L(lang, "💾 حفظ البطاقة", "💾 Save card"), key=f"gi_draft_save_{n}"):
                oid = save_opportunity(dfs, vals, o.get("_src"))
                _save(dfs)
                drafts.pop(n)
                st.session_state[DRAFTS] = drafts
                st.session_state["gi_opp_sel"] = oid
                st.success(_L(lang, f"حُفظت الفرصة {oid}", f"Saved {oid}"))
                st.rerun()
            if b.button(_L(lang, "حذف المسودة", "Discard"), key=f"gi_draft_del_{n}"):
                drafts.pop(n)
                st.session_state[DRAFTS] = drafts
                st.rerun()


def _list(dfs, lang):
    op = S.get(dfs, S.OPPS)
    st.markdown(_L(lang, f"### 💼 بطاقات الفرص ({len(op)})", f"### 💼 Opportunity cards ({len(op)})"))
    if op.empty:
        st.caption(_L(lang, "لا توجد فرص بعد.", "No opportunities yet."))
        return
    lk = S.get(dfs, S.LINKS)
    op = op.assign(_sector=op["Sector"].map(E.sector_bucket))
    f = st.columns(4)
    sec = f[0].multiselect(_L(lang, "القطاع", "Sector"), sorted(op["_sector"].unique()), key="gi_op_f_sec")
    typ = f[1].multiselect(_L(lang, "النوع", "Type"), sorted(op["Opportunity Type"].dropna().unique()), key="gi_op_f_typ")
    sta = f[2].multiselect(_L(lang, "الحالة", "Status"), S.OPP_STATUSES, key="gi_op_f_sta")
    q = f[3].text_input(_L(lang, "بحث", "Search"), key="gi_op_f_q")
    v = op
    if sec:
        v = v[v["_sector"].isin(sec)]
    if typ:
        v = v[v["Opportunity Type"].isin(typ)]
    if sta:
        v = v[v["Status"].isin(sta)]
    if q:
        v = v[v[["Title", "City", "Sector", "Source"]].astype(str).apply(lambda s: s.str.contains(q, case=False, na=False)).any(axis=1)]
    n_links = lk.groupby("Opportunity ID").size()
    show = v.assign(**{"المرتبطون": v["Opportunity ID"].map(n_links).fillna(0).astype(int)})
    st.dataframe(show[["Opportunity ID", "Title", "City", "Value (USD m)", "Opportunity Type", "Sector", "Source", "Status", "المرتبطون"]],
                 hide_index=True, use_container_width=True)
    st.download_button(_L(lang, f"⬇️ بطاقات PowerPoint للفرص المعروضة ({len(v)})", f"⬇️ PowerPoint cards ({len(v)})"),
                       data=D.opportunity_pptx(v.to_dict("records")), file_name="بطاقات_الفرص.pptx", key="gi_op_pptx_all",
                       mime="application/vnd.openxmlformats-officedocument.presentationml.presentation")

    ids = v["Opportunity ID"].tolist()
    cur = st.session_state.get("gi_opp_sel")
    sel = st.selectbox(_L(lang, "افتح بطاقة فرصة", "Open an opportunity card"), ids,
                       index=ids.index(cur) if cur in ids else 0,
                       format_func=lambda i: f"{i} · {op.set_index('Opportunity ID').at[i, 'Title']}", key="gi_op_open")
    if sel:
        _card(dfs, sel, lang)


def _card(dfs, oid, lang):
    op = S.get(dfs, S.OPPS)
    i = op.index[op["Opportunity ID"] == oid][0]
    o = op.loc[i]
    with st.container(border=True):
        st.markdown(f"## {_v(o['Title'])}")
        st.caption(" · ".join(x for x in (_v(o["Sector"], ""), _v(o["City"], ""), _v(o["Region"], ""), oid) if x))
        k = st.columns(4)
        k[0].metric(_L(lang, "القيمة (مليون دولار)", "Value (USD m)"), _v(o["Value (USD m)"]))
        k[1].metric(_L(lang, "النوع", "Type"), _v(o["Opportunity Type"]))
        k[2].metric(_L(lang, "العائد", "Return"), _v(o["Expected Return"]))
        k[3].metric(_L(lang, "الاسترداد", "Payback"), _v(o["Payback"]))
        a, b = st.columns(2)
        a.markdown(_L(lang, "**نبذة**", "**Summary**"))
        a.write(_v(o["Summary"]))
        a.write(f"{_L(lang, 'المصدر', 'Source')}: {_v(o['Source'])} · {_L(lang, 'المالك', 'Owner')}: {_v(o['Owner Entity'])}")
        a.write(f"{_L(lang, 'المشتري', 'Offtaker')}: {_v(o['Offtaker'])}")
        b.markdown(_L(lang, "**الحوافز القطاعية**", "**Sector incentives**"))
        for x in D._split(o["Sector Incentives"]) or ["—"]:
            b.write("• " + x)
        b.markdown(_L(lang, "**حوافز المستثمر**", "**Investor incentives**"))
        for x in D._split(o["Investor Incentives"]) or ["—"]:
            b.write("• " + x)
        st.download_button(_L(lang, "⬇️ بطاقة PowerPoint", "⬇️ PowerPoint card"), data=D.opportunity_pptx([o.to_dict()]),
                           file_name=f"{oid}.pptx", key=f"gi_op_pptx_{oid}",
                           mime="application/vnd.openxmlformats-officedocument.presentationml.presentation")
        src = S.clean(o["Source File"])
        if src:
            for n, rel in enumerate(src.split("؛ ")):
                data = D.load(rel.strip())
                if data:
                    st.download_button(_L(lang, f"⬇️ الملف الأصلي {n + 1}", f"⬇️ Source {n + 1}"), data=data,
                                       file_name=rel.strip().split("/")[-1], key=f"gi_op_src_{oid}_{n}")
    with st.expander(_L(lang, "✏️ تعديل الفرصة", "✏️ Edit")):
        vals = _form(f"gi_op_edit_{oid}", o.to_dict(), lang)
        if st.button(_L(lang, "💾 حفظ", "💾 Save"), key=f"gi_op_edit_save_{oid}"):
            for c_, v_ in vals.items():
                op.at[i, c_] = S.clean(v_)
            op.at[i, "Last Updated"] = S.today()
            S.put(dfs, S.OPPS, op)
            _save(dfs)
            st.rerun()

    st.markdown(_L(lang, "#### المستثمرون والممولون المرتبطون", "#### Linked investors and financiers"))
    lk = S.get(dfs, S.LINKS)
    mine = lk[lk["Opportunity ID"] == oid]
    if not mine.empty:
        st.dataframe(mine[["Entity", "Country", "Role", "Stage", "Presented On", "Fit", "Financing Amount (USD m)", "Financing Share %"]],
                     hide_index=True, use_container_width=True)
        st.caption(_L(lang, "تحديث المرحلة والملاءمة من بطاقة الجهة.", "Update stage and fit from the entity card."))
    ents = E.frame(dfs)
    ents = ents[ents["Group"].isin(["company", "investor", "family", "financier"]) & ~ents["Key"].isin(mine["Entity Key"])]
    bucket = E.sector_bucket(o["Sector"])
    ents = ents.assign(_m=(ents["Sector"] == bucket).astype(int)).sort_values(["_m", "Name"], ascending=[False, True])
    labels = {r["Key"]: f"{'⭐ ' if r['_m'] else ''}{r['Name']} · {r['Country']}" for _, r in ents.iterrows()}
    st.caption(_L(lang, "⭐ جهات في نفس قطاع الفرصة", "⭐ same sector"))
    c = st.columns([4, 2, 1])
    picks = c[0].multiselect(_L(lang, "ربط جهات", "Link entities"), list(labels), format_func=labels.get, key=f"gi_op_lk_{oid}")
    role = c[1].selectbox(_L(lang, "الدور", "Role"), S.LINK_ROLES, key=f"gi_op_lkr_{oid}")
    if c[2].button("➕", key=f"gi_op_lka_{oid}", disabled=not picks):
        ef = ents.set_index("Key")
        for k_ in picks:
            link_opportunity(dfs, oid, k_, ef.at[k_, "Name"], ef.at[k_, "Country"],
                             "ممول" if ef.at[k_, "Group"] == "financier" and role == "مستثمر" else role)
        st.rerun()
