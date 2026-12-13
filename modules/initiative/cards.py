# Entity cards: country → group (government, companies, investors, family offices,
# financiers, councils) → sector (private groups) → entity → its card.

from datetime import date

import pandas as pd
import streamlit as st

from modules.initiative import store as S
from modules.initiative import entities as E
from modules.initiative import ai as AI
from modules.initiative import docgen as D
from modules.persistence import save_session

NAV = "gi_nav"


def _L(lang, ar, en):
    return ar if lang == "ar" else en


def _save(dfs):
    st.session_state["dfs"] = dfs
    save_session(dfs)


def _nav():
    return st.session_state.setdefault(NAV, {"country": None, "group": None, "sector": None, "key": None})


def _go(**kw):
    n = _nav()
    n.update(kw)
    st.session_state[NAV] = n


AR_COLS = {"Link ID": "الرقم", "Title": "الفرصة", "City": "المدينة", "Value (USD m)": "القيمة (مليون دولار)",
           "Role": "الدور", "Stage": "مرحلة الرحلة", "Presented On": "تاريخ العرض", "Fit": "مناسبة له؟",
           "Financing Amount (USD m)": "مبلغ التمويل (مليون دولار)", "Financing Share %": "النسبة المطلوبة %",
           "Notes": "ملاحظات", "Task ID": "الرقم", "Task": "المهمة", "Owner": "المسؤول", "Priority": "الأولوية",
           "Due Date": "الموعد", "Status": "الحالة", "Entity": "الجهة", "Country": "الدولة", "Engagement ID": "الاجتماع"}


def colcfg(lang, cols, special: dict) -> dict:
    """Column settings with Arabic headers when the page is in Arabic."""
    out = {}
    for c in cols:
        label = AR_COLS.get(c, c) if lang == "ar" else c
        kind = special.get(c)
        if kind is None:
            out[c] = st.column_config.Column(label)
        elif kind[0] == "select":
            out[c] = st.column_config.SelectboxColumn(label, options=kind[1])
        elif kind[0] == "wide":
            out[c] = st.column_config.TextColumn(label, width="large")
    return out


def _v(x, dash="—"):
    return S.clean(x) or dash


ALL = "*"   # «all countries»: used for financiers, who are not tied to the country list


def _country_ar(dfs):
    c = S.get(dfs, S.COUNTRIES)
    out = {r["Country"]: S.clean(r["Country (AR)"]) or r["Country"] for _, r in c.iterrows()}
    out[ALL] = "كل الدول"
    return out


# ── page ─────────────────────────────────────────────────────────────────────
def render(dfs: dict, lang: str):
    ents = E.frame(dfs)
    if ents.empty:
        st.info(_L(lang, "لا توجد جهات بعد. ارفع الماستر تراكر من القائمة الجانبية.",
                   "No entities yet. Upload the Master Tracker from the sidebar."))
        return
    late = E.late_counts(dfs)
    ents["Late"] = ents["Key"].map(late).fillna(0).astype(int)
    car = _country_ar(dfs)
    n = _nav()
    _breadcrumb(dfs, n, car, lang)
    if not n["key"]:
        from modules.initiative import decks_ui as DU
        DU.render_add_entities(dfs, lang, n["country"])
    if n["key"]:
        _card(dfs, n["key"], car, lang)
    elif n["country"] and n["group"] and (n["sector"] or n["group"] not in E.PRIVATE):
        _entity_tiles(ents, n, lang)
    elif n["country"] and n["group"]:
        _sector_tiles(ents, n, lang)
    elif n["country"]:
        _group_tiles(ents, n, lang)
    else:
        _country_tiles(dfs, ents, car, lang)


def _breadcrumb(dfs, n, car, lang):
    parts = [("🌍 " + _L(lang, "الدول", "Countries"), dict(country=None, group=None, sector=None, key=None))]
    if n["country"]:
        parts.append((car.get(n["country"], n["country"]),
                      dict(country=None, group=None, sector=None, key=None) if n["country"] == ALL else dict(group=None, sector=None, key=None)))
        for k in ("gi_cty_daily_out", "gi_cty_deck_out"):
            if st.session_state.get("gi_cty_for") != n["country"]:
                st.session_state[k] = None
        st.session_state["gi_cty_for"] = n["country"]
    if n["group"]:
        g = E.GROUP[n["group"]]
        parts.append((f"{g[3]} {_L(lang, g[1], g[2])}", dict(sector=None, key=None)))
    if n["sector"]:
        parts.append((f"{E.SECTOR_ICON.get(n['sector'], '')} {n['sector']}", dict(key=None)))
    if n["key"]:
        _, _, r = E.record(dfs, n["key"])
        name = S.clean(r.get("Entity") if r is not None and "Entity" in r else (r.get("Council") if r is not None else "")) or n["key"]
        parts.append((name, {}))
    cols = st.columns(len(parts) + 1)
    for i, (label, target) in enumerate(parts):
        last = i == len(parts) - 1
        if cols[i].button(label, key=f"gi_bc_{i}", disabled=last, use_container_width=True):
            _go(**target)
            st.rerun()


def _tile(col, title, lines, key, button_label, late=0):
    with col.container(border=True):
        st.markdown(f"**{title}**")
        for ln in lines:
            st.caption(ln)
        if late:
            st.markdown(f":red[⏰ متأخر: {late}]")
        return st.button(button_label, key=key, use_container_width=True)


def _grid(items, per_row=4):
    for i in range(0, len(items), per_row):
        cols = st.columns(per_row)
        for c, it in zip(cols, items[i:i + per_row]):
            yield c, it


def _country_tiles(dfs, ents, car, lang):
    f = st.columns([3, 2, 2])
    q = f[0].text_input(_L(lang, "بحث عن دولة أو جهة", "Search a country or entity"), key="gi_cd_q")
    il = f[1].selectbox(_L(lang, "القائمة", "List"), ["", "ضمن القائمة", "خارج القائمة"],
                        format_func=lambda x: x or _L(lang, "الكل", "All"), key="gi_cd_il")
    only = f[2].checkbox(_L(lang, "دول فيها جهات فقط", "Countries with entities only"), value=True, key="gi_cd_only")
    if q:
        hits = ents[ents["Name"].str.contains(q, case=False, na=False)]
        if not hits.empty:
            st.markdown(_L(lang, "**جهات مطابقة**", "**Matching entities**"))
            for c, (_, r) in _grid(list(hits.head(16).iterrows())):
                g = E.GROUP.get(r["Group"], E.GROUP["other"])
                if _tile(c, r["Name"], [f"{car.get(r['Country'], r['Country'])} · {g[3]} {g[1]}"], f"gi_hit_{r['Key']}",
                         _L(lang, "فتح البطاقة", "Open card"), r["Late"]):
                    _go(country=r["Country"], group=r["Group"], sector=r["Sector"], key=r["Key"])
                    st.rerun()
    fin = ents[ents["Group"] == "financier"]
    if not fin.empty and not q:
        c0 = st.columns(4)[0]
        if _tile(c0, "🏦  " + _L(lang, "الممولون (كل الدول)", "Financiers (all countries)"),
                 [_L(lang, f"عدد الجهات: {len(fin)} · لا ينطبق عليها تصنيف القائمة", f"{len(fin)} entities · list not applicable")],
                 "gi_ct_fin", _L(lang, "عرض", "Open"), int(fin["Late"].sum())):
            _go(country=ALL, group="financier", sector=None, key=None)
            st.rerun()
    tg = S.get(dfs, S.TARGETS)
    inside = set(S.get(dfs, S.COUNTRIES)["Country"].dropna())
    stats = ents.groupby("Country").agg(n=("Key", "size"), late=("Late", "sum")).reset_index()
    if not only:
        extra = pd.DataFrame({"Country": sorted(inside - set(stats["Country"])), "n": 0, "late": 0})
        stats = pd.concat([stats, extra], ignore_index=True)
    stats["inside"] = stats["Country"].isin(inside)
    if il:
        stats = stats[stats["inside"] == (il == "ضمن القائمة")]
    if q:
        stats = stats[stats["Country"].str.contains(q, case=False, na=False) |
                      stats["Country"].map(lambda c: q in car.get(c, ""))]
    met = tg[tg["Status"].isin(["تم الاجتماع", "متابعة", "صفقة"])].groupby("Country").size()
    stats = stats.sort_values(["n"], ascending=False)
    st.caption(_L(lang, f"عدد الدول: {len(stats)} · اضغط على الدولة لعرض أنواع الجهات", f"{len(stats)} countries"))
    for c, (_, r) in _grid(list(stats.iterrows())):
        badge = "" if r["inside"] else _L(lang, " · خارج القائمة", " · outside list")
        if _tile(c, f"{car.get(r['Country'], r['Country'])}", [f"{r['Country']}{badge}",
                 _L(lang, f"الجهات: {r['n']} · تم الاجتماع: {int(met.get(r['Country'], 0))}", f"{r['n']} entities")],
                 f"gi_ct_{r['Country']}", _L(lang, "عرض", "Open"), int(r["late"])):
            _go(country=r["Country"], group=None, sector=None, key=None)
            st.rerun()


def _group_tiles(ents, n, lang):
    from modules.initiative import reports as R, decks as K
    dfs = st.session_state.get("dfs") or {}
    c = st.columns(2)
    if c[0].button(_L(lang, "📑 ملف المتابعة اليومية للدولة", "📑 Country daily tracker"), key="gi_cty_daily"):
        st.session_state["gi_cty_daily_out"] = R.daily_bytes(dfs, [n["country"]])
    if st.session_state.get("gi_cty_daily_out"):
        c[0].download_button(_L(lang, "⬇️ تنزيل", "⬇️ Download"), data=st.session_state["gi_cty_daily_out"],
                             file_name=f"المتابعة_اليومية_{n['country']}.xlsx", key="gi_cty_daily_dl")
    if c[1].button(_L(lang, "📊 العرض الخارجي للدولة (من بيانات النظام)", "📊 Country deck (system data)"), key="gi_cty_deck"):
        st.session_state["gi_cty_deck_out"] = K.country_external(dfs, n["country"])
    if st.session_state.get("gi_cty_deck_out"):
        c[1].download_button(_L(lang, "⬇️ تنزيل", "⬇️ Download"), data=st.session_state["gi_cty_deck_out"],
                             file_name=f"عرض_{n['country']}.pptx", key="gi_cty_deck_dl")
    e = ents[ents["Country"] == n["country"]]
    items = [(g, e[e["Group"] == g[0]]) for g in E.GROUPS]
    items = [(g, x) for g, x in items if len(x)]
    for c, (g, x) in _grid(items, 3):
        if _tile(c, f"{g[3]}  {_L(lang, g[1], g[2])}", [_L(lang, f"عدد الجهات: {len(x)}", f"{len(x)} entities")],
                 f"gi_gr_{g[0]}", _L(lang, "عرض", "Open"), int(x["Late"].sum())):
            _go(group=g[0], sector=None, key=None)
            st.rerun()


def _sector_tiles(ents, n, lang):
    e = ents[(ents["Country"] == n["country"]) & (ents["Group"] == n["group"])]
    counts = e.groupby("Sector").agg(n=("Key", "size"), late=("Late", "sum")).reset_index().sort_values("n", ascending=False)
    if len(counts) == 1:
        _go(sector=counts.iloc[0]["Sector"])
        st.rerun()
    for c, (_, r) in _grid(list(counts.iterrows())):
        if _tile(c, f"{E.SECTOR_ICON.get(r['Sector'], '')}  {r['Sector']}", [_L(lang, f"عدد الجهات: {r['n']}", f"{r['n']} entities")],
                 f"gi_sc_{r['Sector']}", _L(lang, "عرض", "Open"), int(r["late"])):
            _go(sector=r["Sector"], key=None)
            st.rerun()


def _entity_tiles(ents, n, lang):
    e = ents[((ents["Country"] == n["country"]) | (n["country"] == ALL)) & (ents["Group"] == n["group"])]
    if n["group"] in E.PRIVATE and n["sector"]:
        e = e[e["Sector"] == n["sector"]]
    order = {"A": 0, "B": 1, "C": 2}
    e = e.assign(_o=e["Priority"].map(order).fillna(3)).sort_values(["Late", "_o", "Name"], ascending=[False, True, True])
    for c, (_, r) in _grid(list(e.iterrows())):
        lines = [x for x in (r["Type"] + (f" · {r['Country']}" if n["country"] == ALL else ""), " · ".join(v for v in (_v(r["Status"], ""), (f"أولوية {r['Priority']}" if S.clean(r["Priority"]) else "")) if v)) if x]
        if _tile(c, r["Name"], lines, f"gi_en_{r['Key']}", _L(lang, "فتح البطاقة", "Open card"), int(r["Late"])):
            _go(key=r["Key"])
            st.rerun()


# ── the card ─────────────────────────────────────────────────────────────────
def _card(dfs, key, car, lang):
    table, idx, r = E.record(dfs, key)
    if r is None:
        st.warning(_L(lang, "لم أجد هذه الجهة.", "Entity not found."))
        return
    if table == S.COUNCILS:
        name, country, group, etype = r["Council"], r["Country"], "council", "مجلس أعمال"
    else:
        name, country = r["Entity"], r["Country"]
        etype = S.clean(r.get("Entity Type")) or S.clean(r.get("Type")) or ""
        group = E.group_of(etype, "company" if table == S.TARGETS else "gov")
    g = E.GROUP.get(group, E.GROUP["other"])
    meet = E.meetings(dfs, key, name)
    tk = E.tasks(dfs, key)
    lk = E.links(dfs, key)

    st.markdown(f"## {g[3]} {name}")
    st.caption(" · ".join(x for x in (car.get(country, country), etype, key, _v(r.get("In List"), "")) if x))

    last_meet = S.clean(meet["Date"].iloc[0]) if not meet.empty else None
    open_tasks = set(tk.loc[tk["Status"] != "مكتملة", "Task"].astype(str))
    late_n = int(tk["Late"].sum()) + (1 if table == S.TARGETS and E.is_late(r) and str(r.get("Next Step")) not in open_tasks else 0)
    k = st.columns(4)
    k[0].metric(_L(lang, "آخر اجتماع", "Last meeting"), last_meet or "—")
    k[1].metric(_L(lang, "آخر تحديث", "Last update"), _v(r.get("Last Updated")))
    k[2].metric(_L(lang, "مهام مفتوحة", "Open tasks"), int((tk["Status"] != "مكتملة").sum()))
    k[3].metric(_L(lang, "متأخرة", "Overdue"), late_n)
    if late_n:
        st.error(_L(lang, f"⏰ لدى هذه الجهة {late_n} بند متأخر", f"{late_n} overdue item(s)"))

    if group in E.PRIVATE and table == S.TARGETS:
        _private(dfs, table, idx, r, lk, lang)
    elif group == "financier":
        _financier(dfs, table, idx, r, key, name, country, lk, lang)
    elif group == "gov":
        _government(dfs, table, idx, r, lang)
    else:
        _council(dfs, table, idx, r, lang)

    if group not in ("gov",) and table != S.COUNCILS:
        _opps_block(dfs, key, name, country, group, lk, lang)
    _tasks_block(dfs, key, name, country, tk, lang)
    _meetings_block(meet, lang)
    _briefing_block(dfs, key, name, country, car, etype, r, meet, tk, lk, lang)


def _update(dfs, table, idx, values: dict):
    df = S.get(dfs, table)
    for c, v in values.items():
        if c not in df.columns:
            df[c] = None
        df.at[idx, c] = v if (v not in ("", None)) else None
    if "Last Updated" in df.columns:
        df.at[idx, "Last Updated"] = S.today()
    S.put(dfs, table, df)
    _save(dfs)


def _contact_lines(r, name_col="Contact Name", title_col="Title"):
    out = []
    for lbl, c in (("👤", name_col), ("🏷️", title_col), ("📱", "Mobile"), ("✉️", "Email")):
        if S.clean(r.get(c)):
            out.append(f"{lbl} {r.get(c)}")
    return out


def _sel(label, options, current, key):
    opts = list(options)
    cur = S.clean(current)
    if cur and cur not in opts:
        opts.append(cur)
    return st.selectbox(label, [""] + opts, index=([""] + opts).index(cur) if cur in opts else 0, key=key)


def _journey_line(dfs, key, r, lang):
    i = E.journey(dfs).get(key, -1)
    path = " ← ".join((f"**:green[{s}]**" if n == i else (s if n > i else f":gray[{s}]")) for n, s in enumerate(S.JOURNEY))
    flag = "  ·  :red[⚠️ يوجد تحديات]" if S.clean(r.get("Challenges")) else ""
    st.markdown(_L(lang, "**رحلة المستثمر:** ", "**Journey:** ") + (path if i >= 0 else _L(lang, "لم يبدأ بعد · ", "not started · ") + path) + flag)


def _private(dfs, table, idx, r, lk, lang):
    _journey_line(dfs, r["Target ID"], r, lang)
    a, b = st.columns(2)
    with a.container(border=True):
        st.markdown(_L(lang, "**التواصل**", "**Contact**"))
        for ln in _contact_lines(r) or ["—"]:
            st.write(ln)
        if S.clean(r.get("Other Contacts")):
            st.caption(_L(lang, "جهات اتصال أخرى: ", "Other contacts: ") + r["Other Contacts"])
        st.caption(_L(lang, "مدير العلاقة: ", "RM: ") + _v(r.get("RM")))
    with b.container(border=True):
        st.markdown(_L(lang, "**الوضع الحالي**", "**Status**"))
        st.write(f"{_L(lang, 'الحالة', 'Status')}: **{_v(r.get('Status'))}** · {_L(lang, 'الأولوية', 'Priority')}: {_v(r.get('Priority'))}")
        st.write(f"{_L(lang, 'الخطوة القادمة', 'Next step')}: {_v(r.get('Next Step'))} · {_v(r.get('Next Step Date'))}"
                 + ("  :red[⏰ متأخرة]" if E.is_late(r) else ""))
        st.write(f"{_L(lang, 'الإقامة المميزة', 'Premium residency')}: **{_v(r.get('Residency Status'), 'لم يُطرح')}**")
        st.write(f"{_L(lang, 'التحديات', 'Challenges')}: {_v(r.get('Challenges'))}")
        st.caption(f"{_L(lang, 'القطاع', 'Sector')}: {_v(r.get('Sector'))} · {_L(lang, 'المصدر', 'Source')}: {_v(r.get('Source File'))}"
                   + (f" · {_L(lang, 'موصى به من', 'Recommended by')}: {r.get('Recommended By')}" if S.clean(r.get('Recommended By')) else ""))
    with st.expander(_L(lang, "✏️ تحديث البطاقة", "✏️ Update card")):
        with st.form(f"gi_upd_{r['Target ID']}"):
            c = st.columns(3)
            stt = c[0].selectbox(_L(lang, "الحالة", "Status"), S.STATUSES,
                                 index=S.STATUSES.index(r["Status"]) if r.get("Status") in S.STATUSES else 0)
            pri = c[1].selectbox(_L(lang, "الأولوية", "Priority"), [""] + S.PRIORITIES,
                                 index=([""] + S.PRIORITIES).index(r["Priority"]) if r.get("Priority") in S.PRIORITIES else 0)
            res = c[2].selectbox(_L(lang, "الإقامة المميزة", "Premium residency"), S.RESIDENCY,
                                 index=S.RESIDENCY.index(r["Residency Status"]) if r.get("Residency Status") in S.RESIDENCY else 0)
            c = st.columns(3)
            nxt = c[0].text_input(_L(lang, "الخطوة القادمة", "Next step"), value=_v(r.get("Next Step"), ""))
            nd = c[1].text_input(_L(lang, "موعدها (YYYY-MM-DD)", "Date (YYYY-MM-DD)"), value=_v(r.get("Next Step Date"), ""))
            hq = c[2].selectbox(_L(lang, "نقل المقر الإقليمي؟", "Regional HQ?"), [""] + S.INTEREST,
                                index=([""] + S.INTEREST).index(r["Regional HQ"]) if r.get("Regional HQ") in S.INTEREST else 0)
            jopts = [""] + S.JOURNEY
            js = st.selectbox(_L(lang, "مرحلة رحلة المستثمر (قبل ربط الفرص)", "Journey stage"), jopts,
                              index=jopts.index(r["Journey Stage"]) if r.get("Journey Stage") in jopts else 0)
            ch = st.text_area(_L(lang, "التحديات", "Challenges"), value=_v(r.get("Challenges"), ""))
            rn = st.text_input(_L(lang, "ملاحظات الإقامة", "Residency notes"), value=_v(r.get("Residency Notes"), ""))
            c = st.columns(4)
            cn = c[0].text_input(_L(lang, "جهة الاتصال", "Contact"), value=_v(r.get("Contact Name"), ""))
            ti = c[1].text_input(_L(lang, "المنصب", "Title"), value=_v(r.get("Title"), ""))
            mo = c[2].text_input(_L(lang, "الجوال", "Mobile"), value=_v(r.get("Mobile"), ""))
            em = c[3].text_input(_L(lang, "البريد", "Email"), value=_v(r.get("Email"), ""))
            c = st.columns(2)
            et = c[0].selectbox(_L(lang, "نوع الجهة", "Entity type"), S.ENTITY_TYPES,
                                index=S.ENTITY_TYPES.index(r["Entity Type"]) if r.get("Entity Type") in S.ENTITY_TYPES else 0)
            sec = c[1].text_input(_L(lang, "القطاع", "Sector"), value=_v(r.get("Sector"), ""))
            if st.form_submit_button(_L(lang, "💾 حفظ", "💾 Save")):
                _update(dfs, table, idx, {"Journey Stage": js, "Status": stt, "Priority": pri, "Residency Status": res, "Next Step": nxt,
                                          "Next Step Date": nd, "Regional HQ": hq, "Challenges": ch, "Residency Notes": rn,
                                          "Contact Name": cn, "Title": ti, "Mobile": mo, "Email": em,
                                          "Entity Type": et, "Type Source": "تم التحقق", "Sector": sec})
                st.success(_L(lang, "حُفظت البطاقة", "Saved"))
                st.rerun()


def _government(dfs, table, idx, r, lang):
    name_col = "Representative" if table == S.STAKEHOLDERS else "Contact Name"
    a, b = st.columns(2)
    with a.container(border=True):
        st.markdown(_L(lang, "**المسؤول**", "**Official**"))
        for ln in _contact_lines(r, name_col) or ["—"]:
            st.write(ln)
    with b.container(border=True):
        st.markdown(_L(lang, "**ضابط الاتصال**", "**Liaison officer**"))
        st.write(f"👤 {_v(r.get('Liaison Officer'))}")
        st.write(f"📱 {_v(r.get('Liaison Contact'))}")
        if S.clean(r.get("Note")) or S.clean(r.get("Notes")):
            st.caption(_v(r.get("Note")) if table == S.STAKEHOLDERS else _v(r.get("Notes")))
    with st.expander(_L(lang, "✏️ تحديث", "✏️ Update")):
        with st.form(f"gi_gov_{idx}_{table}"):
            c = st.columns(2)
            lo = c[0].text_input(_L(lang, "ضابط الاتصال", "Liaison officer"), value=_v(r.get("Liaison Officer"), ""))
            lc = c[1].text_input(_L(lang, "تواصل ضابط الاتصال", "Liaison contact"), value=_v(r.get("Liaison Contact"), ""))
            c = st.columns(3)
            rep = c[0].text_input(_L(lang, "المسؤول", "Official"), value=_v(r.get(name_col), ""))
            ti = c[1].text_input(_L(lang, "المنصب", "Title"), value=_v(r.get("Title"), ""))
            mo = c[2].text_input(_L(lang, "التواصل", "Contact"), value=_v(r.get("Mobile"), ""))
            if st.form_submit_button(_L(lang, "💾 حفظ", "💾 Save")):
                _update(dfs, table, idx, {"Liaison Officer": lo, "Liaison Contact": lc, name_col: rep, "Title": ti, "Mobile": mo})
                st.rerun()


def _council(dfs, table, idx, r, lang):
    with st.container(border=True):
        if table == S.COUNCILS:
            st.write(f"{_L(lang, 'رئيس المجلس (الجانب السعودي)', 'Saudi chair')}: **{_v(r.get('Saudi Chair'))}** · 📱 {_v(r.get('Chair Contact'))}")
            st.write(f"{_L(lang, 'الجهة النظيرة', 'Counterpart')}: {_v(r.get('Counterpart'))} · {_v(r.get('Counterpart Head'))}")
            st.write(f"{_L(lang, 'أمين المجلس', 'Secretary')}: {_v(r.get('Secretary'))} · {_v(r.get('Secretary Contact'))}")
            st.caption(f"{_L(lang, 'التصنيف', 'Rating')}: {_v(r.get('Rating'))} · {_v(r.get('Notes'), '')}")
        else:
            for ln in _contact_lines(r, "Representative" if table == S.STAKEHOLDERS else "Contact Name") or ["—"]:
                st.write(ln)
    if table == S.COUNCILS:
        with st.expander(_L(lang, "✏️ تحديث", "✏️ Update")):
            with st.form(f"gi_co_{idx}"):
                c = st.columns(2)
                se = c[0].text_input(_L(lang, "أمين المجلس", "Secretary"), value=_v(r.get("Secretary"), ""))
                sc = c[1].text_input(_L(lang, "تواصل الأمين", "Secretary contact"), value=_v(r.get("Secretary Contact"), ""))
                no = st.text_area(_L(lang, "ملاحظات", "Notes"), value=_v(r.get("Notes"), ""))
                if st.form_submit_button(_L(lang, "💾 حفظ", "💾 Save")):
                    _update(dfs, table, idx, {"Secretary": se, "Secretary Contact": sc, "Notes": no})
                    st.rerun()


def _financier(dfs, table, idx, r, key, name, country, lk, lang):
    name_col = "Representative" if table == S.STAKEHOLDERS else "Contact Name"
    a, b = st.columns(2)
    with a.container(border=True):
        st.markdown(_L(lang, "**المسؤول**", "**Contact**"))
        for ln in _contact_lines(r, name_col) or ["—"]:
            st.write(ln)
    fin = lk[lk["Role"] == "ممول"]
    with b.container(border=True):
        st.markdown(_L(lang, "**التمويل**", "**Financing**"))
        amt = pd.to_numeric(fin["Financing Amount (USD m)"], errors="coerce").sum()
        st.write(f"{_L(lang, 'فرص يرغب بتمويلها', 'Opportunities to finance')}: **{len(fin)}**")
        st.write(f"{_L(lang, 'إجمالي مبلغ التمويل', 'Total financing')}: **{amt:,.0f} {_L(lang, 'مليون دولار', 'USD m')}**")
    rel = E.relations(dfs, key)
    tg = S.get(dfs, S.TARGETS)
    tg = tg[tg["Entity Type"].isin(["شركة", "شركة عائلية", "صندوق خاص", "مكتب عائلي", "صندوق سيادي"]) | tg["Entity Type"].isna()]
    opts = {r_["Target ID"]: f"{r_['Entity']} · {r_['Country']}" for _, r_ in tg.iterrows()}
    st.markdown(_L(lang, "**شركات القطاع الخاص المرتبطة**", "**Linked private companies**"))
    c = st.columns(2)
    for col, kind in zip(c, S.RELATION_KINDS):
        cur = rel[rel["Relation"] == kind]["Company Key"].tolist()
        pick = col.multiselect(kind, list(opts), default=[x for x in cur if x in opts], format_func=lambda x: opts.get(x, x),
                               key=f"gi_rel_{key}_{kind}")
        if set(pick) != set(cur):
            if col.button(_L(lang, "حفظ", "Save"), key=f"gi_rel_s_{key}_{kind}"):
                df = S.get(dfs, S.RELATIONS)
                df = df[~((df["Financier Key"] == key) & (df["Relation"] == kind))]
                rows = []
                for ck in pick:
                    rows.append({"Relation ID": None, "Financier Key": key, "Financier": name, "Company Key": ck,
                                 "Company": opts[ck].split(" · ")[0], "Relation": kind})
                df = pd.concat([df, pd.DataFrame(rows)], ignore_index=True)
                for i in df.index:
                    if not S.clean(df.at[i, "Relation ID"]):
                        df.at[i, "Relation ID"] = S.next_id(df, "Relation ID", "RL")
                S.put(dfs, S.RELATIONS, df)
                _save(dfs)
                st.rerun()


# ── blocks shared by cards ───────────────────────────────────────────────────
def _opps_block(dfs, key, name, country, group, lk, lang):
    st.markdown("---")
    st.markdown(_L(lang, "### 💼 الفرص المرتبطة", "### 💼 Linked opportunities"))
    op = S.get(dfs, S.OPPS)
    if not lk.empty:
        cols = ["Link ID", "Title", "City", "Value (USD m)", "Role", "Stage", "Presented On", "Fit",
                "Financing Amount (USD m)", "Financing Share %", "Notes"]
        ed = st.data_editor(lk[cols].astype(object).where(lk[cols].notna(), None), hide_index=True, use_container_width=True,
                            disabled=["Link ID", "Title", "City", "Value (USD m)"], key=f"gi_lk_ed_{key}",
                            column_config=colcfg(lang, cols, {"Stage": ("select", S.CLOSE_STAGES), "Fit": ("select", S.FIT),
                                                              "Role": ("select", S.LINK_ROLES)}))
        if st.button(_L(lang, "💾 حفظ الفرص", "💾 Save"), key=f"gi_lk_sv_{key}"):
            df = S.get(dfs, S.LINKS)
            pos = {v: i for i, v in df["Link ID"].items()}
            for _, x in ed.iterrows():
                i = pos.get(x["Link ID"])
                if i is None:
                    continue
                for c in cols[4:]:
                    df.at[i, c] = S.clean(x[c])
                df.at[i, "Last Updated"] = S.today()
            S.put(dfs, S.LINKS, df)
            _save(dfs)
            st.rerun()
        # closing path of each linked opportunity
        for _, x in lk.iterrows():
            stg = S.clean(x["Stage"])
            path = " ← ".join((f"**{s}**" if s == stg else s) for s in S.JOURNEY)
            st.caption(f"{_v(x['Title'])}: {path}" + ("  · :red[لم تناسبه]" if S.clean(x["Fit"]) == "لم تناسبه" else ""))
    else:
        st.caption(_L(lang, "لا توجد فرص مرتبطة بعد.", "No linked opportunities yet."))
    if not op.empty:
        free = op[~op["Opportunity ID"].isin(lk["Opportunity ID"])]
        c = st.columns([4, 2, 1])
        pick = c[0].selectbox(_L(lang, "ربط فرصة", "Link an opportunity"), [""] + free["Opportunity ID"].tolist(),
                              format_func=lambda x: (f"{x} · {free.set_index('Opportunity ID').at[x, 'Title']}" if x else "—"),
                              key=f"gi_lk_pick_{key}")
        role = c[1].selectbox(_L(lang, "الدور", "Role"), S.LINK_ROLES, index=1 if group == "financier" else 0,
                              key=f"gi_lk_role_{key}")
        if c[2].button("➕", key=f"gi_lk_add_{key}", disabled=not pick):
            link_opportunity(dfs, pick, key, name, country, role)
            st.rerun()


def link_opportunity(dfs, opp_id, key, name, country, role="مستثمر", stage="عرض الفرصة"):
    df = S.get(dfs, S.LINKS)
    if ((df["Opportunity ID"] == opp_id) & (df["Entity Key"] == key)).any():
        return
    row = {c: None for c in df.columns}
    row.update({"Link ID": S.next_id(df, "Link ID", "LK"), "Opportunity ID": opp_id, "Entity Key": key, "Entity": name,
                "Country": country, "Role": role, "Stage": stage, "Fit": "قيد الدراسة", "Last Updated": S.today()})
    S.put(dfs, S.LINKS, pd.concat([df, pd.DataFrame([row])], ignore_index=True))
    _save(dfs)


def add_task(dfs, key, name, country, task, owner=None, due=None, priority=None, engagement=None):
    df = S.get(dfs, S.TASKS)
    row = {c: None for c in df.columns}
    row.update({"Task ID": S.next_id(df, "Task ID", "TK"), "Entity Key": key, "Entity": name, "Country": country,
                "Task": task, "Owner": owner, "Due Date": due, "Priority": priority, "Status": "مفتوحة",
                "Engagement ID": engagement, "Created": S.today()})
    S.put(dfs, S.TASKS, pd.concat([df, pd.DataFrame([row])], ignore_index=True))


def _tasks_block(dfs, key, name, country, tk, lang):
    st.markdown("---")
    st.markdown(_L(lang, "### ✅ المهام", "### ✅ Tasks"))
    if not tk.empty:
        cols = ["Task ID", "Task", "Owner", "Priority", "Due Date", "Status", "Notes"]
        v = tk.sort_values(["Late", "Due Date"], ascending=[False, True])
        v = v.assign(Task=[("⏰ " if l else "") + str(t) for t, l in zip(v["Task"], v["Late"])])
        ed = st.data_editor(v[cols].astype(object).where(v[cols].notna(), None), hide_index=True, use_container_width=True,
                            disabled=["Task ID"], key=f"gi_tk_ed_{key}",
                            column_config=colcfg(lang, cols, {"Status": ("select", S.TASK_STATUSES),
                                                              "Priority": ("select", S.TASK_PRIORITIES), "Task": ("wide",)}))
        if st.button(_L(lang, "💾 حفظ المهام", "💾 Save tasks"), key=f"gi_tk_sv_{key}"):
            save_tasks(dfs, ed)
            st.rerun()
    with st.form(f"gi_tk_new_{key}", clear_on_submit=True):
        c = st.columns([4, 2, 2, 1])
        t = c[0].text_input(_L(lang, "مهمة جديدة", "New task"))
        o = c[1].text_input(_L(lang, "المسؤول", "Owner"))
        d = c[2].date_input(_L(lang, "الموعد", "Due"), value=None)
        if c[3].form_submit_button("➕") and t.strip():
            add_task(dfs, key, name, country, t.strip(), o or None, d.strftime("%Y-%m-%d") if d else None)
            _save(dfs)
            st.rerun()


def save_tasks(dfs, ed):
    df = S.get(dfs, S.TASKS)
    pos = {v: i for i, v in df["Task ID"].items()}
    for _, x in ed.iterrows():
        i = pos.get(x["Task ID"])
        if i is None:
            continue
        for c in ("Task", "Owner", "Priority", "Due Date", "Status", "Notes"):
            v = S.clean(x[c])
            if c == "Task" and v:
                v = v.replace("⏰ ", "")
            df.at[i, c] = v
        if S.clean(x["Status"]) == "مكتملة" and not S.clean(df.at[i, "Done On"]):
            df.at[i, "Done On"] = S.today()
    S.put(dfs, S.TASKS, df)
    _save(dfs)


def _meetings_block(meet, lang):
    st.markdown("---")
    st.markdown(_L(lang, "### 🤝 الاجتماعات", "### 🤝 Meetings"))
    if meet.empty:
        st.caption(_L(lang, "لا توجد اجتماعات مسجلة.", "No meetings yet."))
        return
    for _, m in meet.iterrows():
        with st.container(border=True):
            st.markdown(f"**{_v(m['Date'])}** · {_v(m['Type'])} · {_v(m['Channel'], '')}")
            if S.clean(m["Summary"]):
                st.write(m["Summary"])
            if S.clean(m["Next Steps"]):
                st.caption(_L(lang, "الخطوات التالية: ", "Next steps: ") + m["Next Steps"])
            data = D.load(S.clean(m.get("Minutes File")))
            if data:
                st.download_button(_L(lang, "⬇️ الوقائع", "⬇️ Minutes"), data=data,
                                   file_name=str(m["Minutes File"]).split("/")[-1].split("\\")[-1],
                                   key=f"gi_mdl_{m['Engagement ID']}")


def _briefing_block(dfs, key, name, country, car, etype, r, meet, tk, lk, lang):
    st.markdown("---")
    st.markdown(_L(lang, "### 📄 ملف تحضيري", "### 📄 Briefing file"))
    facts = [("الدولة", car.get(country, country)), ("نوع الجهة", etype)]
    for lbl, c in (("القطاع", "Sector"), ("الحالة", "Status"), ("الأولوية", "Priority"), ("جهة الاتصال", "Contact Name"),
                   ("المسؤول", "Representative"), ("المنصب", "Title"), ("الجوال", "Mobile"), ("البريد", "Email"),
                   ("مدير العلاقة", "RM"), ("الحضور في المملكة", "KSA Presence"), ("الإقامة المميزة", "Residency Status"),
                   ("حجم الاستثمار التقديري", "Indicative Ticket"), ("ضابط الاتصال", "Liaison Officer"),
                   ("رئيس المجلس", "Saudi Chair")):
        if c in r and S.clean(r.get(c)):
            facts.append((lbl, r.get(c)))
    card = {"name": name, "country": country, "country_ar": car.get(country, country), "type": etype, "facts": facts,
            "meetings": [[_v(m["Date"]), _v(m["Type"]), _v(m["Summary"]), _v(m["Next Steps"])] for _, m in meet.head(6).iterrows()],
            "opportunities": [[_v(x["Title"]), _v(x["City"]), _v(x["Value (USD m)"]), _v(x["Stage"]), _v(x["Fit"])] for _, x in lk.iterrows()],
            "tasks": [[_v(t["Task"]), _v(t["Owner"]), _v(t["Due Date"]), _v(t["Status"])] for _, t in tk[tk["Status"] != "مكتملة"].iterrows()],
            "challenges": S.clean(r.get("Challenges")),
            "default_points": _default_points(r, lk, meet)}
    key_ = AI.get_key(st.session_state)
    c = st.columns(2)
    if c[0].button(_L(lang, "📄 ملف من بيانات النظام", "📄 From system data"), key=f"gi_br_d_{key}"):
        st.session_state[f"gi_brief_{key}"] = D.briefing_docx(card)
    if c[1].button(_L(lang, "✨ ملف كامل بالذكاء الاصطناعي (نبذة ونقاط حديث)", "✨ Full file with AI"), key=f"gi_br_a_{key}",
                   disabled=not key_, help=None if key_ else _L(lang, "أدخل مفتاح Claude API في تبويب الإعدادات", "Add the API key in Settings")):
        ops = S.get(dfs, S.OPPS)
        sector_opps = ops[ops["Sector"].astype(str).map(E.sector_bucket) == E.sector_bucket(r.get("Sector"))].head(8)
        with st.spinner(_L(lang, "جارٍ إعداد الملف…", "Preparing…")):
            try:
                res = AI.briefing(key_, {**card, "record": {k: S.clean(v) for k, v in r.items() if S.clean(v)}},
                                  "فرص متاحة في نفس القطاع: " + "; ".join(f"{a} ({b})" for a, b in zip(sector_opps["Title"], sector_opps["City"])))
                st.session_state[f"gi_brief_{key}"] = D.briefing_docx(card, res)
            except Exception as e:
                st.error(_L(lang, f"تعذر الاتصال بـ Claude: {e}", f"Claude call failed: {e}"))
    data = st.session_state.get(f"gi_brief_{key}")
    if data:
        st.download_button(_L(lang, "⬇️ تنزيل الملف التحضيري", "⬇️ Download briefing"), data=data,
                           file_name=f"ملف_تحضيري_{name}.docx".replace("/", "_"), key=f"gi_br_dl_{key}",
                           mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")


def _default_points(r, lk, meet):
    pts = []
    if not meet.empty:
        pts.append(f"البناء على اجتماع {meet['Date'].iloc[0]}: {_v(meet['Summary'].iloc[0], '')}".strip(": "))
    for _, x in lk.iterrows():
        pts.append(f"عرض فرصة {_v(x['Title'])} في {_v(x['City'])} ومناقشة المرحلة الحالية ({_v(x['Stage'])})")
    if S.clean(r.get("Challenges")):
        pts.append("الاستماع للتحديات ومتابعة حلها: " + r["Challenges"])
    if S.clean(r.get("Residency Status")) in (None, "لم يُطرح"):
        pts.append("التعريف ببرنامج الإقامة المميزة للمستثمر")
    pts.append("التعريف بما تتيحه المملكة للمستثمر والحوافز القطاعية المتاحة")
    return pts
