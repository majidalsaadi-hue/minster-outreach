# Screens for the decks and exports, the base-deck settings, and adding entities from any file.

from datetime import date

import pandas as pd
import streamlit as st

from modules.initiative import store as S
from modules.initiative import entities as E
from modules.initiative import ai as AI
from modules.initiative import decks as K
from modules.initiative import reports as R
from modules.initiative import docgen as D
from modules.initiative import loader as LD
from modules.initiative.cards import _save, _L, _v

PPTX = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def _labels(dfs):
    c = S.get(dfs, S.COUNTRIES)
    m = {r["Country"]: f"{S.clean(r['Country (AR)']) or r['Country']} · {r['Country']}" for _, r in c.iterrows()}
    for x in E.frame(dfs)["Country"].dropna().unique():
        m.setdefault(x, x)
    return m


def _keep_output(key, data, name):
    st.session_state[key] = (data, name)


def _offer(key, label, mime):
    got = st.session_state.get(key)
    if got:
        st.download_button(label, data=got[0], file_name=got[1], mime=mime, key=f"{key}_dl")


# ── decks and exports (Reports tab) ──────────────────────────────────────────
def render_decks(dfs, lang):
    labels = _labels(dfs)
    countries = sorted(labels, key=lambda c: labels[c])
    key = AI.get_key(st.session_state)

    st.markdown(_L(lang, "### 📊 إعداد عرض", "### 📊 Build a deck"))
    kind = st.radio(_L(lang, "نوع العرض", "Deck"), ["minister", "minister_base", "external", "internal"], horizontal=True, key="gi_dk_kind",
                    format_func=lambda k: {"minister": _L(lang, "للوزير (تحديثي)", "Minister update"),
                                           "minister_base": _L(lang, "عرض الوزير المحفوظ + المتابعة", "Saved Minister deck + follow-up"),
                                           "external": _L(lang, "خارجي حسب الدولة", "External, by country"),
                                           "internal": _L(lang, "داخلي", "Internal")}[k])
    if kind == "minister":
        st.caption(_L(lang, "الصفحة الأولى مؤشرات عامة ورحلة المستثمر، ثم صفحة لكل دولة، ثم صفحة لكل مستثمر.",
                          "Overview, then one slide per country, then one per investor."))
        sel = st.multiselect(_L(lang, "الدول (فارغ = الدول النشطة)", "Countries (empty = active ones)"), countries,
                             format_func=labels.get, key="gi_dk_m_c")
        c = st.columns(2)
        scope = c[0].radio(_L(lang, "صفحات المستثمرين", "Investor slides"), ["active", "priority", "none"], horizontal=True,
                           key="gi_dk_m_s", format_func=lambda k: {"active": _L(lang, "من بدأت رحلتهم", "Started journey"),
                                                                   "priority": _L(lang, "أولوية أ", "Priority A"),
                                                                   "none": _L(lang, "بدون", "None")}[k])
        mx = c[1].number_input(_L(lang, "الحد الأقصى لصفحات المستثمرين", "Max investor slides"), 1, 200, 40, key="gi_dk_m_n")
        if st.button(_L(lang, "📊 إعداد عرض الوزير", "📊 Build"), key="gi_dk_m_go", type="primary"):
            with st.spinner("…"):
                _keep_output("gi_dk_m_out", K.minister_update(dfs, sel or None, scope, int(mx)),
                             f"تحديث_المبادرة_لمعالي_الوزير_{date.today():%Y%m%d}.pptx")
        _offer("gi_dk_m_out", _L(lang, "⬇️ تنزيل العرض", "⬇️ Download"), PPTX)

    elif kind == "minister_base":
        st.caption(_L(lang, "عرض الوزير المحفوظ كما هو، وتُضاف قبل شريحة الختام شرائح المتابعة الأسبوعية وجاهزية السفر من النظام.",
                          "The saved Minister deck as it is, plus the follow-up and travel-readiness slides."))
        if not K.has_base("minister"):
            st.warning(_L(lang, "احفظ عرض الوزير أولاً من تبويب الإعدادات.", "Save the Minister deck in Settings first."))
        elif st.button(_L(lang, "📊 تحديث عرض الوزير", "📊 Build"), key="gi_dk_mb_go", type="primary"):
            _keep_output("gi_dk_mb_out", K.minister_followup(dfs), f"عرض_الوزير_مع_المتابعة_{date.today():%Y%m%d}.pptx")
        _offer("gi_dk_mb_out", _L(lang, "⬇️ تنزيل العرض", "⬇️ Download"), PPTX)

    elif kind == "external":
        st.caption(_L(lang, "يبني على العرض الخارجي الأساسي المحفوظ (مثل رومانيا وبيلاروسيا)، ويعيد إنشاء شرائح الدولة: "
                            "الملخص، والفرص ونضجها، والخطوات القادمة والمطلوب من المجلس والسفارة والغرف، وقائمة الشركات.",
                      "Built on the saved external base deck; the country slides are regenerated."))
        if not K.has_base("external"):
            st.info(_L(lang, "لم يُحفظ عرض خارجي أساسي بعد، فسيُبنى العرض على قالب الوزارة فقط. احفظه من تبويب الإعدادات.",
                           "No base deck saved yet; the MISA template is used."))
        c = st.selectbox(_L(lang, "الدولة", "Country"), countries, format_func=labels.get, key="gi_dk_e_c")
        files = st.file_uploader(_L(lang, "ملفات عن الدولة بأي صيغة (اختياري): دراسات، محاضر، عروض، قوائم",
                                    "Files about the country (optional)"), accept_multiple_files=True, key="gi_dk_e_f",
                                 type=["pdf", "docx", "pptx", "xlsx", "csv", "txt", "png", "jpg", "jpeg"])
        use_ai = st.checkbox(_L(lang, "✨ صياغة المحتوى بالذكاء الاصطناعي من الملفات وبيانات النظام", "✨ Write content with AI"),
                             value=bool(key), disabled=not key, key="gi_dk_e_ai")
        if st.button(_L(lang, "📊 إعداد العرض الخارجي", "📊 Build"), key="gi_dk_e_go", type="primary"):
            ai = None
            if use_ai:
                payload = [(f.name, f.getvalue()) for f in files or []]
                for n, b in payload:
                    D.keep(f"countries/{c}", n, b)
                with st.spinner(_L(lang, "جارٍ قراءة الملفات وصياغة المحتوى…", "Writing…")):
                    try:
                        ai = AI.country_insights(key, payload, labels.get(c, c), K.country_data(dfs, c))
                    except Exception as e:
                        st.error(_L(lang, f"تعذر استخدام الذكاء الاصطناعي، وسيُبنى العرض من بيانات النظام: {e}", f"AI failed: {e}"))
            _keep_output("gi_dk_e_out", K.country_external(dfs, c, ai),
                         f"عرض_{labels.get(c, c).split(' · ')[0]}_{date.today():%Y%m%d}.pptx")
        _offer("gi_dk_e_out", _L(lang, "⬇️ تنزيل العرض", "⬇️ Download"), PPTX)

    else:
        st.caption(_L(lang, "العرض الداخلي المحفوظ كما هو، وتُضاف قبل شريحة الختام شريحتا آخر المستجدات من النظام.",
                          "The saved internal deck plus up-to-date status slides."))
        if not K.has_base("internal"):
            st.warning(_L(lang, "احفظ العرض الداخلي أولاً من تبويب الإعدادات.", "Save the internal deck in Settings first."))
        elif st.button(_L(lang, "📊 تحديث العرض الداخلي", "📊 Build"), key="gi_dk_i_go", type="primary"):
            _keep_output("gi_dk_i_out", K.internal_update(dfs), f"العرض_الداخلي_{date.today():%Y%m%d}.pptx")
        _offer("gi_dk_i_out", _L(lang, "⬇️ تنزيل العرض", "⬇️ Download"), PPTX)

    st.markdown("---")
    st.markdown(_L(lang, "### 📑 الماستر تراكر والمتابعة اليومية", "### 📑 Master Tracker and daily trackers"))
    st.caption(_L(lang, "يُصدَّران من النظام بآخر البيانات بالنموذج المعتمد. إذا عدّلت عليهما، ارفعهما من القائمة الجانبية فتتحدث البيانات.",
                      "Exported with the latest data; re-upload after editing."))
    c = st.columns(2)
    if c[0].button(_L(lang, "📑 الماستر تراكر", "📑 Master Tracker"), key="gi_mt_go"):
        _keep_output("gi_mt_out", R.master_bytes(dfs), f"Master_Tracker_{date.today():%Y%m%d}.xlsx")
    with c[0]:
        _offer("gi_mt_out", _L(lang, "⬇️ تنزيل الماستر", "⬇️ Download"), XLSX)
    dc = c[1].multiselect(_L(lang, "متابعة يومية لـ", "Daily tracker for"), countries, format_func=labels.get, key="gi_dt_c")
    if c[1].button(_L(lang, "📑 ملف المتابعة اليومية", "📑 Daily tracker"), key="gi_dt_go", disabled=not dc):
        _keep_output("gi_dt_out", R.daily_bytes(dfs, dc), f"المتابعة_اليومية_{'_'.join(labels.get(x, x).split(' · ')[0] for x in dc)}.xlsx")
    with c[1]:
        _offer("gi_dt_out", _L(lang, "⬇️ تنزيل المتابعة", "⬇️ Download"), XLSX)


# ── base decks (Settings tab) ────────────────────────────────────────────────
def render_bases(lang):
    st.markdown(_L(lang, "### 🗂️ العروض الأساسية", "### 🗂️ Base decks"))
    st.caption(_L(lang, "تُحفظ على هذا الجهاز فقط. الخارجي يُبنى عليه عرض كل دولة، والداخلي تُضاف إليه آخر المستجدات.",
                      "Kept on this computer only."))
    for kind, label in (("external", _L(lang, "العرض الخارجي الأساسي (مثل عرض رومانيا أو بيلاروسيا)", "External base deck")),
                        ("internal", _L(lang, "العرض الداخلي", "Internal deck")),
                        ("minister", _L(lang, "عرض الوزير (آخر نسخة معتمدة)", "Minister deck (latest approved version)"))):
        with st.container(border=True):
            st.markdown(f"**{label}**: " + ("✅ " + _L(lang, "محفوظ", "saved") if K.has_base(kind) else "❌ " + _L(lang, "غير محفوظ", "not saved")))
            f = st.file_uploader(_L(lang, "ارفع ملف PowerPoint", "Upload a PowerPoint"), type=["pptx"], key=f"gi_base_{kind}")
            if f is not None and st.button(_L(lang, "حفظ", "Save"), key=f"gi_base_save_{kind}"):
                try:
                    K.save_base(kind, f.getvalue())
                    st.success(_L(lang, "حُفظ", "Saved"))
                except Exception as e:
                    st.error(str(e))
            if K.has_base(kind):
                titles = K.slide_titles(kind)
                if kind == "external":
                    swap = [t for t in titles if any(k in t for k in K.COUNTRY_SLIDE_KEYS)]
                    st.caption(_L(lang, "شرائح الدولة التي يُعاد إنشاؤها: ", "Country slides regenerated: ") + (" | ".join(swap) or "—"))
                with st.expander(_L(lang, f"الشرائح ({len(titles)})", f"Slides ({len(titles)})")):
                    for i, t in enumerate(titles, 1):
                        st.write(f"{i}. {t[:90]}")


# ── add entities from any file (Entity cards tab) ────────────────────────────
DRAFT = "gi_ent_draft"


def render_add_entities(dfs, lang, country_hint=None):
    with st.expander(_L(lang, "➕ إضافة جهات من ملف (أي صيغة)", "➕ Add entities from a file")):
        st.caption(_L(lang, "بطاقة عمل، قائمة حضور، عرض شركة، Excel، صورة… تُنشأ البطاقات وتضاف للماستر ولمتابعة الدولة.",
                          "Business card, attendee list, company deck, Excel, image…"))
        key = AI.get_key(st.session_state)
        files = st.file_uploader(_L(lang, "الملفات", "Files"), accept_multiple_files=True, key="gi_ent_files",
                                 type=["pdf", "docx", "pptx", "xlsx", "csv", "txt", "png", "jpg", "jpeg"])
        hint = st.text_input(_L(lang, "الدولة (اختياري)", "Country (optional)"), value=country_hint or "", key="gi_ent_hint")
        if st.button(_L(lang, "✨ استخراج الجهات", "✨ Extract"), key="gi_ent_go", disabled=not files or not key,
                     help=None if key else _L(lang, "أدخل مفتاح Claude API في تبويب الإعدادات", "Add the API key in Settings")):
            payload = [(f.name, f.getvalue()) for f in files]
            with st.spinner("…"):
                try:
                    res = AI.entities(key, payload, hint)
                    src = "؛ ".join(D.keep("entities", n, b) for n, b in payload)
                    st.session_state[DRAFT] = (pd.DataFrame(res.get("entities", [])), src)
                except Exception as e:
                    st.error(_L(lang, f"تعذر الاستخراج: {e}", f"Failed: {e}"))
        got = st.session_state.get(DRAFT)
        if got is not None:
            df, src = got
            cols = ["Entity", "Country", "Entity Type", "Sector", "Contact Name", "Title", "Mobile", "Email", "Notes"]
            for c in cols:
                if c not in df.columns:
                    df[c] = None
            st.markdown(_L(lang, f"**راجع الجهات ({len(df)})** · الدولة بالإنجليزية", f"**Review ({len(df)})**"))
            ed = st.data_editor(df[cols], num_rows="dynamic", hide_index=True, use_container_width=True, key="gi_ent_ed",
                                column_config={"Entity Type": st.column_config.SelectboxColumn(options=S.ENTITY_TYPES)})
            a, b = st.columns(2)
            if a.button(_L(lang, "💾 إضافة للنظام", "💾 Add"), key="gi_ent_save", type="primary"):
                rep = add_entities(dfs, ed, src)
                st.session_state[DRAFT] = None
                st.success(_L(lang, f"أضيفت {rep['added']} جهة وحُدّثت {rep['updated']}", f"{rep['added']} added"))
                st.rerun()
            if b.button(_L(lang, "إلغاء", "Discard"), key="gi_ent_cancel"):
                st.session_state[DRAFT] = None
                st.rerun()


def add_entities(dfs, ed: pd.DataFrame, src=None) -> dict:
    stake_types = {"جهة حكومية", "غرفة أو مجلس أو جمعية"}
    inside = set(S.get(dfs, S.COUNTRIES)["Country"].dropna())
    targets, others = [], []
    for _, r in ed.iterrows():
        name, country = S.clean(r.get("Entity")), S.clean(r.get("Country"))
        if not name or not country:
            continue
        et = S.clean(r.get("Entity Type")) or "شركة"
        base = {"Country": country, "Entity": name, "Entity Type": et,
                "In List": S.NOT_APPLICABLE if et in S.FINANCIER_TYPES else ("ضمن القائمة" if country in inside else "خارج القائمة"),
                "Sector": S.clean(r.get("Sector")), "Email": S.clean(r.get("Email")), "Mobile": S.clean(r.get("Mobile")),
                "Title": S.clean(r.get("Title"))}
        if et in stake_types:
            others.append({**base, "Representative": S.clean(r.get("Contact Name")) or "—",
                           "Type": "جهة حكومية" if et == "جهة حكومية" else "جهة داعمة", "Note": S.clean(r.get("Notes"))})
        else:
            targets.append({**base, "Contact Name": S.clean(r.get("Contact Name")), "Notes": S.clean(r.get("Notes")),
                            "Type Source": "من ملف – يحتاج تحقق", "Role": "مستهدف", "Status": "لم يبدأ",
                            "Source File": src, "Last Updated": S.today()})
    a, u = LD._upsert(dfs, S.TARGETS, targets, ["Country", "Entity"], LD._KEEP_TARGET + ["Priority"], "Target ID", "TG")
    a2, u2 = LD._upsert(dfs, S.STAKEHOLDERS, others, ["Country", "Entity", "Representative"], keep_cols=["Note"])
    E.ensure_ids(dfs)
    _save(dfs)
    return {"added": a + a2, "updated": u + u2}
