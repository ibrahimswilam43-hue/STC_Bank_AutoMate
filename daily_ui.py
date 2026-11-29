import datetime as dt
import re
from zoneinfo import ZoneInfo

import pandas as pd
import streamlit as st

from daily_report import (
    DEFAULT_SUBSTATE_MAP,
    FB_BP,
    FB_PTP,
    build_new_columns,
    DEFAULT_REACHED,
    all_feedback_states,
    clean_text,
    data_only_xlsx,
    patch_report,
    read_followup_claims,
    read_followup_last_note,
    read_portfolio,
    read_report_data,
    unmapped_substates,
)


@st.cache_data(show_spinner="بقرا ملف المحفظة الكاملة...")
def _portfolio(b):
    return read_portfolio(b)


@st.cache_data(show_spinner="بقرا ملف النشاط...")
def _notes(b):
    return read_followup_last_note(b)


@st.cache_data(show_spinner="بقرا الحسابات اللي ليها نشاط...")
def _claims(b):
    return read_followup_claims(b)


@st.cache_data(show_spinner="بقرا شيت data...")
def _report(b):
    return read_report_data(b)


def _out_name(orig: str, run_date: dt.date) -> str:
    stamp = run_date.strftime("%d-%m-%Y")
    base = orig.rsplit(".", 1)[0]
    if re.search(r"\d{2}-\d{2}-\d{4}", base):
        base = re.sub(r"\d{2}-\d{2}-\d{4}", stamp, base)
    else:
        base = f"{base}_{stamp}"
    return base + ".xlsx"


def render_daily():
    st.subheader("📑 التقرير اليومي")
    st.caption("بيفضّي الأعمدة في شيت data ويملاها من المحفظة الكاملة المحدّثة + نشاط الشهر. باقي الشيتات (dashboard / summary) بتفضل زي ما هي.")

    c1, c2, c3 = st.columns(3)
    reports = c1.file_uploader("1) تقارير الأداء (Credit Card و/أو Micro Stage2)", type=["xlsx"], accept_multiple_files=True, key="d_reports")
    port_f = c2.file_uploader("2) المحفظة الكاملة المحدّثة", type=["xlsx"], key="d_port")
    follow_f = c3.file_uploader("3) نشاط الشهر (debtor_followup)", type=["xlsx"], key="d_follow")

    if not (reports and port_f and follow_f):
        st.info("ارفع الملفات الثلاثة عشان نبدأ.")
        return

    today = dt.datetime.now(ZoneInfo("Africa/Cairo")).date()
    run_date = st.date_input("تاريخ اليوم (بيتحدد بيه Broken Promise / PTP واسم الملف)", value=today, key="d_date")

    try:
        P = _portfolio(port_f.getvalue())
    except ValueError as err:
        st.error(str(err))
        return
    N = _notes(follow_f.getvalue())
    A = _claims(follow_f.getvalue())

    # ---------- جدول ترجمة Sub State
    st.markdown("**ترجمة Sub State → feedback** (عدّل أو ضيف صفوف لو في قيمة جديدة)")
    unm = unmapped_substates(P, DEFAULT_SUBSTATE_MAP)
    base = [{"Sub State": k, "feedback": v} for k, v in DEFAULT_SUBSTATE_MAP.items()] + [{"Sub State": u, "feedback": ""} for u in unm]
    if unm:
        st.warning("قيم Sub State جديدة مش في الترجمة، هتفضل زي ما هي لو سبتها فاضية: " + " · ".join(unm))
    edited = st.data_editor(pd.DataFrame(base), num_rows="dynamic", use_container_width=True, hide_index=True, key=f"d_map_{'|'.join(unm)}")
    mapping = {clean_text(r["Sub State"]): clean_text(r["feedback"]) for _, r in edited.iterrows() if clean_text(r["Sub State"]) and clean_text(r["feedback"])}

    st.markdown("**حالات «تم الوصول»** (أي feedback تانية = «لم يتم الوصول»)")
    options = all_feedback_states(P, mapping)
    reached = st.multiselect(
        "الـ feedback اللي معناه إننا وصلنا للعميل",
        options=options,
        default=[o for o in DEFAULT_REACHED if o in options],
        key="d_reached",
        help="بيتحسب على الـ feedback النهائي، بعد تعديل حالة المعالجة (Paid / Processing fee paid / Partial payment) وبعد under progress.",
    )

    st.divider()
    for f in reports:
        b = f.getvalue()
        data = _report(b)
        new, stats = build_new_columns(data, P, N, mapping, run_date, reached, A)
        ptype = clean_text(data["نوع المحفظة-التمويل"].iloc[0]) if "نوع المحفظة-التمويل" in data else ""
        st.markdown(f"### {ptype or f.name}")
        k = st.columns(7)
        k[0].metric("الحسابات", stats["rows"])
        k[1].metric("مش في المحفظة الكاملة", stats["not_in_portfolio"], help="feedback = under progress")
        k[2].metric("من غير بيانات تحديث", stats["no_update_data"], help="موجودين في المحفظة بس New_DPD أو الحالة فاضيين")
        k[3].metric("نوت اتكتب تلقائي", stats["notes_filled"])
        k[4].metric("PTP/Broken بدون تاريخ", stats["pr_without_date"], help="اتساب الـ feedback زي ما هو ومن غير promise date")
        k[6].metric("اتحوّلوا under progress (مالهمش نشاط)", stats["forced_progress"], help="مش في ملف النشاط ومفيهمش معالج ولا مسدد أقل من القسط")
        k[5].metric("تم الوصول", stats["reached"], f"{stats['reached'] / max(stats['rows'], 1):.0%}", delta_color="off")

        l, r = st.columns(2)
        l.dataframe(new["feedback"].value_counts().rename("العدد"), use_container_width=True)
        r.dataframe(new["حالة المعالجة - التمويل"].value_counts().rename("العدد"), use_container_width=True)
        with st.expander("معاينة أول 50 صف"):
            prev = pd.concat([data[["Opportunity"]], new], axis=1).head(50)
            st.dataframe(prev, use_container_width=True)

        key = f"d_out_{f.name}_{f.size}_{run_date}_{hash(str(sorted(mapping.items())) + str(sorted(reached)))}"
        if st.button("⚙️ جهّز الملف", key="b_" + key, type="primary"):
            with st.spinner("بكتب الملف..."):
                full_b, warns, info = patch_report(b, data, new, f"{run_date:%Y-%m-%d}")
                st.session_state[key] = (full_b, data_only_xlsx(data, new), warns, info)
        if key in st.session_state:
            full, only, warns, info = st.session_state[key]
            for w in warns:
                st.warning(w)
            if info:
                st.success(f"الداشبورد اتظبطت على الداتا: {info['collectors']} محصّل · {info['feedback']} حالة feedback · {info['buckets']} بوكيت · {info['transitions']} انتقال")
            d1, d2 = st.columns(2)
            d1.download_button("⬇️ التقرير كامل (بالداشبورد)", full, file_name=_out_name(f.name, run_date),
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl1_" + key)
            d2.download_button("⬇️ شيت data بس (للنسخ واللصق)", only, file_name="data_" + _out_name(f.name, run_date),
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl2_" + key)
            st.caption("افتح التقرير في Excel واعمل Data → Refresh All عشان الجداول والشارتس تتحدث.")
        st.divider()
