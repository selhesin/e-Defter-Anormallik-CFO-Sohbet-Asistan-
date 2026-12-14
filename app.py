from __future__ import annotations

import streamlit as st

from engines import (
    analyze_benford,
    build_cfo_response,
    build_statements_and_ratios,
    clear_db,
    compare_years_and_months,
    detect_ledger_anomalies,
    export_excel_bytes,
    fmt_num,
    get_monthly_summary,
    ingest_files,
    load_journal,
    query_account_or_text,
)

st.set_page_config(
    page_title="JustThinkFinance | e-Defter Audit & CFO Bot",
    layout="wide",
)

st.markdown(
    """
    <style>
    .stApp { background-color: #F4F9FF; color: #0B132B; }
    [data-testid="stSidebar"] { background-color: #E6F0FA; border-right: 1px solid #C8DDF2; }
    .jtf-hero {
        background: linear-gradient(120deg, #0B132B 0%, #162854 100%);
        color: #FFFFFF;
        padding: 16px 22px;
        border-radius: 12px;
        margin-bottom: 12px;
        border-bottom: 4px solid #10B981;
    }
    .jtf-hero p { margin: 4px 0 0 0; color: #DCE9F9; font-size: 0.9rem; }
    </style>
    """,
    unsafe_allow_html=True,
)

if "lang" not in st.session_state:
    st.session_state["lang"] = "TR"
if "reset_ver" not in st.session_state:
    st.session_state["reset_ver"] = 0

UI = {
    "TR": {
        "title": "JustThinkFinance | Çok Yıllı & Çok Aylı e-Defter, Anormallik & CFO Botu",
        "subtitle": "Varlık • Kaynak • Net Satış • Net Kâr • Vergi • Yıl ve Ay Bazında Ayrıştırılmış Karşılaştırma",
        "clear_chat": "Sohbeti Temizle",
        "reset_all": "Tümünü Temizle",
        "db_file": "SQLite Veritabanı Yolu",
        "upload_lbl": "e-Defter Yükle (XML / ZIP — Çoklu Yıl & Ay)",
        "save_btn": "DB'ye Kaydet",
        "year_lbl": "Yıl Filtresi",
        "period_lbl": "Ay / Dönem Filtresi (YYYY-MM)",
        "all_opt": "Tümü",
        "api_lbl": "Gemini API Key (Opsiyonel)",
        "kpi_assets": "Varlık",
        "kpi_liab_eq": "Kaynak",
        "kpi_sales": "Net Satış",
        "kpi_income": "Net Kâr",
        "kpi_tax": "Vergi",
        "chat_ph": "Örn: '120', 'alıcılar', 'dönem/ay karşılaştır', 'önceki yıl', 'anormallikler', 'alacak devir hızı'...",
        "welcome": "Merhaba! Farklı yıllara ve bir yıl içinde birden fazla aya ait e-Defter dosyalarını yükleyebilirsin. Yukarıda önce **Varlık, Kaynak, Net Satış, Net Kâr ve Vergi** özetini görebilir, aşağıda yıl ve ay bazında ayrıştırılmış analiz yapabilirsin.",
        "tab_chat": "CFO & Denetim Chatbot",
        "tab_stmts": "Varlık/Kaynak, Net Satış/Kâr/Vergi & Dönem-Ay",
        "tab_audit": "Anormallik & Benford",
        "tab_excel": "Excel İndir",
    },
    "EN": {
        "title": "JustThinkFinance | Multi-Year & Multi-Month e-Defter, Anomaly & CFO Bot",
        "subtitle": "Assets • Liab. & Equity • Net Sales • Net Income • Tax • Separated Year & Month Breakdown",
        "clear_chat": "Clear Chat",
        "reset_all": "Reset All",
        "db_file": "SQLite Database Path",
        "upload_lbl": "Upload e-Defter (XML / ZIP — Multi-Year & Month)",
        "save_btn": "Save to DB",
        "year_lbl": "Year Filter",
        "period_lbl": "Month / Period Filter (YYYY-MM)",
        "all_opt": "ALL",
        "api_lbl": "Gemini API Key (Optional)",
        "kpi_assets": "Assets",
        "kpi_liab_eq": "Liab. & Equity",
        "kpi_sales": "Net Sales",
        "kpi_income": "Net Income",
        "kpi_tax": "Tax",
        "chat_ph": "E.g. '120', 'receivables', 'compare months/periods', 'previous year', 'anomalies', 'receivables turnover'...",
        "welcome": "Welcome! Upload e-Defter files across multiple years and multiple months per year. See **Assets, Liabilities & Equity, Net Sales, Net Income, and Tax** at the top, and explore separated year/month comparisons below.",
        "tab_chat": "CFO & Audit Chatbot",
        "tab_stmts": "Assets/Liab., Sales/Income/Tax & Periods",
        "tab_audit": "Anomalies & Benford",
        "tab_excel": "Export Excel",
    },
}

lang_choice = st.sidebar.radio("Dil / Language", ["TR", "EN"], index=0 if st.session_state["lang"] == "TR" else 1, horizontal=True)
st.session_state["lang"] = lang_choice
t = UI[lang_choice]

if "chat_log" not in st.session_state:
    st.session_state["chat_log"] = [{"role": "assistant", "content": t["welcome"], "table": None, "table_title": ""}]

rv = st.session_state["reset_ver"]

with st.sidebar:
    c1, c2 = st.columns(2)
    if c1.button(t["clear_chat"], use_container_width=True):
        st.session_state["chat_log"] = [{"role": "assistant", "content": t["welcome"], "table": None, "table_title": ""}]
        st.rerun()

    db_path = st.text_input(t["db_file"], value="data/edefter_multi.db", key=f"db_{rv}")

    if c2.button(t["reset_all"], type="secondary", use_container_width=True):
        clear_db(db_path)
        st.session_state["reset_ver"] += 1
        st.session_state["chat_log"] = [{"role": "assistant", "content": UI[st.session_state["lang"]]["welcome"], "table": None, "table_title": ""}]
        st.rerun()

    up_files = st.file_uploader(t["upload_lbl"], type=["xml", "zip"], accept_multiple_files=True, key=f"up_{rv}")
    if st.button(t["save_btn"], type="primary", use_container_width=True):
        res = ingest_files(up_files, db_path)
        for err in res["errors"]:
            st.warning(err)
        st.success(f"+{res['added_rows']:,} | skipped: {res['skipped_files']}")

    summary_df = get_monthly_summary(db_path)
    years = [t["all_opt"]] + (sorted(summary_df["Year"].dropna().unique().tolist()) if not summary_df.empty else [])
    sel_year_raw = st.selectbox(t["year_lbl"], years, index=0, key=f"yr_{rv}")
    sel_year = "ALL" if sel_year_raw == t["all_opt"] else sel_year_raw

    filtered_periods = summary_df[summary_df["Year"] == sel_year]["Period"].tolist() if (not summary_df.empty and sel_year != "ALL") else (summary_df["Period"].tolist() if not summary_df.empty else [])
    periods = [t["all_opt"]] + sorted(set(filtered_periods))
    sel_period_raw = st.selectbox(t["period_lbl"], periods, index=0, key=f"per_{rv}")
    sel_period = "ALL" if sel_period_raw == t["all_opt"] else sel_period_raw

    secret_key = ""
    try:
        secret_key = str(st.secrets.get("GEMINI_API_KEY", ""))
    except Exception:
        secret_key = ""
    api_key = (st.text_input(t["api_lbl"], type="password", key=f"api_{rv}") or secret_key).strip()

    if not summary_df.empty:
        with st.expander("Yüklü Yıl & Ay Dönemleri" if lang_choice == "TR" else "Loaded Years & Months"):
            st.dataframe(summary_df, use_container_width=True, hide_index=True)

st.markdown(f'<div class="jtf-hero"><h2>{t["title"]}</h2><p>{t["subtitle"]}</p></div>', unsafe_allow_html=True)

journal_df = load_journal(db_path, year_filter=sel_year, period_filter=sel_period)
pack = build_statements_and_ratios(journal_df, lang=lang_choice, tax_rate=0.25)
mizan_df = pack["mizan"]
bilanco_df = pack["bilanco"]
gelir_df = pack["gelir"]
donem_ozeti_df = pack["donem_ozeti"]
ratios_df = pack["rasyolar"]
kpis = pack["kpis"]
anomalies_df = detect_ledger_anomalies(journal_df, mizan_df, lang=lang_choice)
yr_comp_df, mo_comp_df = compare_years_and_months(db_path)
benford_df = analyze_benford(journal_df, lang=lang_choice)

# Sıra: 1. Varlık, 2. Kaynak, 3. Net Satış, 4. Net Kâr, 5. Vergi
k1, k2, k3, k4, k5 = st.columns(5)
k1.metric(t["kpi_assets"], f"{fmt_num(kpis['assets'])} TL")
k2.metric(t["kpi_liab_eq"], f"{fmt_num(kpis['liabilities_equity'])} TL")
k3.metric(t["kpi_sales"], f"{fmt_num(kpis['net_sales'])} TL")
k4.metric(t["kpi_income"], f"{fmt_num(kpis['net_income'])} TL")
k5.metric(t["kpi_tax"], f"{fmt_num(kpis['est_tax'])} TL")

tab1, tab2, tab3, tab4 = st.tabs([t["tab_chat"], t["tab_stmts"], t["tab_audit"], t["tab_excel"]])

with tab1:
    for m in st.session_state["chat_log"]:
        with st.chat_message(m["role"]):
            st.markdown(m["content"])
            if m.get("table") is not None and not m["table"].empty:
                if m.get("table_title"):
                    st.caption(m["table_title"])
                st.dataframe(m["table"], use_container_width=True, hide_index=True)

    user_q = st.chat_input(t["chat_ph"])
    if user_q:
        st.session_state["chat_log"].append({"role": "user", "content": user_q, "table": None, "table_title": ""})
        with st.chat_message("user"):
            st.markdown(user_q)

        acc_sum, _ = query_account_or_text(db_path, user_q, year_filter=sel_year, period_filter=sel_period)
        resp = build_cfo_response(
            question=user_q,
            lang=lang_choice,
            api_key=api_key,
            acc_summary=acc_sum,
            anomalies_df=anomalies_df,
            ratios_df=ratios_df,
            yr_comp_df=yr_comp_df,
            mo_comp_df=mo_comp_df,
            donem_ozeti_df=donem_ozeti_df,
            benford_df=benford_df,
            bilanco_df=bilanco_df,
            gelir_df=gelir_df,
        )
        st.session_state["chat_log"].append({
            "role": "assistant",
            "content": resp["text"],
            "table": resp["table"],
            "table_title": resp["table_title"],
        })
        with st.chat_message("assistant"):
            st.markdown(resp["text"])
            if resp["table"] is not None and not resp["table"].empty:
                if resp["table_title"]:
                    st.caption(resp["table_title"])
                st.dataframe(resp["table"], use_container_width=True, hide_index=True)

with tab2:
    st.markdown("**Yıl ve Ay (Dönem) Bazlı Ayrıştırılmış Özet**" if lang_choice == "TR" else "**Separated Year & Month Summary**")
    st.dataframe(donem_ozeti_df, use_container_width=True, hide_index=True)

    c_l, c_r = st.columns(2)
    with c_l:
        st.markdown("**Bilanço (Varlık & Kaynak)**" if lang_choice == "TR" else "**Balance Sheet (Assets & Liab./Eq.)**")
        st.dataframe(bilanco_df, use_container_width=True, hide_index=True)
    with c_r:
        st.markdown("**Gelir Tablosu (Net Satış, Net Kâr & Vergi)**" if lang_choice == "TR" else "**Income Statement (Sales, Income & Tax)**")
        st.dataframe(gelir_df, use_container_width=True, hide_index=True)

    st.markdown("**Yıllar Arası Karşılaştırma**" if lang_choice == "TR" else "**Year-over-Year Comparison**")
    st.dataframe(yr_comp_df, use_container_width=True, hide_index=True)

    st.markdown("**Aylar / Dönemler Arası Karşılaştırma (YYYY-MM)**" if lang_choice == "TR" else "**Month / Period Comparison (YYYY-MM)**")
    st.dataframe(mo_comp_df, use_container_width=True, hide_index=True)

    st.markdown("**Rasyolar**" if lang_choice == "TR" else "**Ratios**")
    st.dataframe(ratios_df, use_container_width=True, hide_index=True)

with tab3:
    st.markdown("**Anormallikler**" if lang_choice == "TR" else "**Anomalies**")
    st.dataframe(anomalies_df, use_container_width=True, hide_index=True)
    st.markdown("**Benford Analizi**" if lang_choice == "TR" else "**Benford Analysis**")
    st.dataframe(benford_df, use_container_width=True, hide_index=True)

with tab4:
    xlsx_data = export_excel_bytes(
        summary_df=summary_df,
        donem_ozeti_df=donem_ozeti_df,
        mizan_df=mizan_df,
        bilanco_df=bilanco_df,
        gelir_df=gelir_df,
        ratios_df=ratios_df,
        anomalies_df=anomalies_df,
        yr_comp_df=yr_comp_df,
        mo_comp_df=mo_comp_df,
    )
    st.download_button(
        label="Excel Raporunu İndir (.xlsx)" if lang_choice == "TR" else "Download Excel Report (.xlsx)",
        data=xlsx_data,
        file_name="JustThinkFinance_MultiYear_MultiMonth_CFO.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
