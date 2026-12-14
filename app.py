from __future__ import annotations

import pandas as pd
import streamlit as st

from engines import (
    analyze_benford,
    build_cfo_response,
    build_dynamic_upload_analysis,
    build_statements_and_ratios,
    clear_db,
    compare_years_and_months,
    detect_ledger_anomalies,
    export_excel_bytes,
    fmt_num,
    format_df_decimals,
    generate_year_comparison_commentary,
    get_company_card,
    get_monthly_summary,
    ingest_files,
    load_journal,
    query_account_or_text,
    query_by_entry_no,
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
    .jtf-company-card {
        background: #FFFFFF;
        border: 1px solid #C8DDF2;
        border-left: 5px solid #10B981;
        border-radius: 10px;
        padding: 12px 16px;
        margin-bottom: 12px;
    }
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
        "title": "JustThinkFinance | e-Defter Denetim, Firma Kartı & CFO Botu",
        "subtitle": "Maks. 24 Ay (Tek Ay / Çoklu Dönem) • Çalıştır Butonu • Firma Kartı • Dinamik Slider • Varlık/Kaynak • Net Satış • Net Kâr • Vergi",
        "clear_chat": "Sohbeti Temizle",
        "reset_all": "Tümünü Temizle",
        "db_file": "SQLite Veritabanı Yolu",
        "upload_lbl": "e-Defter Yükle (XML / ZIP — Maks. 24 Ay)",
        "save_btn": "DB'ye Kaydet",
        "run_btn": "ÇALIŞTIR & ANALİZ ET",
        "year_lbl": "Yıl Filtresi",
        "period_lbl": "Ay / Dönem Filtresi (YYYY-MM)",
        "all_opt": "Tümü",
        "min_amt_lbl": "Dinamik Min. Satır Tutarı (TL)",
        "tax_rate_lbl": "Dinamik Vergi Oranı (%)",
        "api_lbl": "Gemini API Key (Opsiyonel)",
        "kpi_assets": "Varlık (Aktif)",
        "kpi_liab_eq": "Kaynak (Pasif)",
        "kpi_sales": "Net Satış",
        "kpi_income": "Net Kâr",
        "kpi_tax": "Vergi",
        "tab_chat": "1. CFO & Denetim Chatbot",
        "tab_stmts": "2. Mali Tablolar (Aktif/Pasif & Gelir)",
        "tab_search": "3. Hesap & Yevmiye No Arama",
        "tab_yoy": "4. Dönemler & Kırılımlar",
        "tab_audit": "5. Anormallik & Benford",
        "tab_excel": "6. Excel İndir",
        "welcome": "Merhaba! e-Defter dosyalarını yükleyip **ÇALIŞTIR & ANALİZ ET** butonuna basabilirsin; firma kartı, mali tablolar ve dinamik özet anında açılır.",
    },
    "EN": {
        "title": "JustThinkFinance | e-Defter Audit, Company Card & CFO Bot",
        "subtitle": "Up to 24 Months • Run Button • Company Card • Dynamic Slider • Assets/Liab. & Eq. • Net Sales • Net Income • Tax",
        "clear_chat": "Clear Chat",
        "reset_all": "Reset All",
        "db_file": "SQLite Database Path",
        "upload_lbl": "Upload e-Defter (XML / ZIP — Max 24 Months)",
        "save_btn": "Save to DB",
        "run_btn": "RUN & ANALYZE",
        "year_lbl": "Year Filter",
        "period_lbl": "Month / Period Filter (YYYY-MM)",
        "all_opt": "ALL",
        "min_amt_lbl": "Dynamic Min. Line Amount (TL)",
        "tax_rate_lbl": "Dynamic Tax Rate (%)",
        "api_lbl": "Gemini API Key (Optional)",
        "kpi_assets": "Assets (Active)",
        "kpi_liab_eq": "Liab. & Eq. (Passive)",
        "kpi_sales": "Net Sales",
        "kpi_income": "Net Income",
        "kpi_tax": "Tax",
        "tab_chat": "1. CFO & Audit Chatbot",
        "tab_stmts": "2. Financial Statements",
        "tab_search": "3. Account & Journal Search",
        "tab_yoy": "4. Periods & Breakdowns",
        "tab_audit": "5. Anomalies & Benford",
        "tab_excel": "6. Export Excel",
        "welcome": "Welcome! Upload e-Defter files and click **RUN & ANALYZE** to populate the company card, financial statements, and dynamic briefing.",
    },
}

lang_choice = st.sidebar.radio("Dil / Language", ["TR", "EN"], index=0 if st.session_state["lang"] == "TR" else 1, horizontal=True)
st.session_state["lang"] = lang_choice
t = UI[lang_choice]

if "chat_log" not in st.session_state:
    st.session_state["chat_log"] = [{"role": "assistant", "content": t["welcome"], "table": None, "table_title": ""}]

rv = st.session_state["reset_ver"]


def _run_ingestion_and_briefing(files_to_ingest, target_db: str, active_lang: str) -> None:
    res = ingest_files(files_to_ingest, target_db)
    for err in res["errors"]:
        st.warning(err)
    st.success(f"+{res['added_rows']:,} | skipped: {res['skipped_files']}")

    j_fresh = load_journal(target_db, year_filter="ALL", period_filter="ALL")
    s_fresh = get_monthly_summary(target_db)
    p_fresh = build_statements_and_ratios(j_fresh, lang=active_lang, tax_rate=0.25)
    a_fresh = detect_ledger_anomalies(j_fresh, p_fresh["mizan"], lang=active_lang)

    dyn_text, dyn_tbl, dyn_title = build_dynamic_upload_analysis(
        df_j=j_fresh,
        summary_df=s_fresh,
        kpis=p_fresh["kpis"],
        anomalies_df=a_fresh,
        ratios_df=p_fresh["rasyolar"],
        yillik_ozet_df=p_fresh["yillik_ozet"],
        lang=active_lang,
    )
    st.session_state["chat_log"].append({
        "role": "assistant",
        "content": dyn_text,
        "table": dyn_tbl,
        "table_title": dyn_title,
    })
    st.rerun()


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
    b_col1, b_col2 = st.columns(2)
    if b_col1.button(t["save_btn"], use_container_width=True):
        _run_ingestion_and_briefing(up_files, db_path, lang_choice)
    if b_col2.button(t["run_btn"], type="primary", use_container_width=True):
        _run_ingestion_and_briefing(up_files, db_path, lang_choice)

    summary_df = get_monthly_summary(db_path)
    years = [t["all_opt"]] + (sorted(summary_df["Year"].dropna().unique().tolist()) if not summary_df.empty else [])
    sel_year_raw = st.selectbox(t["year_lbl"], years, index=0, key=f"yr_{rv}")
    sel_year = "ALL" if sel_year_raw == t["all_opt"] else sel_year_raw

    filtered_periods = (
        summary_df[summary_df["Year"] == sel_year]["Period"].tolist()
        if (not summary_df.empty and sel_year != "ALL")
        else (summary_df["Period"].tolist() if not summary_df.empty else [])
    )
    periods = [t["all_opt"]] + sorted(set(filtered_periods))
    sel_period_raw = st.selectbox(t["period_lbl"], periods, index=0, key=f"per_{rv}")
    sel_period = "ALL" if sel_period_raw == t["all_opt"] else sel_period_raw

    st.divider()
    min_line_amt = st.slider(
        t["min_amt_lbl"],
        min_value=0.0,
        max_value=1000000.0,
        value=0.0,
        step=1000.0,
        key=f"sld_min_{rv}",
    )
    tax_pct = st.slider(
        t["tax_rate_lbl"],
        min_value=0,
        max_value=50,
        value=25,
        step=1,
        key=f"sld_tax_{rv}",
    )

    secret_key = ""
    try:
        secret_key = str(st.secrets.get("GEMINI_API_KEY", ""))
    except Exception:
        secret_key = ""
    api_key = (st.text_input(t["api_lbl"], type="password", key=f"api_{rv}") or secret_key).strip()

    if not summary_df.empty:
        with st.expander("Yüklü Dönemler (Ondalıklı)" if lang_choice == "TR" else "Loaded Periods"):
            st.dataframe(format_df_decimals(summary_df), use_container_width=True, hide_index=True)

st.markdown(f'<div class="jtf-hero"><h2>{t["title"]}</h2><p>{t["subtitle"]}</p></div>', unsafe_allow_html=True)

# Üstte de hızlı ÇALIŞTIR & ANALİZ ET aksiyon çubuğu
act_left, act_right = st.columns([3, 1])
with act_left:
    comp_card = get_company_card(db_path)
    if comp_card["total_lines"] > 0:
        st.markdown(
            f"""
            <div class="jtf-company-card">
                <strong>{'FİRMA BİLGİ KARTI' if lang_choice == 'TR' else 'COMPANY INFO CARD'}:</strong>
                {comp_card['company_name']}  | 
                <strong>{'VKN/No' if lang_choice == 'TR' else 'ID'}:</strong> {comp_card['company_id']}  | 
                <strong>{'Dönemler' if lang_choice == 'TR' else 'Periods'}:</strong> {', '.join(comp_card['periods']) or '-'} ({len(comp_card['periods'])}/24 ay)  | 
                <strong>{'Satır' if lang_choice == 'TR' else 'Lines'}:</strong> {comp_card['total_lines']:,}
            </div>
            """,
            unsafe_allow_html=True,
        )
with act_right:
    if st.button(t["run_btn"], type="primary", use_container_width=True, key=f"top_run_{rv}"):
        _run_ingestion_and_briefing(up_files, db_path, lang_choice)

journal_df = load_journal(db_path, year_filter=sel_year, period_filter=sel_period)
if not journal_df.empty and min_line_amt > 0:
    journal_df = journal_df[(journal_df["Debit"] >= min_line_amt) | (journal_df["Credit"] >= min_line_amt)]

pack = build_statements_and_ratios(journal_df, lang=lang_choice, tax_rate=tax_pct / 100.0)
mizan_df = pack["mizan"]
alt_mizan_df = pack["alt_mizan"]
bilanco_df = pack["bilanco"]
aktif_df = pack["aktif_tablo"]
pasif_df = pack["pasif_tablo"]
gelir_df = pack["gelir"]
yillik_ozet_df = pack["yillik_ozet"]
donem_ozeti_df = pack["donem_ozeti"]
ratios_df = pack["rasyolar"]
kpis = pack["kpis"]
anomalies_df = detect_ledger_anomalies(journal_df, mizan_df, lang=lang_choice)
yr_main_df, yr_sub_df, mo_comp_df = compare_years_and_months(db_path)
benford_df = analyze_benford(journal_df, lang=lang_choice)

k1, k2, k3, k4, k5 = st.columns(5)
k1.metric(t["kpi_assets"], f"{fmt_num(kpis['assets'])} TL")
k2.metric(t["kpi_liab_eq"], f"{fmt_num(kpis['liabilities_equity'])} TL")
k3.metric(t["kpi_sales"], f"{fmt_num(kpis['net_sales'])} TL")
k4.metric(t["kpi_income"], f"{fmt_num(kpis['net_income'])} TL")
k5.metric(t["kpi_tax"], f"{fmt_num(kpis['est_tax'])} TL")

tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs([
    t["tab_chat"],
    t["tab_stmts"],
    t["tab_search"],
    t["tab_yoy"],
    t["tab_audit"],
    t["tab_excel"],
])

triggered_q: str | None = None

with tab1:
    b_q1, b_q2, b_q3, b_q4, b_q5 = st.columns(5)
    if b_q1.button("120 Alıcılar" if lang_choice == "TR" else "120 Receivables", use_container_width=True):
        triggered_q = "120 alıcılar" if lang_choice == "TR" else "120 receivables"
    if b_q2.button("Mali Tablolar" if lang_choice == "TR" else "Financials", use_container_width=True):
        triggered_q = "mali tablolar aktif pasif gelir" if lang_choice == "TR" else "financial statements assets liabilities income"
    if b_q3.button("Yıl / Dönem Özeti" if lang_choice == "TR" else "Year / Period Summary", use_container_width=True):
        triggered_q = "yıl ve dönem özeti" if lang_choice == "TR" else "year and period summary"
    if b_q4.button("Alacak Devir Hızı" if lang_choice == "TR" else "AR Turnover", use_container_width=True):
        triggered_q = "alacak devir hızı ve cari oran" if lang_choice == "TR" else "receivables turnover and current ratio"
    if b_q5.button("Benford Analizi" if lang_choice == "TR" else "Benford Check", use_container_width=True):
        triggered_q = "benford analizi" if lang_choice == "TR" else "benford analysis"

    for m in st.session_state["chat_log"]:
        with st.chat_message(m["role"]):
            st.markdown(m["content"])
            tbl = m.get("table")
            if isinstance(tbl, pd.DataFrame) and not tbl.empty:
                if m.get("table_title"):
                    st.caption(m["table_title"])
                st.dataframe(tbl, use_container_width=True, hide_index=True)

with tab2:
    st.subheader("Aktif / Varlık ve Pasif / Kaynak Tabloları (Ondalıklı)" if lang_choice == "TR" else "Active / Assets & Passive / Liabilities & Equity")
    c_act, c_pas = st.columns(2)
    with c_act:
        st.markdown("**AKTİF / VARLIK (1xx + 2xx)**" if lang_choice == "TR" else "**ACTIVE / ASSETS (1xx + 2xx)**")
        st.dataframe(format_df_decimals(aktif_df), use_container_width=True, hide_index=True)
    with c_pas:
        st.markdown("**PASİF / KAYNAK (3xx + 4xx + 5xx + Net Kâr)**" if lang_choice == "TR" else "**PASSIVE / LIABILITIES & EQUITY**")
        st.dataframe(format_df_decimals(pasif_df), use_container_width=True, hide_index=True)

    st.subheader("Mali Tablolar: Bilanço & Gelir Tablosu" if lang_choice == "TR" else "Financial Statements: Balance Sheet & Income Statement")
    c_b, c_g = st.columns(2)
    with c_b:
        st.markdown("**Bilanço**" if lang_choice == "TR" else "**Balance Sheet**")
        st.dataframe(format_df_decimals(bilanco_df), use_container_width=True, hide_index=True)
    with c_g:
        st.markdown("**Gelir Tablosu (Net Satış, Net Kâr & Vergi)**" if lang_choice == "TR" else "**Income Statement**")
        st.dataframe(format_df_decimals(gelir_df), use_container_width=True, hide_index=True)

    st.markdown("**Rasyolar & Alacak Devir Hızı**" if lang_choice == "TR" else "**Ratios & Receivables Turnover**")
    st.dataframe(ratios_df, use_container_width=True, hide_index=True)

    st.markdown("**Ana Mizan (100-799)**" if lang_choice == "TR" else "**Main Trial Balance**")
    st.dataframe(format_df_decimals(mizan_df), use_container_width=True, hide_index=True)

with tab3:
    col_acc, col_yev = st.columns(2)
    with col_acc:
        acc_query_input = st.text_input(
            "Hesap Kodu veya Adı (120, 120.01, Alıcılar, 600, 770)" if lang_choice == "TR" else "Account Code or Name",
            key=f"inp_acc_{rv}",
        )
        btn_acc = st.button("Hesabı Getir" if lang_choice == "TR" else "Fetch Account", type="primary", key=f"btn_acc_{rv}", use_container_width=True)
    with col_yev:
        yev_no_input = st.text_input(
            "Yevmiye Madde No (Örn: 125 veya 125, 126)" if lang_choice == "TR" else "Journal Entry No",
            key=f"inp_yev_{rv}",
        )
        btn_yev = st.button("Yevmiye Fişini Getir" if lang_choice == "TR" else "Fetch Journal Entry", type="primary", key=f"btn_yev_{rv}", use_container_width=True)

    if btn_acc or acc_query_input.strip():
        ozet_acc, detay_acc = query_account_or_text(db_path, acc_query_input, year_filter=sel_year, period_filter=sel_period)
        if not ozet_acc.empty:
            st.dataframe(format_df_decimals(ozet_acc), use_container_width=True, hide_index=True)
            st.dataframe(format_df_decimals(detay_acc), use_container_width=True, hide_index=True)

    if btn_yev or yev_no_input.strip():
        yev_df = query_by_entry_no(db_path, yev_no_input, year_filter=sel_year, period_filter=sel_period)
        if not yev_df.empty:
            st.dataframe(format_df_decimals(yev_df), use_container_width=True, hide_index=True)

with tab4:
    st.markdown(generate_year_comparison_commentary(yillik_ozet_df, lang=lang_choice))
    st.dataframe(format_df_decimals(yillik_ozet_df), use_container_width=True, hide_index=True)
    st.dataframe(format_df_decimals(yr_main_df), use_container_width=True, hide_index=True)
    st.dataframe(format_df_decimals(yr_sub_df), use_container_width=True, hide_index=True)
    st.dataframe(format_df_decimals(donem_ozeti_df), use_container_width=True, hide_index=True)
    st.dataframe(format_df_decimals(alt_mizan_df), use_container_width=True, hide_index=True)

with tab5:
    st.dataframe(anomalies_df, use_container_width=True, hide_index=True)
    st.dataframe(format_df_decimals(benford_df), use_container_width=True, hide_index=True)

with tab6:
    xlsx_data = export_excel_bytes(
        summary_df=summary_df,
        yillik_ozet_df=yillik_ozet_df,
        donem_ozeti_df=donem_ozeti_df,
        mizan_df=mizan_df,
        alt_mizan_df=alt_mizan_df,
        bilanco_df=bilanco_df,
        gelir_df=gelir_df,
        ratios_df=ratios_df,
        anomalies_df=anomalies_df,
        yr_main_df=yr_main_df,
        yr_sub_df=yr_sub_df,
        mo_comp_df=mo_comp_df,
    )
    st.download_button(
        label="Excel Raporunu İndir (.xlsx)" if lang_choice == "TR" else "Download Excel (.xlsx)",
        data=xlsx_data,
        file_name="JustThinkFinance_Mali_Tablolar_CFO.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

typed_q = st.chat_input(
    "Örn: 'mali tablolar', '120.01', 'yıl özeti', 'alacak devir hızı'..."
    if lang_choice == "TR"
    else "E.g. 'financial statements', '120.01', 'year summary', 'ar turnover'..."
)
active_q = typed_q or triggered_q

if active_q:
    st.session_state["chat_log"].append({"role": "user", "content": active_q, "table": None, "table_title": ""})
    acc_sum, _ = query_account_or_text(db_path, active_q, year_filter=sel_year, period_filter=sel_period)
    resp = build_cfo_response(
        question=active_q,
        lang=lang_choice,
        api_key=api_key,
        acc_summary=acc_sum,
        anomalies_df=anomalies_df,
        ratios_df=ratios_df,
        yr_main_df=yr_main_df,
        yr_sub_df=yr_sub_df,
        mo_comp_df=mo_comp_df,
        yillik_ozet_df=yillik_ozet_df,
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
    st.rerun()
