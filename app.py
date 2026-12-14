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
    format_df_decimals,
    generate_year_comparison_commentary,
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
        "title": "JustThinkFinance | Çok Yıllı & Alt Kırılımlı e-Defter Denetim ve CFO Botu",
        "subtitle": "Varlık • Kaynak • Net Satış • Net Kâr • Vergi • Yevmiye No Arama • Hesap Kodu/İsmi Sorgu • Yıllar Arası Karşılaştırmalı Analiz",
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
        "tab_search": "1. Hesap & Yevmiye No Arama",
        "tab_yoy": "2. Yıllar & Kırılımlar Analizi",
        "tab_chat": "3. CFO & Denetim Chatbot",
        "tab_audit": "4. Anormallik & Benford",
        "tab_excel": "5. Excel İndir",
        "welcome": "Merhaba! Yüklediğin yılları otomatik karşılaştırdım; üstte **Varlık, Kaynak, Net Satış, Net Kâr ve Vergi** özetini görebilir, **1. Sekmeden** butonla istediğin hesap kodunu (`120`, `120.01`) / ismini (`Alıcılar`) veya **Yevmiye Kayıt No**'sunu sorgulayabilirsin.",
    },
    "EN": {
        "title": "JustThinkFinance | Multi-Year & Sub-Account e-Defter Audit & CFO Bot",
        "subtitle": "Assets • Liab. & Equity • Net Sales • Net Income • Tax • Journal Entry Lookup • Account Code/Name Search • YoY Analysis",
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
        "tab_search": "1. Account & Journal No Search",
        "tab_yoy": "2. YoY & Sub-Account Analysis",
        "tab_chat": "3. CFO & Audit Chatbot",
        "tab_audit": "4. Anomalies & Benford",
        "tab_excel": "5. Export Excel",
        "welcome": "Welcome! Uploaded years are automatically compared; check **Assets, Liabilities & Equity, Net Sales, Net Income, and Tax** above, or use **Tab 1** to search by **Account Code/Name** or **Journal Entry No**.",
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

    filtered_periods = (
        summary_df[summary_df["Year"] == sel_year]["Period"].tolist()
        if (not summary_df.empty and sel_year != "ALL")
        else (summary_df["Period"].tolist() if not summary_df.empty else [])
    )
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
        with st.expander("Yüklü Dönemler (Ondalıklı)" if lang_choice == "TR" else "Loaded Periods"):
            st.dataframe(format_df_decimals(summary_df), use_container_width=True, hide_index=True)

st.markdown(f'<div class="jtf-hero"><h2>{t["title"]}</h2><p>{t["subtitle"]}</p></div>', unsafe_allow_html=True)

journal_df = load_journal(db_path, year_filter=sel_year, period_filter=sel_period)
pack = build_statements_and_ratios(journal_df, lang=lang_choice, tax_rate=0.25)
mizan_df = pack["mizan"]
alt_mizan_df = pack["alt_mizan"]
bilanco_df = pack["bilanco"]
gelir_df = pack["gelir"]
yillik_ozet_df = pack["yillik_ozet"]
donem_ozeti_df = pack["donem_ozeti"]
ratios_df = pack["rasyolar"]
kpis = pack["kpis"]
anomalies_df = detect_ledger_anomalies(journal_df, mizan_df, lang=lang_choice)
yr_main_df, yr_sub_df, mo_comp_df = compare_years_and_months(db_path)
benford_df = analyze_benford(journal_df, lang=lang_choice)

# Üst KPI Şeridi: Varlık -> Kaynak -> Net Satış -> Net Kâr -> Vergi
k1, k2, k3, k4, k5 = st.columns(5)
k1.metric(t["kpi_assets"], f"{fmt_num(kpis['assets'])} TL")
k2.metric(t["kpi_liab_eq"], f"{fmt_num(kpis['liabilities_equity'])} TL")
k3.metric(t["kpi_sales"], f"{fmt_num(kpis['net_sales'])} TL")
k4.metric(t["kpi_income"], f"{fmt_num(kpis['net_income'])} TL")
k5.metric(t["kpi_tax"], f"{fmt_num(kpis['est_tax'])} TL")

tab1, tab2, tab3, tab4, tab5 = st.tabs([t["tab_search"], t["tab_yoy"], t["tab_chat"], t["tab_audit"], t["tab_excel"]])

# 1. HESAP KODU/İSMİ & YEVMİYE KAYIT NO ARAMA EKRANI (BUTONLU)
with tab1:
    col_acc, col_yev = st.columns(2)

    with col_acc:
        st.subheader("Hesap Kodu / Alt Kırılım / İsim Sorgulama" if lang_choice == "TR" else "Account Code / Sub-Account / Name Search")
        acc_query_input = st.text_input(
            "Hesap Kodu veya Adı Yazın (Örn: 120, 120.01, Alıcılar, 600, 770)" if lang_choice == "TR" else "Enter Account Code or Name (e.g. 120, 120.01, Receivables)",
            key=f"inp_acc_{rv}",
        )
        btn_acc = st.button(
            "Hesabı Getir" if lang_choice == "TR" else "Fetch Account",
            type="primary",
            key=f"btn_acc_{rv}",
            use_container_width=True,
        )

    with col_yev:
        st.subheader("Yevmiye Kayıt No Arama Ekranı" if lang_choice == "TR" else "Journal Entry No Search")
        yev_no_input = st.text_input(
            "Yevmiye Madde No Girin (Örn: 125 veya 125, 126)" if lang_choice == "TR" else "Enter Journal Entry No (e.g. 125 or 125, 126)",
            key=f"inp_yev_{rv}",
        )
        btn_yev = st.button(
            "Yevmiye Fişini Getir" if lang_choice == "TR" else "Fetch Journal Entry",
            type="primary",
            key=f"btn_yev_{rv}",
            use_container_width=True,
        )

    if btn_acc or acc_query_input.strip():
        ozet_acc, detay_acc = query_account_or_text(db_path, acc_query_input, year_filter=sel_year, period_filter=sel_period)
        if ozet_acc.empty:
            st.warning("Eşleşen hesap kodu veya adı bulunamadı." if lang_choice == "TR" else "No matching account found.")
        else:
            st.markdown("**Hesap & Alt Kırılım Toplamları (Ondalıklı)**" if lang_choice == "TR" else "**Account & Sub-Account Totals**")
            m_a1, m_a2, m_a3 = st.columns(3)
            m_a1.metric("Toplam Borç", f"{fmt_num(ozet_acc['TotalDebit'].sum())} TL")
            m_a2.metric("Toplam Alacak", f"{fmt_num(ozet_acc['TotalCredit'].sum())} TL")
            m_a3.metric("Net Bakiye", f"{fmt_num(ozet_acc['NetBalance'].sum())} TL")

            st.dataframe(format_df_decimals(ozet_acc), use_container_width=True, hide_index=True)
            with st.expander("Alt Kırılım Yevmiye Hareketleri (İlk 500 Satır)" if lang_choice == "TR" else "Sub-Account Journal Lines (Top 500)", expanded=True):
                st.dataframe(format_df_decimals(detay_acc), use_container_width=True, hide_index=True)

    st.divider()

    if btn_yev or yev_no_input.strip():
        yev_df = query_by_entry_no(db_path, yev_no_input, year_filter=sel_year, period_filter=sel_period)
        if yev_df.empty:
            st.warning("Bu yevmiye kayıt numarasına ait fiş bulunamadı." if lang_choice == "TR" else "No journal entry found for this number.")
        else:
            b_top = float(yev_df["Debit"].sum())
            a_top = float(yev_df["Credit"].sum())
            fark_top = round(b_top - a_top, 2)
            st.markdown(f"**Yevmiye Fişi Detayı (No: {yev_no_input})**" if lang_choice == "TR" else f"**Journal Entry Details (No: {yev_no_input})**")
            yc1, yc2, yc3, yc4 = st.columns(4)
            yc1.metric("Satır Sayısı", f"{len(yev_df):,}")
            yc2.metric("Fiş Borç Toplamı", f"{fmt_num(b_top)} TL")
            yc3.metric("Fiş Alacak Toplamı", f"{fmt_num(a_top)} TL")
            yc4.metric("Fiş Farkı", f"{fmt_num(fark_top)} TL", delta="Dengeli" if abs(fark_top) < 0.01 else "Dengesiz")
            st.dataframe(format_df_decimals(yev_df), use_container_width=True, hide_index=True)

# 2. YILLAR & ALT KIRILIMLAR KARŞILAŞTIRMALI ANALİZİ
with tab2:
    st.markdown(generate_year_comparison_commentary(yillik_ozet_df, lang=lang_choice))
    st.dataframe(format_df_decimals(yillik_ozet_df), use_container_width=True, hide_index=True)

    st.markdown("**Yıllar Arası Ana Hesap Karşılaştırması (Ondalıklı)**" if lang_choice == "TR" else "**Year-over-Year Main Accounts**")
    st.dataframe(format_df_decimals(yr_main_df), use_container_width=True, hide_index=True)

    st.markdown("**Yıllar Arası Alt Kırılım Karşılaştırması (Ondalıklı)**" if lang_choice == "TR" else "**Year-over-Year Sub-Accounts**")
    st.dataframe(format_df_decimals(yr_sub_df), use_container_width=True, hide_index=True)

    st.markdown("**Yıl ve Ay (YYYY-MM) Bazlı Ayrıştırılmış Özet**" if lang_choice == "TR" else "**Separated Year & Month Summary**")
    st.dataframe(format_df_decimals(donem_ozeti_df), use_container_width=True, hide_index=True)

    c_l, c_r = st.columns(2)
    with c_l:
        st.markdown("**Bilanço (Varlık & Kaynak)**" if lang_choice == "TR" else "**Balance Sheet**")
        st.dataframe(format_df_decimals(bilanco_df), use_container_width=True, hide_index=True)
    with c_r:
        st.markdown("**Gelir Tablosu (Net Satış, Net Kâr & Vergi)**" if lang_choice == "TR" else "**Income Statement**")
        st.dataframe(format_df_decimals(gelir_df), use_container_width=True, hide_index=True)

    st.markdown("**Rasyolar & Alacak Devir Hızı**" if lang_choice == "TR" else "**Ratios & Receivables Turnover**")
    st.dataframe(ratios_df, use_container_width=True, hide_index=True)

    st.markdown("**Alt Kırılımlı Kümülatif Mizan (Ondalıklı)**" if lang_choice == "TR" else "**Sub-Account Cumulative Trial Balance**")
    st.dataframe(format_df_decimals(alt_mizan_df), use_container_width=True, hide_index=True)

# 3. CFO & DENETİM CHATBOT
with tab3:
    for m in st.session_state["chat_log"]:
        with st.chat_message(m["role"]):
            st.markdown(m["content"])
            if m.get("table") is not None and not m["table"].empty:
                if m.get("table_title"):
                    st.caption(m["table_title"])
                st.dataframe(m["table"], use_container_width=True, hide_index=True)

    user_q = st.chat_input(
        "Örn: '120.01', 'alıcılar', 'yılları karşılaştır', 'anormallikler', 'alacak devir hızı'..."
        if lang_choice == "TR"
        else "E.g. '120.01', 'receivables', 'compare years', 'anomalies', 'receivables turnover'..."
    )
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
        with st.chat_message("assistant"):
            st.markdown(resp["text"])
            if resp["table"] is not None and not resp["table"].empty:
                if resp["table_title"]:
                    st.caption(resp["table_title"])
                st.dataframe(resp["table"], use_container_width=True, hide_index=True)

# 4. ANORMALLİK & BENFORD
with tab4:
    st.markdown("**Defter Anormallikleri**" if lang_choice == "TR" else "**Ledger Anomalies**")
    st.dataframe(anomalies_df, use_container_width=True, hide_index=True)
    st.markdown("**Benford Analizi (Ondalıklı)**" if lang_choice == "TR" else "**Benford Analysis**")
    st.dataframe(format_df_decimals(benford_df), use_container_width=True, hide_index=True)

# 5. EXCEL İNDİR
with tab5:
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
        label="Tüm Analiz ve Kırılımları Excel Olarak İndir (.xlsx)" if lang_choice == "TR" else "Download Full Analysis (.xlsx)",
        data=xlsx_data,
        file_name="JustThinkFinance_Yillik_Kirilimli_CFO_Analiz.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
