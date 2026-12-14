from __future__ import annotations

import streamlit as st

from engines import (
    analyze_benford,
    build_cfo_response,
    build_statements_and_ratios,
    clear_db,
    compare_years,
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
        "title": "JustThinkFinance | 24 Aylık e-Defter, Anormallik & CFO Sohbet Botu",
        "subtitle": "24 Aya Kadar XML/ZIP • Hesap Sorgu (120, Alıcılar) • Önceki vs. Cari Yıl • Anormallik & Benford • Likidite & Alacak Devir Hızı",
        "lang_label": "Dil / Language",
        "clear_chat": "Sohbeti Temizle",
        "reset_all": "Tümünü Temizle (DB + Form)",
        "db_file": "SQLite Veritabanı Yolu",
        "upload_lbl": "e-Defter Yükle (24 Aya Kadar XML / ZIP)",
        "save_btn": "DB'ye Kaydet",
        "year_lbl": "Dönem / Yıl Filtresi",
        "all_opt": "Tümü",
        "api_lbl": "Gemini API Key (Opsiyonel)",
        "kpi_net_sales": "Net Satışlar",
        "kpi_net_inc": "Vergi Öncesi Kâr",
        "kpi_curr": "Cari Oran",
        "kpi_ar_turn": "Alacak Devir Hızı",
        "chat_placeholder": "Örn: '120', 'alıcılar', 'anormallikler', 'alacak devir hızı ve cari oran', 'önceki yıl ile karşılaştır'...",
        "welcome": "Merhaba! Sol menüden **24 aya kadar** e-Defter XML/ZIP dosyalarını yükleyebilirsin. Hesap kodu (`120`), `alıcılar`, `anormallikler`, `alacak devir hızı` veya `önceki yıl` yazarak anında analiz alabilirsin.",
        "chip_120": "120 Alıcılar",
        "chip_anom": "Anormallikler",
        "chip_ratios": "Rasyolar & Alacak Devir Hızı",
        "chip_yoy": "Önceki vs Cari Yıl",
        "chip_benford": "Benford Analizi",
        "tab_chat": "CFO & Denetim Chatbot",
        "tab_stmts": "Mali Tablolar & Rasyolar",
        "tab_audit": "Anormallik & Benford",
        "tab_excel": "Excel Rapor İndir",
    },
    "EN": {
        "title": "JustThinkFinance | 24-Month e-Defter, Anomaly & CFO Bot",
        "subtitle": "Up to 24 Months XML/ZIP • Account Lookup (120, Receivables) • YoY Comparison • Anomalies & Benford • Liquidity & AR Turnover",
        "lang_label": "Language / Dil",
        "clear_chat": "Clear Chat",
        "reset_all": "Reset All (DB + Form)",
        "db_file": "SQLite Database Path",
        "upload_lbl": "Upload e-Defter (Up to 24 Months XML / ZIP)",
        "save_btn": "Save to DB",
        "year_lbl": "Year Filter",
        "all_opt": "ALL",
        "api_lbl": "Gemini API Key (Optional)",
        "kpi_net_sales": "Net Sales",
        "kpi_net_inc": "Pre-Tax Income",
        "kpi_curr": "Current Ratio",
        "kpi_ar_turn": "AR Turnover",
        "chat_placeholder": "E.g. '120', 'receivables', 'anomalies', 'receivables turnover and current ratio', 'compare previous year'...",
        "welcome": "Welcome! Upload **up to 24 months** of e-Defter XML/ZIP files from the sidebar. Ask for account codes (`120`), `receivables`, `anomalies`, `receivables turnover`, or `year comparison`.",
        "chip_120": "120 Receivables",
        "chip_anom": "Anomalies",
        "chip_ratios": "Ratios & AR Turnover",
        "chip_yoy": "Prev vs Current Year",
        "chip_benford": "Benford Check",
        "tab_chat": "CFO & Audit Chatbot",
        "tab_stmts": "Financials & Ratios",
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
    c_clr1, c_clr2 = st.columns(2)
    if c_clr1.button(t["clear_chat"], use_container_width=True):
        st.session_state["chat_log"] = [{"role": "assistant", "content": t["welcome"], "table": None, "table_title": ""}]
        st.rerun()

    db_path = st.text_input(t["db_file"], value="data/edefter_24ay.db", key=f"db_{rv}")

    if c_clr2.button(t["reset_all"], type="secondary", use_container_width=True):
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

    secret_key = ""
    try:
        secret_key = str(st.secrets.get("GEMINI_API_KEY", ""))
    except Exception:
        secret_key = ""
    api_key = (st.text_input(t["api_lbl"], type="password", key=f"api_{rv}") or secret_key).strip()

    if not summary_df.empty:
        with st.expander("Periods (24M)" if lang_choice == "EN" else "Dönemler (24 Ay)"):
            st.dataframe(summary_df, use_container_width=True, hide_index=True)

st.markdown(f'<div class="jtf-hero"><h2>{t["title"]}</h2><p>{t["subtitle"]}</p></div>', unsafe_allow_html=True)

journal_df = load_journal(db_path, year_filter=sel_year)
pack = build_statements_and_ratios(journal_df, lang=lang_choice)
mizan_df = pack["mizan"]
bilanco_df = pack["bilanco"]
gelir_df = pack["gelir"]
ratios_df = pack["rasyolar"]
kpis = pack["kpis"]
anomalies_df = detect_ledger_anomalies(journal_df, mizan_df, lang=lang_choice)
comp_df = compare_years(db_path)
benford_df = analyze_benford(journal_df, lang=lang_choice)

m1, m2, m3, m4 = st.columns(4)
m1.metric(t["kpi_net_sales"], f"{fmt_num(kpis['net_sales'])} TL")
m2.metric(t["kpi_net_inc"], f"{fmt_num(kpis['net_income'])} TL")
m3.metric(t["kpi_curr"], f"{kpis['current_ratio']:.2f}")
m4.metric(t["kpi_ar_turn"], f"{kpis['receivables_turnover']:.2f}x", delta=f"{kpis['dso_days']:.1f}d")

tab1, tab2, tab3, tab4 = st.tabs([t["tab_chat"], t["tab_stmts"], t["tab_audit"], t["tab_excel"]])

triggered_prompt: str | None = None

with tab1:
    ch1, ch2, ch3, ch4, ch5 = st.columns(5)
    if ch1.button(t["chip_120"], use_container_width=True):
        triggered_prompt = "120 alıcılar" if lang_choice == "TR" else "120 receivables"
    if ch2.button(t["chip_anom"], use_container_width=True):
        triggered_prompt = "anormallikler ve denetim bulguları" if lang_choice == "TR" else "ledger anomalies and audit findings"
    if ch3.button(t["chip_ratios"], use_container_width=True):
        triggered_prompt = "alacak devir hızı ve cari oran rasyoları" if lang_choice == "TR" else "receivables turnover and current ratio"
    if ch4.button(t["chip_yoy"], use_container_width=True):
        triggered_prompt = "önceki yıl ile cari yıl karşılaştırma" if lang_choice == "TR" else "compare previous year vs current year"
    if ch5.button(t["chip_benford"], use_container_width=True):
        triggered_prompt = "benford yasası ilk rakam analizi" if lang_choice == "TR" else "benford law first digit analysis"

    for m in st.session_state["chat_log"]:
        with st.chat_message(m["role"]):
            st.markdown(m["content"])
            if m.get("table") is not None and not m["table"].empty:
                if m.get("table_title"):
                    st.caption(m["table_title"])
                st.dataframe(m["table"], use_container_width=True, hide_index=True)

    user_input = st.chat_input(t["chat_placeholder"])
    active_q = user_input or triggered_prompt

    if active_q:
        st.session_state["chat_log"].append({"role": "user", "content": active_q, "table": None, "table_title": ""})
        with st.chat_message("user"):
            st.markdown(active_q)

        acc_sum, _ = query_account_or_text(db_path, active_q, year_filter=sel_year)
        resp = build_cfo_response(
            question=active_q,
            lang=lang_choice,
            api_key=api_key,
            acc_summary=acc_sum,
            anomalies_df=anomalies_df,
            ratios_df=ratios_df,
            comp_df=comp_df,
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
    if bilanco_df.empty:
        st.info("Upload XML/ZIP files to generate statements." if lang_choice == "EN" else "Mali tablolar için XML/ZIP yükleyin.")
    else:
        c_left, c_right = st.columns(2)
        with c_left:
            st.markdown("**Bilanço**" if lang_choice == "TR" else "**Balance Sheet**")
            st.dataframe(bilanco_df, use_container_width=True, hide_index=True)
        with c_right:
            st.markdown("**Gelir Tablosu**" if lang_choice == "TR" else "**Income Statement**")
            st.dataframe(gelir_df, use_container_width=True, hide_index=True)
        st.markdown("**Rasyolar**" if lang_choice == "TR" else "**Ratios**")
        st.dataframe(ratios_df, use_container_width=True, hide_index=True)
        st.markdown("**Mizan**" if lang_choice == "TR" else "**Trial Balance**")
        st.dataframe(mizan_df, use_container_width=True, hide_index=True)

with tab3:
    st.markdown("**Anormallikler**" if lang_choice == "TR" else "**Anomalies**")
    st.dataframe(anomalies_df, use_container_width=True, hide_index=True)
    st.markdown("**Benford Analizi**" if lang_choice == "TR" else "**Benford Analysis**")
    st.dataframe(benford_df, use_container_width=True, hide_index=True)

with tab4:
    xlsx_data = export_excel_bytes(
        summary_df=summary_df,
        mizan_df=mizan_df,
        bilanco_df=bilanco_df,
        gelir_df=gelir_df,
        ratios_df=ratios_df,
        anomalies_df=anomalies_df,
        comp_df=comp_df,
    )
    st.download_button(
        label="Excel Raporunu İndir (.xlsx)" if lang_choice == "TR" else "Download Excel Report (.xlsx)",
        data=xlsx_data,
        file_name="JustThinkFinance_24M_Audit_CFO.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
