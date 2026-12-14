from __future__ import annotations

import io
import math
import re
from typing import Any

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

BENFORD_EXP = {d: math.log10(1.0 + 1.0 / d) * 100.0 for d in range(1, 10)}


def fmt_num(val: Any) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return "0,00"
    try:
        s = f"{float(val):,.2f}"
        return s.replace(",", "X").replace(".", ",").replace("X", ".")
    except (ValueError, TypeError):
        return str(val)


def format_df_decimals(
    df: pd.DataFrame,
    skip_cols: tuple[str, ...] = (
        "Year", "Period", "Date", "EntryNo", "MainCode", "AccountCode",
        "MainAccount", "SubAccount", "TxCount", "Files", "Entries", "Lines",
        "Rakam", "Digit", "Adet", "Count",
    ),
) -> pd.DataFrame:
    if df is None or not isinstance(df, pd.DataFrame) or df.empty:
        return pd.DataFrame()
    out = df.copy()
    for col in out.columns:
        if col in skip_cols:
            continue
        if pd.api.types.is_numeric_dtype(out[col]):
            out[col] = out[col].map(fmt_num)
    return out


def _clean_code3(code: Any) -> str:
    digits = re.sub(r"\D", "", str(code or ""))
    return digits[:3] if len(digits) >= 3 else ""


def _empty_pack() -> dict[str, Any]:
    empty = pd.DataFrame()
    return {
        "mizan": empty,
        "alt_mizan": empty,
        "bilanco": empty,
        "aktif_tablo": empty,
        "pasif_tablo": empty,
        "gelir": empty,
        "yillik_ozet": empty,
        "donem_ozeti": empty,
        "rasyolar": empty,
        "kpis": {
            "assets": 0.0,
            "liabilities_equity": 0.0,
            "net_sales": 0.0,
            "net_income": 0.0,
            "est_tax": 0.0,
            "current_ratio": 0.0,
            "receivables_turnover": 0.0,
            "dso_days": 0.0,
        },
    }


def build_statements_and_ratios(df_j: pd.DataFrame, lang: str = "TR", tax_rate: float = 0.25) -> dict[str, Any]:
    if df_j is None or not isinstance(df_j, pd.DataFrame) or df_j.empty:
        return _empty_pack()

    work = df_j.copy()
    for req_col, default_val in [
        ("AccountCode", ""),
        ("AccountName", ""),
        ("MainCode", ""),
        ("MainName", ""),
        ("Debit", 0.0),
        ("Credit", 0.0),
        ("Year", "Unknown"),
        ("Period", "Unknown"),
    ]:
        if req_col not in work.columns:
            work[req_col] = default_val

    work["Debit"] = pd.to_numeric(work["Debit"], errors="coerce").fillna(0.0)
    work["Credit"] = pd.to_numeric(work["Credit"], errors="coerce").fillna(0.0)

    c_main = work["MainCode"].map(_clean_code3)
    c_acc = work["AccountCode"].map(_clean_code3)
    work["MainAcc"] = c_main.where(c_main.str.len() == 3, c_acc)
    work = work[work["MainAcc"].str.len() == 3]

    if work.empty:
        return _empty_pack()

    work["EffectiveMainName"] = work["MainName"].where(
        work["MainName"].astype(str).str.strip() != "",
        work["AccountName"],
    )

    mizan = (
        work.groupby("MainAcc", as_index=False)
        .agg(
            AccountName=("EffectiveMainName", "first"),
            DebitSum=("Debit", "sum"),
            CreditSum=("Credit", "sum"),
        )
        .sort_values("MainAcc")
    )
    mizan["DebitBal"] = (mizan["DebitSum"] - mizan["CreditSum"]).clip(lower=0.0).round(2)
    mizan["CreditBal"] = (mizan["CreditSum"] - mizan["DebitSum"]).clip(lower=0.0).round(2)

    alt_mizan = (
        work.groupby(["MainAcc", "AccountCode"], as_index=False)
        .agg(
            AccountName=("AccountName", "first"),
            DebitSum=("Debit", "sum"),
            CreditSum=("Credit", "sum"),
        )
        .sort_values(["MainAcc", "AccountCode"])
    )
    alt_mizan["DebitBal"] = (alt_mizan["DebitSum"] - alt_mizan["CreditSum"]).clip(lower=0.0).round(2)
    alt_mizan["CreditBal"] = (alt_mizan["CreditSum"] - alt_mizan["DebitSum"]).clip(lower=0.0).round(2)

    def net_by_prefix(mz: pd.DataFrame, prefixes: tuple[str, ...], side: str = "D") -> float:
        if mz is None or mz.empty:
            return 0.0
        sub = mz[mz["MainAcc"].astype(str).str.startswith(prefixes)]
        if sub.empty:
            return 0.0
        if side == "D":
            return round(float(sub["DebitSum"].sum() - sub["CreditSum"].sum()), 2)
        return round(float(sub["CreditSum"].sum() - sub["DebitSum"].sum()), 2)

    def compute_block(mz: pd.DataFrame) -> dict[str, float]:
        ca = net_by_prefix(mz, ("1",), "D")
        nca = net_by_prefix(mz, ("2",), "D")
        assets = round(ca + nca, 2)

        ar = net_by_prefix(mz, ("12",), "D")
        inv = net_by_prefix(mz, ("15",), "D")

        stl = net_by_prefix(mz, ("3",), "C")
        ltl = net_by_prefix(mz, ("4",), "C")
        eq_prev = net_by_prefix(mz, ("5",), "C")

        gross_sales = net_by_prefix(mz, ("60",), "C")
        sales_disc = net_by_prefix(mz, ("61",), "D")
        net_sales = round(gross_sales - sales_disc, 2)
        cogs = net_by_prefix(mz, ("62",), "D")
        gross_profit = round(net_sales - cogs, 2)
        opex = net_by_prefix(mz, ("63",), "D")
        unalloc_7 = net_by_prefix(mz, ("7",), "D")
        ebit = round(gross_profit - opex, 2)
        other_inc = net_by_prefix(mz, ("64",), "C")
        other_exp = net_by_prefix(mz, ("65",), "D")
        fin_exp = net_by_prefix(mz, ("66",), "D")
        extra_net = round(net_by_prefix(mz, ("67",), "C") - net_by_prefix(mz, ("68",), "D"), 2)
        pre_tax_income = round(ebit + other_inc - other_exp - fin_exp + extra_net, 2)
        est_tax = round(max(0.0, pre_tax_income) * tax_rate, 2)
        net_income = round(pre_tax_income - est_tax, 2)
        liabilities_equity = round(stl + ltl + eq_prev + net_income, 2)

        return {
            "ar": ar,
            "inv": inv,
            "ca": ca,
            "nca": nca,
            "assets": assets,
            "stl": stl,
            "ltl": ltl,
            "eq_prev": eq_prev,
            "liabilities_equity": liabilities_equity,
            "gross_sales": gross_sales,
            "sales_disc": sales_disc,
            "net_sales": net_sales,
            "cogs": cogs,
            "gross_profit": gross_profit,
            "opex": opex,
            "unalloc_7": unalloc_7,
            "pre_tax_income": pre_tax_income,
            "est_tax": est_tax,
            "net_income": net_income,
        }

    b = compute_block(mizan)

    if lang == "EN":
        aktif_tablo = pd.DataFrame([
            {"Item": "I. Current Assets (1xx)", "Amount_TL": b["ca"]},
            {"Item": "II. Non-Current Assets (2xx)", "Amount_TL": b["nca"]},
            {"Item": "TOTAL ASSETS (Varlık)", "Amount_TL": b["assets"]},
        ])
        pasif_tablo = pd.DataFrame([
            {"Item": "III. Short-Term Liabilities (3xx)", "Amount_TL": b["stl"]},
            {"Item": "IV. Long-Term Liabilities (4xx)", "Amount_TL": b["ltl"]},
            {"Item": "V. Equity (5xx + Net Income)", "Amount_TL": round(b["eq_prev"] + b["net_income"], 2)},
            {"Item": "TOTAL LIABILITIES & EQUITY (Kaynak)", "Amount_TL": b["liabilities_equity"]},
        ])
        bilanco = pd.DataFrame([
            {"Group": "I. Current Assets (1xx)", "Amount_TL": b["ca"]},
            {"Group": "II. Non-Current Assets (2xx)", "Amount_TL": b["nca"]},
            {"Group": "TOTAL ASSETS (Varlık)", "Amount_TL": b["assets"]},
            {"Group": "III. Short-Term Liabilities (3xx)", "Amount_TL": b["stl"]},
            {"Group": "IV. Long-Term Liabilities (4xx)", "Amount_TL": b["ltl"]},
            {"Group": "V. Equity (5xx + Net Income)", "Amount_TL": round(b["eq_prev"] + b["net_income"], 2)},
            {"Group": "TOTAL LIABILITIES & EQUITY (Kaynak)", "Amount_TL": b["liabilities_equity"]},
        ])
        gelir = pd.DataFrame([
            {"Line": "Gross Sales (60x)", "Amount_TL": b["gross_sales"]},
            {"Line": "Sales Discounts (-61x)", "Amount_TL": -b["sales_disc"]},
            {"Line": "Net Sales", "Amount_TL": b["net_sales"]},
            {"Line": "Cost of Sales (-62x)", "Amount_TL": -b["cogs"]},
            {"Line": "Gross Profit", "Amount_TL": b["gross_profit"]},
            {"Line": "Operating Expenses (-63x)", "Amount_TL": -b["opex"]},
            {"Line": "Pre-Tax Income", "Amount_TL": b["pre_tax_income"]},
            {"Line": f"Estimated Tax ({int(tax_rate*100)}%)", "Amount_TL": -b["est_tax"]},
            {"Line": "Net Income", "Amount_TL": b["net_income"]},
        ])
    else:
        aktif_tablo = pd.DataFrame([
            {"Kalem": "I. Dönen Varlıklar (1xx)", "Tutar_TL": b["ca"]},
            {"Kalem": "II. Duran Varlıklar (2xx)", "Tutar_TL": b["nca"]},
            {"Kalem": "VARLIK TOPLAMI", "Tutar_TL": b["assets"]},
        ])
        pasif_tablo = pd.DataFrame([
            {"Kalem": "III. Kısa Vadeli Yabancı Kaynaklar (3xx)", "Tutar_TL": b["stl"]},
            {"Kalem": "IV. Uzun Vadeli Yabancı Kaynaklar (4xx)", "Tutar_TL": b["ltl"]},
            {"Kalem": "V. Özkaynaklar (5xx + Net Kâr)", "Tutar_TL": round(b["eq_prev"] + b["net_income"], 2)},
            {"Kalem": "KAYNAK TOPLAMI", "Tutar_TL": b["liabilities_equity"]},
        ])
        bilanco = pd.DataFrame([
            {"Grup": "I. Dönen Varlıklar (1xx)", "Tutar_TL": b["ca"]},
            {"Grup": "II. Duran Varlıklar (2xx)", "Tutar_TL": b["nca"]},
            {"Grup": "VARLIK TOPLAMI", "Tutar_TL": b["assets"]},
            {"Grup": "III. Kısa Vadeli Yabancı Kaynaklar (3xx)", "Tutar_TL": b["stl"]},
            {"Grup": "IV. Uzun Vadeli Yabancı Kaynaklar (4xx)", "Tutar_TL": b["ltl"]},
            {"Grup": "V. Özkaynaklar (5xx + Net Kâr)", "Tutar_TL": round(b["eq_prev"] + b["net_income"], 2)},
            {"Grup": "KAYNAK TOPLAMI", "Tutar_TL": b["liabilities_equity"]},
        ])
        gelir = pd.DataFrame([
            {"Kalem": "Brüt Satışlar (60x)", "Tutar_TL": b["gross_sales"]},
            {"Kalem": "Satış İndirimleri (-61x)", "Tutar_TL": -b["sales_disc"]},
            {"Kalem": "Net Satış", "Tutar_TL": b["net_sales"]},
            {"Kalem": "Satışların Maliyeti (-62x)", "Tutar_TL": -b["cogs"]},
            {"Kalem": "Brüt Satış Kârı / Zararı", "Tutar_TL": b["gross_profit"]},
            {"Kalem": "Faaliyet Giderleri (-63x)", "Tutar_TL": -b["opex"]},
            {"Kalem": "Vergi Öncesi Kâr / Zarar", "Tutar_TL": b["pre_tax_income"]},
            {"Kalem": f"Tahmini Vergi (%{int(tax_rate*100)})", "Tutar_TL": -b["est_tax"]},
            {"Kalem": "Net Kâr / Zarar", "Tutar_TL": b["net_income"]},
        ])

    yr_rows: list[dict[str, Any]] = []
    for yr, grp in work.groupby("Year", sort=True):
        ymz = grp.groupby("MainAcc", as_index=False).agg(DebitSum=("Debit", "sum"), CreditSum=("Credit", "sum"))
        yb = compute_block(ymz)
        yr_rows.append({
            "Year": str(yr),
            "Varlık" if lang == "TR" else "Assets": yb["assets"],
            "Kaynak" if lang == "TR" else "Liab_Equity": yb["liabilities_equity"],
            "Net Satış" if lang == "TR" else "Net_Sales": yb["net_sales"],
            "Net Kâr" if lang == "TR" else "Net_Income": yb["net_income"],
            "Vergi" if lang == "TR" else "Est_Tax": yb["est_tax"],
        })
    yillik_ozet = pd.DataFrame(yr_rows)

    period_rows: list[dict[str, Any]] = []
    for (yr, per), grp in work.groupby(["Year", "Period"], sort=True):
        pm = grp.groupby("MainAcc", as_index=False).agg(DebitSum=("Debit", "sum"), CreditSum=("Credit", "sum"))
        pb = compute_block(pm)
        period_rows.append({
            "Year": str(yr),
            "Period": str(per),
            "Varlık" if lang == "TR" else "Assets": pb["assets"],
            "Kaynak" if lang == "TR" else "Liab_Equity": pb["liabilities_equity"],
            "Net Satış" if lang == "TR" else "Net_Sales": pb["net_sales"],
            "Net Kâr" if lang == "TR" else "Net_Income": pb["net_income"],
            "Vergi" if lang == "TR" else "Est_Tax": pb["est_tax"],
        })
    donem_ozeti = pd.DataFrame(period_rows)

    curr_ratio = round(b["ca"] / b["stl"], 2) if b["stl"] > 0 else 0.0
    quick_ratio = round((b["ca"] - b["inv"]) / b["stl"], 2) if b["stl"] > 0 else 0.0
    ar_turnover = round(b["net_sales"] / b["ar"], 2) if b["ar"] > 0 else 0.0
    dso_days = round(365.0 / ar_turnover, 1) if ar_turnover > 0 else 0.0
    gross_margin = round((b["gross_profit"] / b["net_sales"]) * 100.0, 2) if b["net_sales"] > 0 else 0.0
    net_margin = round((b["net_income"] / b["net_sales"]) * 100.0, 2) if b["net_sales"] > 0 else 0.0

    rasyolar = pd.DataFrame([
        {"Oran": "Cari Oran (1xx / 3xx)", "Değer": fmt_num(curr_ratio), "Not": "1,50+ genelde sağlıklı"},
        {"Oran": "Likidite Oranı ((1xx - 15x) / 3xx)", "Değer": fmt_num(quick_ratio), "Not": "Stoksuz likidite"},
        {"Oran": "Alacak Devir Hızı (Net Satış / 12x)", "Değer": f"{fmt_num(ar_turnover)}x", "Not": f"Tahsilat: {fmt_num(dso_days)} gün"},
        {"Oran": "Brüt Kâr Marjı (%)", "Değer": f"%{fmt_num(gross_margin)}", "Not": "Brüt kâr / Net satış"},
        {"Oran": "Net Kâr Marjı (%)", "Değer": f"%{fmt_num(net_margin)}", "Not": "Net kâr / Net satış"},
        {"Oran": "Yansıtılmamış 7'li Hesaplar (7xx)", "Değer": fmt_num(b["unalloc_7"]), "Not": "TL"},
    ])

    return {
        "mizan": mizan,
        "alt_mizan": alt_mizan,
        "bilanco": bilanco,
        "aktif_tablo": aktif_tablo,
        "pasif_tablo": pasif_tablo,
        "gelir": gelir,
        "yillik_ozet": yillik_ozet,
        "donem_ozeti": donem_ozeti,
        "rasyolar": rasyolar,
        "kpis": {
            "assets": b["assets"],
            "liabilities_equity": b["liabilities_equity"],
            "net_sales": b["net_sales"],
            "net_income": b["net_income"],
            "est_tax": b["est_tax"],
            "current_ratio": curr_ratio,
            "receivables_turnover": ar_turnover,
            "dso_days": dso_days,
        },
    }


def generate_year_comparison_commentary(yillik_ozet_df: pd.DataFrame, lang: str = "TR") -> str:
    if yillik_ozet_df is None or not isinstance(yillik_ozet_df, pd.DataFrame) or yillik_ozet_df.empty:
        return (
            "No period data loaded yet. Upload 1 to 24 months of XML/ZIP files."
            if lang == "EN"
            else "Henüz dönem verisi yok. 1 ile 24 ay arasında XML/ZIP yükleyebilirsin."
        )

    df = yillik_ozet_df.sort_values("Year").reset_index(drop=True)
    a_col = "Varlık" if lang == "TR" else "Assets"
    l_col = "Kaynak" if lang == "TR" else "Liab_Equity"
    s_col = "Net Satış" if lang == "TR" else "Net_Sales"
    i_col = "Net Kâr" if lang == "TR" else "Net_Income"
    t_col = "Vergi" if lang == "TR" else "Est_Tax"

    if len(df) == 1:
        row = df.iloc[0]
        yr = row["Year"]
        return (
            f"### Dönem Özeti ({yr})\n\n"
            f"- **Varlık Tutarı:** **{fmt_num(row.get(a_col, 0.0))} TL**\n"
            f"- **Kaynak Tutarı:** **{fmt_num(row.get(l_col, 0.0))} TL**\n"
            f"- **Net Satış:** **{fmt_num(row.get(s_col, 0.0))} TL**\n"
            f"- **Net Kâr:** **{fmt_num(row.get(i_col, 0.0))} TL**\n"
            f"- **Vergi:** **{fmt_num(row.get(t_col, 0.0))} TL**\n"
        )

    prev, curr = df.iloc[-2], df.iloc[-1]
    y1, y2 = prev["Year"], curr["Year"]

    def delta_str(col: str) -> str:
        if col not in df.columns:
            return "-"
        v1, v2 = float(prev[col]), float(curr[col])
        diff = v2 - v1
        pct = ((diff / abs(v1)) * 100.0) if abs(v1) > 0.001 else 0.0
        sign = "+" if diff >= 0 else ""
        return f"**{fmt_num(v1)} TL** → **{fmt_num(v2)} TL** ({sign}{fmt_num(diff)} TL | %{fmt_num(pct)})"

    return (
        f"### Yıllar Arası Karşılaştırmalı Analiz ({y1} vs. {y2})\n\n"
        f"- **Varlık Tutarı:** {delta_str(a_col)}\n"
        f"- **Kaynak Tutarı:** {delta_str(l_col)}\n"
        f"- **Net Satış:** {delta_str(s_col)}\n"
        f"- **Net Kâr:** {delta_str(i_col)}\n"
        f"- **Vergi:** {delta_str(t_col)}\n"
    )


def build_dynamic_upload_analysis(
    df_j: pd.DataFrame,
    summary_df: pd.DataFrame,
    kpis: dict[str, float],
    anomalies_df: pd.DataFrame,
    ratios_df: pd.DataFrame,
    yillik_ozet_df: pd.DataFrame,
    lang: str = "TR",
) -> tuple[str, pd.DataFrame | None, str]:
    if df_j is None or not isinstance(df_j, pd.DataFrame) or df_j.empty:
        return ("Henüz e-Defter satırı yüklenmedi." if lang == "TR" else "No e-Defter lines loaded."), None, ""

    periods = sorted(df_j["Period"].dropna().astype(str).unique().tolist()) if "Period" in df_j.columns else []
    years = sorted(df_j["Year"].dropna().astype(str).unique().tolist()) if "Year" in df_j.columns else []
    net_col = df_j["Net"] if "Net" in df_j.columns else (df_j["Debit"] - df_j["Credit"])

    sub_top = (
        df_j.assign(_Net=net_col)
        .groupby(["AccountCode", "AccountName"], as_index=False)
        .agg(Debit=("Debit", "sum"), Credit=("Credit", "sum"), Net=("_Net", "sum"))
    )
    sub_top["Hacim"] = sub_top["Debit"] + sub_top["Credit"]
    sub_top = sub_top.sort_values("Hacim", ascending=False).head(8).drop(columns=["Hacim"])

    text = (
        f"### Analiz Özeti — Varlık & Kaynak ({len(periods)}/24 Ay: {', '.join(periods) or '-'} | Yıl: {', '.join(years) or '-'})\n"
        f"- **VARLIK TUTARI:** **{fmt_num(kpis['assets'])} TL**\n"
        f"- **KAYNAK TUTARI:** **{fmt_num(kpis['liabilities_equity'])} TL**\n"
        f"- **Net Satış:** **{fmt_num(kpis['net_sales'])} TL** | **Net Kâr:** **{fmt_num(kpis['net_income'])} TL** | **Vergi:** **{fmt_num(kpis['est_tax'])} TL**\n"
        f"- **Satır Sayısı:** **{len(df_j):,}** | **Cari Oran:** **{fmt_num(kpis['current_ratio'])}** | **Alacak Devir Hızı:** **{fmt_num(kpis['receivables_turnover'])}x**"
    )
    return text, format_df_decimals(sub_top), "En Yüksek Hareketli Alt Kırılımlar (Ondalıklı)"


def detect_ledger_anomalies(df_j: pd.DataFrame, mizan: pd.DataFrame, lang: str = "TR") -> pd.DataFrame:
    if df_j is None or not isinstance(df_j, pd.DataFrame) or df_j.empty:
        return pd.DataFrame()
    findings: list[dict[str, str]] = []
    if all(c in df_j.columns for c in ("Period", "EntryNo", "Debit", "Credit")):
        entries = df_j.groupby(["Period", "EntryNo"], as_index=False).agg(Debit=("Debit", "sum"), Credit=("Credit", "sum"))
        unbalanced = entries[(entries["Debit"] - entries["Credit"]).abs() > 0.05]
        if not unbalanced.empty:
            findings.append({
                "Risk": "Yüksek",
                "Tür": "Dengesiz Yevmiye Fişi",
                "Detay": f"{len(unbalanced)} fişte Borç ≠ Alacak.",
            })
    return pd.DataFrame(findings)


def analyze_benford(df_j: pd.DataFrame, lang: str = "TR") -> pd.DataFrame:
    if df_j is None or not isinstance(df_j, pd.DataFrame) or df_j.empty:
        return pd.DataFrame()
    vals = pd.concat([df_j["Debit"], df_j["Credit"]], ignore_index=True)
    vals = pd.to_numeric(vals, errors="coerce").dropna()
    vals = vals[vals >= 1.0]
    digits: list[int] = []
    for v in vals:
        s = f"{float(v):.2f}".lstrip("0").lstrip(".")
        if s and s[0] in "123456789":
            digits.append(int(s[0]))
    if not digits:
        return pd.DataFrame()
    total = len(digits)
    return pd.DataFrame([
        {
            "Rakam": d,
            "Adet": digits.count(d),
            "Gerçekleşen (%)": round((digits.count(d) / total) * 100.0, 2),
            "Benford (%)": round(BENFORD_EXP[d], 2),
        }
        for d in range(1, 10)
    ])


def build_cfo_response(
    question: str,
    lang: str,
    api_key: str,
    acc_summary: pd.DataFrame,
    anomalies_df: pd.DataFrame,
    ratios_df: pd.DataFrame,
    yr_main_df: pd.DataFrame,
    yr_sub_df: pd.DataFrame,
    mo_comp_df: pd.DataFrame,
    yillik_ozet_df: pd.DataFrame,
    donem_ozeti_df: pd.DataFrame,
    benford_df: pd.DataFrame,
    bilanco_df: pd.DataFrame,
    gelir_df: pd.DataFrame,
    kpis: dict[str, float] | None = None,
) -> dict[str, Any]:
    q = (question or "").lower()
    table: pd.DataFrame | None = None
    table_title = ""

    if acc_summary is not None and not acc_summary.empty:
        table = format_df_decimals(acc_summary)
        table_title = "Hesap & Alt Kırılım Özeti (Ondalıklı)"
    elif any(k in q for k in ["mali tablo", "bilanço", "bilanco", "gelir", "aktif", "pasif", "varlık", "varlik", "kaynak"]):
        table = format_df_decimals(bilanco_df)
        table_title = "Varlık & Kaynak / Bilanço Tablosu"
    elif any(k in q for k in ["anormal", "hata", "bulgu", "ters", "denetim", "risk"]):
        table = anomalies_df
        table_title = "Defter Anormallikleri"
    elif any(k in q for k in ["rasyo", "oran", "cari", "likidite", "alacak devir", "devir hızı"]):
        table = ratios_df
        table_title = "Rasyolar & Alacak Devir Hızı"
    elif any(k in q for k in ["ay", "dönem", "donem"]):
        table = format_df_decimals(donem_ozeti_df if (donem_ozeti_df is not None and not donem_ozeti_df.empty) else mo_comp_df.head(40))
        table_title = "Dönem / Ay Bazlı Özet"
    elif any(k in q for k in ["yıl", "yil", "önceki", "onceki", "karşılaştır", "karsilastir"]):
        table = format_df_decimals(yr_main_df.head(40) if yr_main_df is not None else pd.DataFrame())
        table_title = "Yıl Bazlı Ana Hesap Özeti"
    elif any(k in q for k in ["benford", "rakam"]):
        table = format_df_decimals(benford_df)
        table_title = "Benford Analizi"

    kpi_line = ""
    if kpis:
        kpi_line = (
            f"**Varlık:** **{fmt_num(kpis.get('assets', 0.0))} TL** | "
            f"**Kaynak:** **{fmt_num(kpis.get('liabilities_equity', 0.0))} TL** | "
            f"**Net Satış:** **{fmt_num(kpis.get('net_sales', 0.0))} TL** | "
            f"**Net Kâr:** **{fmt_num(kpis.get('net_income', 0.0))} TL** | "
            f"**Vergi:** **{fmt_num(kpis.get('est_tax', 0.0))} TL**\n\n"
        )

    yoy_commentary = kpi_line + generate_year_comparison_commentary(yillik_ozet_df, lang=lang)

    if api_key.strip():
        try:
            from google import genai
            client = genai.Client(api_key=api_key.strip())
            prompt = (
                f"Respond in {'English' if lang == 'EN' else 'Turkish'}. Format all numbers as 1.234.567,89 TL.\n"
                f"Question: {question}\n"
                f"Balance Sheet:\n{bilanco_df.to_string(index=False) if not bilanco_df.empty else 'N/A'}\n"
                f"Income Statement:\n{gelir_df.to_string(index=False) if not gelir_df.empty else 'N/A'}\n"
                f"Yearly Summary:\n{yillik_ozet_df.to_string(index=False) if not yillik_ozet_df.empty else 'N/A'}\n"
                f"Account:\n{acc_summary.to_string(index=False) if not acc_summary.empty else 'N/A'}"
            )
            ans = client.models.generate_content(model="gemini-3.5-flash-lite", contents=prompt).text or ""
            if ans.strip():
                return {"text": ans, "table": table, "table_title": table_title}
        except Exception as exc:
            err_msg = f"*(Gemini API yanıtı alınamadı: {exc} — yerel özet sunuluyor)*\n\n"
            return {"text": err_msg + yoy_commentary, "table": table, "table_title": table_title}

    if acc_summary is not None and not acc_summary.empty:
        lines = [
            f"- **[{r['Period']}] {r['AccountCode']} ({r['AccountName']})**: Borç **{fmt_num(r['TotalDebit'])} TL**, Alacak **{fmt_num(r['TotalCredit'])} TL**, Net **{fmt_num(r['NetBalance'])} TL**"
            for _, r in acc_summary.iterrows()
        ]
        return {"text": "\n".join(lines), "table": table, "table_title": table_title}

    return {"text": yoy_commentary, "table": table, "table_title": table_title}


def export_excel_bytes(
    summary_df: pd.DataFrame,
    yillik_ozet_df: pd.DataFrame,
    donem_ozeti_df: pd.DataFrame,
    mizan_df: pd.DataFrame,
    alt_mizan_df: pd.DataFrame,
    bilanco_df: pd.DataFrame,
    gelir_df: pd.DataFrame,
    ratios_df: pd.DataFrame,
    anomalies_df: pd.DataFrame,
    yr_main_df: pd.DataFrame,
    yr_sub_df: pd.DataFrame,
    mo_comp_df: pd.DataFrame,
) -> bytes:
    wb = Workbook()
    fill = PatternFill(start_color="0B132B", end_color="0B132B", fill_type="solid")
    hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")

    def add_df(ws, df: pd.DataFrame) -> None:
        if df is None or not isinstance(df, pd.DataFrame) or df.empty:
            ws.append(["No data"])
            return
        ws.append(list(df.columns))
        for c in ws[1]:
            c.fill = fill
            c.font = hdr_font
        for _, r in df.iterrows():
            ws.append([None if pd.isna(v) else v for v in r.tolist()])

    sheets = [
        ("Mali_Tablolar_Bilanco", bilanco_df),
        ("Mali_Tablolar_Gelir", gelir_df),
        ("Yillik_Ozet", yillik_ozet_df),
        ("Donem_Ay_Ozeti", donem_ozeti_df),
        ("Ana_Mizan", mizan_df),
        ("Alt_Kirilim_Mizan", alt_mizan_df),
        ("Rasyolar", ratios_df),
        ("Anormallikler", anomalies_df),
        ("Yil_Ana_Hesap", yr_main_df),
        ("Yil_Alt_Kirilim", yr_sub_df),
        ("Ay_Karsilastirma", mo_comp_df),
        ("Yuklenen_Dosyalar", summary_df),
    ]
    for idx, (title, df) in enumerate(sheets):
        ws = wb.active if idx == 0 else wb.create_sheet(title)
        if idx == 0:
            ws.title = title
        add_df(ws, df)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()
