from __future__ import annotations

import io
import math
import re
from typing import Any

import pandas as pd
from google import genai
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


def format_df_decimals(df: pd.DataFrame, skip_cols: tuple[str, ...] = ("Year", "Period", "Date", "EntryNo", "MainCode", "AccountCode", "MainAccount", "SubAccount", "TxCount", "Files", "Entries", "Lines", "Rakam", "Digit", "Adet", "Count")) -> pd.DataFrame:
    """DataFrame içindeki tüm sayısal sütunları 1.234.567,89 ondalıklı biçime çevirir."""
    if df is None or df.empty:
        return df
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


def build_statements_and_ratios(df_j: pd.DataFrame, lang: str = "TR", tax_rate: float = 0.25) -> dict[str, Any]:
    if df_j is None or df_j.empty:
        empty = pd.DataFrame()
        return {
            "mizan": empty,
            "alt_mizan": empty,
            "bilanco": empty,
            "gelir": empty,
            "donem_ozeti": empty,
            "yillik_ozet": empty,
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

    work = df_j.copy()
    work["MainAcc"] = work["AccountCode"].map(_clean_code3)
    work = work[work["MainAcc"].str.len() == 3]

    mizan = (
        work.groupby("MainAcc", as_index=False)
        .agg(
            AccountName=("MainName", "first"),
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

    def bal_from_mizan(mz: pd.DataFrame, codes: tuple[str, ...], side: str = "D") -> float:
        sub = mz[mz["MainAcc"].isin(codes)]
        if sub.empty:
            return 0.0
        if side == "D":
            return round(float(sub["DebitSum"].sum() - sub["CreditSum"].sum()), 2)
        return round(float(sub["CreditSum"].sum() - sub["DebitSum"].sum()), 2)

    def compute_block(mz: pd.DataFrame) -> dict[str, float]:
        cash_bank = bal_from_mizan(mz, ("100", "101", "102", "108"), "D")
        ar = bal_from_mizan(mz, ("120", "121", "122", "126", "127"), "D")
        inv = bal_from_mizan(mz, ("150", "151", "152", "153", "157"), "D")
        ca = bal_from_mizan(mz, ("100", "101", "102", "108", "110", "120", "121", "122", "126", "127", "131", "132", "150", "151", "152", "153", "157", "180", "190", "191"), "D")
        nca = bal_from_mizan(mz, ("220", "240", "242", "250", "251", "252", "253", "254", "255", "256", "257", "260", "267", "280"), "D")
        assets = round(ca + nca, 2)

        stl = bal_from_mizan(mz, ("300", "303", "320", "321", "322", "331", "332", "340", "360", "361", "370", "372", "380", "391"), "C")
        ltl = bal_from_mizan(mz, ("400", "420", "431", "472", "480"), "C")
        eq_prev = bal_from_mizan(mz, ("500", "501", "520", "540", "542", "570", "580"), "C")

        gross_sales = bal_from_mizan(mz, ("600", "601", "602"), "C")
        sales_disc = bal_from_mizan(mz, ("610", "611", "612"), "D")
        net_sales = round(gross_sales - sales_disc, 2)
        cogs = bal_from_mizan(mz, ("620", "621", "622", "623"), "D")
        gross_profit = round(net_sales - cogs, 2)
        opex = bal_from_mizan(mz, ("630", "631", "632"), "D")
        unalloc_7 = bal_from_mizan(mz, ("710", "720", "730", "740", "750", "760", "770", "780"), "D")
        ebit = round(gross_profit - opex, 2)
        other_inc = bal_from_mizan(mz, ("640", "642", "646", "647", "649"), "C")
        other_exp = bal_from_mizan(mz, ("653", "654", "655", "659"), "D")
        fin_exp = bal_from_mizan(mz, ("660", "661"), "D")
        extra_net = round(bal_from_mizan(mz, ("671", "679"), "C") - bal_from_mizan(mz, ("681", "689"), "D"), 2)
        pre_tax_income = round(ebit + other_inc - other_exp - fin_exp + extra_net, 2)
        est_tax = round(max(0.0, pre_tax_income) * tax_rate, 2)
        net_income = round(pre_tax_income - est_tax, 2)
        liabilities_equity = round(stl + ltl + eq_prev + net_income, 2)

        return {
            "cash_bank": cash_bank,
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

    # Yıl Bazlı Özet (Yılları Karşılaştırmalı Analiz İçin)
    yr_rows: list[dict[str, Any]] = []
    for yr, grp in work.groupby("Year", sort=True):
        ymz = grp.groupby("MainAcc", as_index=False).agg(DebitSum=("Debit", "sum"), CreditSum=("Credit", "sum"))
        yb = compute_block(ymz)
        if lang == "EN":
            yr_rows.append({
                "Year": yr,
                "Assets": yb["assets"],
                "Liab_Equity": yb["liabilities_equity"],
                "Net_Sales": yb["net_sales"],
                "Gross_Profit": yb["gross_profit"],
                "Net_Income": yb["net_income"],
                "Est_Tax": yb["est_tax"],
            })
        else:
            yr_rows.append({
                "Year": yr,
                "Varlık": yb["assets"],
                "Kaynak": yb["liabilities_equity"],
                "Net Satış": yb["net_sales"],
                "Brüt Kâr": yb["gross_profit"],
                "Net Kâr": yb["net_income"],
                "Vergi": yb["est_tax"],
            })
    yillik_ozet = pd.DataFrame(yr_rows)

    # Yıl + Ay (Period) Bazlı Özet
    period_rows: list[dict[str, Any]] = []
    for (yr, per), grp in work.groupby(["Year", "Period"], sort=True):
        pm = grp.groupby("MainAcc", as_index=False).agg(DebitSum=("Debit", "sum"), CreditSum=("Credit", "sum"))
        pb = compute_block(pm)
        if lang == "EN":
            period_rows.append({
                "Year": yr,
                "Period": per,
                "Assets": pb["assets"],
                "Liab_Equity": pb["liabilities_equity"],
                "Net_Sales": pb["net_sales"],
                "Net_Income": pb["net_income"],
                "Est_Tax": pb["est_tax"],
            })
        else:
            period_rows.append({
                "Year": yr,
                "Period": per,
                "Varlık": pb["assets"],
                "Kaynak": pb["liabilities_equity"],
                "Net Satış": pb["net_sales"],
                "Net Kâr": pb["net_income"],
                "Vergi": pb["est_tax"],
            })
    donem_ozeti = pd.DataFrame(period_rows)

    if lang == "EN":
        bilanco = pd.DataFrame([
            {"Group": "I. Current Assets", "Amount_TL": b["ca"]},
            {"Group": "II. Non-Current Assets", "Amount_TL": b["nca"]},
            {"Group": "TOTAL ASSETS (Varlık)", "Amount_TL": b["assets"]},
            {"Group": "III. Short-Term Liabilities", "Amount_TL": b["stl"]},
            {"Group": "IV. Long-Term Liabilities", "Amount_TL": b["ltl"]},
            {"Group": "V. Equity (incl. Net Income)", "Amount_TL": round(b["eq_prev"] + b["net_income"], 2)},
            {"Group": "TOTAL LIABILITIES & EQUITY (Kaynak)", "Amount_TL": b["liabilities_equity"]},
        ])
        gelir = pd.DataFrame([
            {"Line": "Gross Sales (60)", "Amount_TL": b["gross_sales"]},
            {"Line": "Sales Discounts (-61)", "Amount_TL": -b["sales_disc"]},
            {"Line": "Net Sales", "Amount_TL": b["net_sales"]},
            {"Line": "Cost of Goods Sold (-62)", "Amount_TL": -b["cogs"]},
            {"Line": "Gross Profit", "Amount_TL": b["gross_profit"]},
            {"Line": "Operating Expenses (-63)", "Amount_TL": -b["opex"]},
            {"Line": "Pre-Tax Income", "Amount_TL": b["pre_tax_income"]},
            {"Line": f"Estimated Tax ({int(tax_rate*100)}%)", "Amount_TL": -b["est_tax"]},
            {"Line": "Net Income", "Amount_TL": b["net_income"]},
        ])
    else:
        bilanco = pd.DataFrame([
            {"Grup": "I. Dönen Varlıklar", "Tutar_TL": b["ca"]},
            {"Grup": "II. Duran Varlıklar", "Tutar_TL": b["nca"]},
            {"Grup": "VARLIK TOPLAMI", "Tutar_TL": b["assets"]},
            {"Grup": "III. Kısa Vadeli Yabancı Kaynaklar", "Tutar_TL": b["stl"]},
            {"Grup": "IV. Uzun Vadeli Yabancı Kaynaklar", "Tutar_TL": b["ltl"]},
            {"Grup": "V. Özkaynaklar (Net Kâr Dahil)", "Tutar_TL": round(b["eq_prev"] + b["net_income"], 2)},
            {"Grup": "KAYNAK TOPLAMI", "Tutar_TL": b["liabilities_equity"]},
        ])
        gelir = pd.DataFrame([
            {"Kalem": "Brüt Satışlar (60)", "Tutar_TL": b["gross_sales"]},
            {"Kalem": "Satış İndirimleri (-61)", "Tutar_TL": -b["sales_disc"]},
            {"Kalem": "Net Satış", "Tutar_TL": b["net_sales"]},
            {"Kalem": "Satışların Maliyeti (-62)", "Tutar_TL": -b["cogs"]},
            {"Kalem": "Brüt Satış Kârı / Zararı", "Tutar_TL": b["gross_profit"]},
            {"Kalem": "Faaliyet Giderleri (-63)", "Tutar_TL": -b["opex"]},
            {"Kalem": "Vergi Öncesi Kâr / Zarar", "Tutar_TL": b["pre_tax_income"]},
            {"Kalem": f"Tahmini Vergi (%{int(tax_rate*100)})", "Tutar_TL": -b["est_tax"]},
            {"Kalem": "Net Kâr / Zarar", "Tutar_TL": b["net_income"]},
        ])

    curr_ratio = round(b["ca"] / b["stl"], 2) if b["stl"] > 0 else 0.0
    quick_ratio = round((b["ca"] - b["inv"]) / b["stl"], 2) if b["stl"] > 0 else 0.0
    ar_turnover = round(b["net_sales"] / b["ar"], 2) if b["ar"] > 0 else 0.0
    dso_days = round(365.0 / ar_turnover, 1) if ar_turnover > 0 else 0.0
    gross_margin = round((b["gross_profit"] / b["net_sales"]) * 100.0, 2) if b["net_sales"] > 0 else 0.0
    net_margin = round((b["net_income"] / b["net_sales"]) * 100.0, 2) if b["net_sales"] > 0 else 0.0

    if lang == "EN":
        rasyolar = pd.DataFrame([
            {"Ratio": "Current Ratio (CA / STL)", "Value": fmt_num(curr_ratio), "Note": "1,50+ generally healthy"},
            {"Ratio": "Quick Ratio ((CA - Inv.) / STL)", "Value": fmt_num(quick_ratio), "Note": "Excludes inventory"},
            {"Ratio": "Receivables Turnover (Net Sales / AR)", "Value": f"{fmt_num(ar_turnover)}x", "Note": f"DSO: {fmt_num(dso_days)} days"},
            {"Ratio": "Gross Margin (%)", "Value": f"%{fmt_num(gross_margin)}", "Note": "Gross profit / Net sales"},
            {"Ratio": "Net Margin (%)", "Value": f"%{fmt_num(net_margin)}", "Note": "Net income / Net sales"},
            {"Ratio": "Unallocated Class-7 (710-780)", "Value": fmt_num(b["unalloc_7"]), "Note": "TL"},
        ])
    else:
        rasyolar = pd.DataFrame([
            {"Oran": "Cari Oran (Dönen Varlık / KVYK)", "Değer": fmt_num(curr_ratio), "Not": "1,50+ genelde sağlıklı"},
            {"Oran": "Likidite Oranı ((Dönen - Stok) / KVYK)", "Değer": fmt_num(quick_ratio), "Not": "Stoksuz likidite"},
            {"Oran": "Alacak Devir Hızı (Net Satış / Ticari Alacak)", "Değer": f"{fmt_num(ar_turnover)}x", "Not": f"Tahsilat süresi: {fmt_num(dso_days)} gün"},
            {"Oran": "Brüt Kâr Marjı (%)", "Değer": f"%{fmt_num(gross_margin)}", "Not": "Brüt kâr / Net satış"},
            {"Oran": "Net Kâr Marjı (%)", "Değer": f"%{fmt_num(net_margin)}", "Not": "Net kâr / Net satış"},
            {"Oran": "Yansıtılmamış 7'li Hesaplar (710-780)", "Değer": fmt_num(b["unalloc_7"]), "Not": "TL"},
        ])

    return {
        "mizan": mizan,
        "alt_mizan": alt_mizan,
        "bilanco": bilanco,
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
    """Yüklenen yıllar arasında otomatik karşılaştırmalı finansal analiz metni üretir."""
    if yillik_ozet_df is None or len(yillik_ozet_df) < 2:
        return (
            "Upload at least 2 years of e-Defter files to generate automated Year-over-Year comparative analysis."
            if lang == "EN"
            else "Yıllar arası karşılaştırmalı analiz için veritabanına en az 2 farklı yıla ait e-Defter yükleyin."
        )

    df = yillik_ozet_df.sort_values("Year").reset_index(drop=True)
    prev = df.iloc[-2]
    curr = df.iloc[-1]
    y1, y2 = prev["Year"], curr["Year"]

    def delta_str(col: str) -> str:
        v1, v2 = float(prev[col]), float(curr[col])
        diff = v2 - v1
        pct = ((diff / abs(v1)) * 100.0) if abs(v1) > 0.001 else 0.0
        sign = "+" if diff >= 0 else ""
        return f"**{fmt_num(v1)} TL** → **{fmt_num(v2)} TL** ({sign}{fmt_num(diff)} TL | %{fmt_num(pct)})"

    if lang == "EN":
        return (
            f"### Year-over-Year Comparative Financial Analysis ({y1} vs. {y2})\n\n"
            f"- **Assets (Varlık):** {delta_str('Assets')}\n"
            f"- **Liabilities & Equity (Kaynak):** {delta_str('Liab_Equity')}\n"
            f"- **Net Sales (Net Satış):** {delta_str('Net_Sales')}\n"
            f"- **Net Income (Net Kâr):** {delta_str('Net_Income')}\n"
            f"- **Estimated Tax (Vergi):** {delta_str('Est_Tax')}\n"
        )

    return (
        f"### Yüklenen Yıllar Karşılaştırmalı Finansal Analizi ({y1} vs. {y2})\n\n"
        f"- **Varlık Toplamı:** {delta_str('Varlık')}\n"
        f"- **Kaynak Toplamı:** {delta_str('Kaynak')}\n"
        f"- **Net Satış:** {delta_str('Net Satış')}\n"
        f"- **Net Kâr:** {delta_str('Net Kâr')}\n"
        f"- **Vergi:** {delta_str('Vergi')}\n"
    )


def detect_ledger_anomalies(df_j: pd.DataFrame, mizan: pd.DataFrame, lang: str = "TR") -> pd.DataFrame:
    if df_j is None or df_j.empty:
        return pd.DataFrame()

    findings: list[dict[str, str]] = []
    entries = df_j.groupby(["Period", "EntryNo"], as_index=False).agg(Debit=("Debit", "sum"), Credit=("Credit", "sum"))
    unbalanced = entries[(entries["Debit"] - entries["Credit"]).abs() > 0.05]
    if not unbalanced.empty:
        findings.append({
            "Risk" if lang == "TR" else "Severity": "Yüksek" if lang == "TR" else "High",
            "Tür" if lang == "TR" else "Type": "Dengesiz Yevmiye Fişi" if lang == "TR" else "Unbalanced Entry",
            "Detay" if lang == "TR" else "Detail": f"{len(unbalanced)} fişte Borç ≠ Alacak." if lang == "TR" else f"{len(unbalanced)} entries unbalanced.",
        })

    if not mizan.empty:
        for _, r in mizan.iterrows():
            c = str(r["MainAcc"])
            db, cb = float(r["DebitBal"]), float(r["CreditBal"])
            if c in ("100", "102", "120", "153") and cb > 0.01:
                findings.append({
                    "Risk" if lang == "TR" else "Severity": "Yüksek" if lang == "TR" else "High",
                    "Tür" if lang == "TR" else "Type": "Ters Bakiye (Aktif)" if lang == "TR" else "Credit Balance on Asset",
                    "Detay" if lang == "TR" else "Detail": f"{c} ({r['AccountName']}) {fmt_num(cb)} TL alacak bakiyesi veriyor." if lang == "TR" else f"{c} ({r['AccountName']}) has {fmt_num(cb)} TL credit balance.",
                })
            if c in ("320", "391") and db > 0.01:
                findings.append({
                    "Risk" if lang == "TR" else "Severity": "Orta" if lang == "TR" else "Medium",
                    "Tür" if lang == "TR" else "Type": "Ters Bakiye (Pasif)" if lang == "TR" else "Debit Balance on Liability",
                    "Detay" if lang == "TR" else "Detail": f"{c} ({r['AccountName']}) {fmt_num(db)} TL borç bakiyesi veriyor." if lang == "TR" else f"{c} ({r['AccountName']}) has {fmt_num(db)} TL debit balance.",
                })
            if c.startswith("7") and max(db, cb) > 0.01:
                findings.append({
                    "Risk" if lang == "TR" else "Severity": "Orta" if lang == "TR" else "Medium",
                    "Tür" if lang == "TR" else "Type": "Kapanmamış 7'li Gider" if lang == "TR" else "Unallocated Class-7",
                    "Detay" if lang == "TR" else "Detail": f"{c} hesabında {fmt_num(max(db, cb))} TL açık bakiye var." if lang == "TR" else f"{c} has {fmt_num(max(db, cb))} TL open balance.",
                })

    return pd.DataFrame(findings)


def analyze_benford(df_j: pd.DataFrame, lang: str = "TR") -> pd.DataFrame:
    if df_j is None or df_j.empty:
        return pd.DataFrame()
    vals = pd.concat([df_j["Debit"], df_j["Credit"]], ignore_index=True)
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
            "Rakam" if lang == "TR" else "Digit": d,
            "Adet" if lang == "TR" else "Count": digits.count(d),
            "Gerçekleşen (%)" if lang == "TR" else "Actual (%)": round((digits.count(d) / total) * 100.0, 2),
            "Benford (%)" if lang == "TR" else "Expected (%)": round(BENFORD_EXP[d], 2),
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
) -> dict[str, Any]:
    q = question.lower()
    table: pd.DataFrame | None = None
    table_title = ""

    if not acc_summary.empty:
        table = format_df_decimals(acc_summary)
        table_title = "Hesap & Alt Kırılım Özeti (Ondalıklı)" if lang == "TR" else "Account & Sub-Account Summary"
    elif any(k in q for k in ["anormal", "hata", "bulgu", "ters", "denetim", "risk", "anomal", "audit"]):
        table = anomalies_df
        table_title = "Defter Anormallikleri" if lang == "TR" else "Ledger Anomalies"
    elif any(k in q for k in ["rasyo", "oran", "cari", "likidite", "alacak devir", "devir hızı", "ratio", "turnover", "receivable"]):
        table = ratios_df
        table_title = "Rasyolar & Alacak Devir Hızı" if lang == "TR" else "Ratios & Receivables Turnover"
    elif any(k in q for k in ["ay", "dönem", "donem", "month", "period"]):
        table = format_df_decimals(donem_ozeti_df if not donem_ozeti_df.empty else mo_comp_df.head(40))
        table_title = "Yıl ve Ay (Dönem) Bazlı Ayrıştırılmış Analiz" if lang == "TR" else "Separated Year & Month Analysis"
    elif any(k in q for k in ["yıl", "yil", "önceki", "onceki", "karşılaştır", "karsilastir", "year", "compare"]):
        table = format_df_decimals(yr_main_df.head(40))
        table_title = "Yıllar Arası Ana Hesap Karşılaştırması" if lang == "TR" else "Year-over-Year Main Account Comparison"
    elif any(k in q for k in ["benford", "rakam", "digit"]):
        table = format_df_decimals(benford_df)
        table_title = "Benford Analizi" if lang == "TR" else "Benford Analysis"

    yoy_commentary = generate_year_comparison_commentary(yillik_ozet_df, lang=lang)

    if api_key.strip():
        client = genai.Client(api_key=api_key.strip())
        prompt = (
            f"Respond in {'English' if lang == 'EN' else 'Turkish'}. Format all numbers with 2 decimals like 1.234.567,89 TL.\n"
            "Analyze year-over-year changes and sub-account breakdowns clearly.\n\n"
            f"Question: {question}\n"
            f"YoY Summary:\n{yillik_ozet_df.to_string(index=False) if not yillik_ozet_df.empty else 'N/A'}\n"
            f"Period Breakdown:\n{donem_ozeti_df.to_string(index=False) if not donem_ozeti_df.empty else 'N/A'}\n"
            f"Ratios:\n{ratios_df.to_string(index=False) if not ratios_df.empty else 'N/A'}\n"
            f"Anomalies:\n{anomalies_df.to_string(index=False) if not anomalies_df.empty else 'N/A'}\n"
            f"Account Match:\n{acc_summary.to_string(index=False) if not acc_summary.empty else 'N/A'}"
        )
        ans = client.models.generate_content(model="gemini-3.5-flash-lite", contents=prompt).text or ""
        return {"text": ans, "table": table, "table_title": table_title}

    if not acc_summary.empty:
        lines = [
            f"- **[{r['Period']}] {r['AccountCode']} ({r['AccountName']})**: "
            f"{'Debit' if lang == 'EN' else 'Borç'} **{fmt_num(r['TotalDebit'])} TL**, "
            f"{'Credit' if lang == 'EN' else 'Alacak'} **{fmt_num(r['TotalCredit'])} TL**, "
            f"{'Net' if lang == 'EN' else 'Net Bakiye'} **{fmt_num(r['NetBalance'])} TL**"
            for _, r in acc_summary.iterrows()
        ]
        return {"text": "\n".join(lines), "table": table, "table_title": table_title}

    if any(k in q for k in ["yıl", "yil", "önceki", "onceki", "karşılaştır", "karsilastir", "year", "compare"]):
        return {"text": yoy_commentary, "table": table, "table_title": table_title}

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
        if df is None or df.empty:
            ws.append(["No data"])
            return
        ws.append(list(df.columns))
        for c in ws[1]:
            c.fill = fill
            c.font = hdr_font
        for _, r in df.iterrows():
            ws.append([None if pd.isna(v) else v for v in r.tolist()])

    sheets = [
        ("Yillik_Karsilastirma", yillik_ozet_df),
        ("Donem_Ay_Ozeti", donem_ozeti_df),
        ("Ana_Mizan", mizan_df),
        ("Alt_Kirilim_Mizan", alt_mizan_df),
        ("Bilanco", bilanco_df),
        ("Gelir_Tablosu", gelir_df),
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
