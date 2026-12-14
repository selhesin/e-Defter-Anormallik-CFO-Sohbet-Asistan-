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


def fmt_num(val: float) -> str:
    s = f"{float(val):,.2f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def _clean_code3(code: Any) -> str:
    digits = re.sub(r"\D", "", str(code or ""))
    return digits[:3] if len(digits) >= 3 else ""


def build_statements_and_ratios(df_j: pd.DataFrame, lang: str = "TR", tax_rate: float = 0.25) -> dict[str, Any]:
    if df_j is None or df_j.empty:
        empty = pd.DataFrame()
        return {
            "mizan": empty,
            "bilanco": empty,
            "gelir": empty,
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

    work = df_j.copy()
    work["MainAcc"] = work["AccountCode"].map(_clean_code3)
    work = work[work["MainAcc"].str.len() == 3]

    mizan = (
        work.groupby("MainAcc", as_index=False)
        .agg(
            AccountName=("AccountName", "first"),
            DebitSum=("Debit", "sum"),
            CreditSum=("Credit", "sum"),
        )
        .sort_values("MainAcc")
    )
    mizan["DebitBal"] = (mizan["DebitSum"] - mizan["CreditSum"]).clip(lower=0.0).round(2)
    mizan["CreditBal"] = (mizan["CreditSum"] - mizan["DebitSum"]).clip(lower=0.0).round(2)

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

    # Her Yıl ve Ay (Period: YYYY-MM) için ayrı satır üreten tablo
    period_rows: list[dict[str, Any]] = []
    for (yr, per), grp in work.groupby(["Year", "Period"], sort=True):
        pm = grp.groupby("MainAcc", as_index=False).agg(
            AccountName=("AccountName", "first"),
            DebitSum=("Debit", "sum"),
            CreditSum=("Credit", "sum"),
        )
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
                "Yıl": yr,
                "Dönem (Ay)": per,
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
            {"Line": "Net Income (After Est. Tax)", "Amount_TL": b["net_income"]},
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
            {"Ratio": "Current Ratio (CA / STL)", "Value": f"{curr_ratio:.2f}", "Note": "1.50+ generally healthy"},
            {"Ratio": "Quick Ratio ((CA - Inv.) / STL)", "Value": f"{quick_ratio:.2f}", "Note": "Excludes inventory"},
            {"Ratio": "Receivables Turnover (Net Sales / AR)", "Value": f"{ar_turnover:.2f}x", "Note": f"DSO: {dso_days:.1f} days"},
            {"Ratio": "Gross Margin (%)", "Value": f"{gross_margin:.2f}%", "Note": "Gross profit / Net sales"},
            {"Ratio": "Net Margin (%)", "Value": f"{net_margin:.2f}%", "Note": "Net income / Net sales"},
            {"Ratio": "Unallocated Class-7 (710-780)", "Value": fmt_num(b["unalloc_7"]), "Note": "TL"},
        ])
    else:
        rasyolar = pd.DataFrame([
            {"Oran": "Cari Oran (Dönen Varlık / KVYK)", "Değer": f"{curr_ratio:.2f}", "Not": "1,50+ genelde sağlıklı"},
            {"Oran": "Likidite Oranı ((Dönen - Stok) / KVYK)", "Değer": f"{quick_ratio:.2f}", "Not": "Stoksuz likidite"},
            {"Oran": "Alacak Devir Hızı (Net Satış / Ticari Alacak)", "Değer": f"{ar_turnover:.2f}x", "Not": f"Tahsilat süresi: {dso_days:.1f} gün"},
            {"Oran": "Brüt Kâr Marjı (%)", "Değer": f"%{gross_margin:.2f}", "Not": "Brüt kâr / Net satış"},
            {"Oran": "Net Kâr Marjı (%)", "Değer": f"%{net_margin:.2f}", "Not": "Net kâr / Net satış"},
            {"Oran": "Yansıtılmamış 7'li Hesaplar (710-780)", "Değer": fmt_num(b["unalloc_7"]), "Not": "TL"},
        ])

    return {
        "mizan": mizan,
        "bilanco": bilanco,
        "gelir": gelir,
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
    yr_comp_df: pd.DataFrame,
    mo_comp_df: pd.DataFrame,
    donem_ozeti_df: pd.DataFrame,
    benford_df: pd.DataFrame,
    bilanco_df: pd.DataFrame,
    gelir_df: pd.DataFrame,
) -> dict[str, Any]:
    q = question.lower()
    table: pd.DataFrame | None = None
    table_title = ""

    if not acc_summary.empty:
        t = acc_summary.copy()
        for col in ("TotalDebit", "TotalCredit", "NetBalance"):
            t[col] = t[col].map(fmt_num)
        table = t
        table_title = "Hesap Özeti — Dönem (Ay) Bazında" if lang == "TR" else "Account Summary by Period (Month)"
    elif any(k in q for k in ["anormal", "hata", "bulgu", "ters", "denetim", "risk", "anomal", "audit"]):
        table = anomalies_df
        table_title = "Defter Anormallikleri" if lang == "TR" else "Ledger Anomalies"
    elif any(k in q for k in ["rasyo", "oran", "cari", "likidite", "alacak devir", "devir hızı", "ratio", "turnover", "receivable"]):
        table = ratios_df
        table_title = "Rasyolar & Alacak Devir Hızı" if lang == "TR" else "Ratios & Receivables Turnover"
    elif any(k in q for k in ["ay", "dönem", "donem", "month", "period"]):
        table = donem_ozeti_df if not donem_ozeti_df.empty else mo_comp_df.head(30)
        table_title = "Yıl ve Ay (Dönem) Bazlı Ayrıştırılmış Karşılaştırma" if lang == "TR" else "Separated Year & Month Comparison"
    elif any(k in q for k in ["yıl", "yil", "önceki", "onceki", "karşılaştır", "karsilastir", "year", "compare"]):
        table = yr_comp_df.head(30)
        table_title = "Yıllar Arası Karşılaştırma" if lang == "TR" else "Year-over-Year Comparison"
    elif any(k in q for k in ["benford", "rakam", "digit"]):
        table = benford_df
        table_title = "Benford Analizi" if lang == "TR" else "Benford Analysis"

    if api_key.strip():
        client = genai.Client(api_key=api_key.strip())
        prompt = (
            f"Respond in {'English' if lang == 'EN' else 'Turkish'}. Format numbers as 1.234.567,89 TL.\n"
            "Separate multi-year and multi-month data by Year and Period (YYYY-MM).\n\n"
            f"Question: {question}\n"
            f"Period Breakdown:\n{donem_ozeti_df.to_string(index=False) if not donem_ozeti_df.empty else 'N/A'}\n"
            f"Ratios:\n{ratios_df.to_string(index=False) if not ratios_df.empty else 'N/A'}\n"
            f"Anomalies:\n{anomalies_df.to_string(index=False) if not anomalies_df.empty else 'N/A'}\n"
            f"Account Match:\n{acc_summary.to_string(index=False) if not acc_summary.empty else 'N/A'}"
        )
        ans = client.models.generate_content(model="gemini-3.5-flash-lite", contents=prompt).text or ""
        return {"text": ans, "table": table, "table_title": table_title}

    if not acc_summary.empty:
        lines = [
            f"- **[{r['Period']}] {r['AccountCode']} — {r['AccountName']}**: "
            f"{'Debit' if lang == 'EN' else 'Borç'} **{fmt_num(r['TotalDebit'])} TL**, "
            f"{'Credit' if lang == 'EN' else 'Alacak'} **{fmt_num(r['TotalCredit'])} TL**, "
            f"{'Net' if lang == 'EN' else 'Net'} **{fmt_num(r['NetBalance'])} TL**"
            for _, r in acc_summary.iterrows()
        ]
        return {"text": "\n".join(lines), "table": table, "table_title": table_title}

    return {
        "text": (
            "Ask about an account (`120`, `600`, `receivables`), `months/periods`, `year comparison`, `anomalies`, or `ratios`."
            if lang == "EN"
            else "Hesap kodu (`120`, `600`, `alıcılar`), `dönem/ay ayrımı`, `yıl karşılaştırma`, `anormallikler` veya `rasyolar` yazabilirsin."
        ),
        "table": table,
        "table_title": table_title,
    }


def export_excel_bytes(
    summary_df: pd.DataFrame,
    donem_ozeti_df: pd.DataFrame,
    mizan_df: pd.DataFrame,
    bilanco_df: pd.DataFrame,
    gelir_df: pd.DataFrame,
    ratios_df: pd.DataFrame,
    anomalies_df: pd.DataFrame,
    yr_comp_df: pd.DataFrame,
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
        ("Period_Breakdown", donem_ozeti_df),
        ("Monthly_DB_Summary", summary_df),
        ("Trial_Balance", mizan_df),
        ("Balance_Sheet", bilanco_df),
        ("Income_Statement", gelir_df),
        ("Ratios", ratios_df),
        ("Anomalies", anomalies_df),
        ("Year_Comparison", yr_comp_df),
        ("Month_Comparison", mo_comp_df),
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
