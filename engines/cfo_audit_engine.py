from __future__ import annotations

import io
import math
from typing import Any

import pandas as pd
from google import genai
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

BENFORD_EXP = {d: math.log10(1.0 + 1.0 / d) * 100.0 for d in range(1, 10)}


def fmt_num(val: float) -> str:
    s = f"{float(val):,.2f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def build_statements_and_ratios(df_j: pd.DataFrame, lang: str = "TR") -> dict[str, Any]:
    if df_j is None or df_j.empty:
        empty = pd.DataFrame()
        return {
            "mizan": empty,
            "bilanco": empty,
            "gelir": empty,
            "rasyolar": empty,
            "kpis": {
                "net_sales": 0.0,
                "net_income": 0.0,
                "current_ratio": 0.0,
                "receivables_turnover": 0.0,
                "dso_days": 0.0,
            },
        }

    work = df_j.copy()
    work["MainAcc"] = work["AccountCode"].astype(str).str.strip().str[:3]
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

    def bal(codes: tuple[str, ...], side: str = "D") -> float:
        sub = mizan[mizan["MainAcc"].isin(codes)]
        if sub.empty:
            return 0.0
        if side == "D":
            return round(float(sub["DebitSum"].sum() - sub["CreditSum"].sum()), 2)
        return round(float(sub["CreditSum"].sum() - sub["DebitSum"].sum()), 2)

    cash_bank = bal(("100", "101", "102", "108"), "D")
    ar = bal(("120", "121", "122", "126", "127"), "D")
    inv = bal(("150", "151", "152", "153", "157"), "D")
    ca = bal(("100", "101", "102", "108", "110", "120", "121", "122", "126", "127", "131", "132", "150", "151", "152", "153", "157", "180", "190", "191"), "D")
    nca = bal(("220", "240", "242", "250", "251", "252", "253", "254", "255", "256", "257", "260", "267", "280"), "D")
    stl = bal(("300", "303", "320", "321", "322", "331", "332", "340", "360", "361", "370", "372", "380", "391"), "C")
    ltl = bal(("400", "420", "431", "472", "480"), "C")
    eq_prev = bal(("500", "501", "520", "540", "542", "570", "580"), "C")

    gross_sales = bal(("600", "601", "602"), "C")
    sales_disc = bal(("610", "611", "612"), "D")
    net_sales = round(gross_sales - sales_disc, 2)
    cogs = bal(("620", "621", "622", "623"), "D")
    gross_profit = round(net_sales - cogs, 2)
    opex = bal(("630", "631", "632"), "D")
    unalloc_7 = bal(("710", "720", "730", "740", "750", "760", "770", "780"), "D")
    ebit = round(gross_profit - opex, 2)
    other_inc = bal(("640", "642", "646", "647", "649"), "C")
    other_exp = bal(("653", "654", "655", "659"), "D")
    fin_exp = bal(("660", "661"), "D")
    extra_net = round(bal(("671", "679"), "C") - bal(("681", "689"), "D"), 2)
    net_income = round(ebit + other_inc - other_exp - fin_exp + extra_net, 2)

    if lang == "EN":
        bilanco = pd.DataFrame([
            {"Group": "I. Current Assets", "Amount_TL": ca},
            {"Group": "II. Non-Current Assets", "Amount_TL": nca},
            {"Group": "TOTAL ASSETS", "Amount_TL": round(ca + nca, 2)},
            {"Group": "III. Short-Term Liabilities", "Amount_TL": stl},
            {"Group": "IV. Long-Term Liabilities", "Amount_TL": ltl},
            {"Group": "V. Equity (incl. Net Income)", "Amount_TL": round(eq_prev + net_income, 2)},
            {"Group": "TOTAL LIABILITIES & EQUITY", "Amount_TL": round(stl + ltl + eq_prev + net_income, 2)},
        ])
        gelir = pd.DataFrame([
            {"Line": "Gross Sales (60)", "Amount_TL": gross_sales},
            {"Line": "Sales Discounts (-61)", "Amount_TL": -sales_disc},
            {"Line": "Net Sales", "Amount_TL": net_sales},
            {"Line": "Cost of Goods Sold (-62)", "Amount_TL": -cogs},
            {"Line": "Gross Profit", "Amount_TL": gross_profit},
            {"Line": "Operating Expenses (-63)", "Amount_TL": -opex},
            {"Line": "Pre-Tax Net Income", "Amount_TL": net_income},
        ])
    else:
        bilanco = pd.DataFrame([
            {"Grup": "I. Dönen Varlıklar", "Tutar_TL": ca},
            {"Grup": "II. Duran Varlıklar", "Tutar_TL": nca},
            {"Grup": "AKTİF TOPLAMI", "Tutar_TL": round(ca + nca, 2)},
            {"Grup": "III. Kısa Vadeli Yabancı Kaynaklar", "Tutar_TL": stl},
            {"Grup": "IV. Uzun Vadeli Yabancı Kaynaklar", "Tutar_TL": ltl},
            {"Grup": "V. Özkaynaklar (Dönem Net Kârı Dahil)", "Tutar_TL": round(eq_prev + net_income, 2)},
            {"Grup": "PASİF TOPLAMI", "Tutar_TL": round(stl + ltl + eq_prev + net_income, 2)},
        ])
        gelir = pd.DataFrame([
            {"Kalem": "Brüt Satışlar (60)", "Tutar_TL": gross_sales},
            {"Kalem": "Satış İndirimleri (-61)", "Tutar_TL": -sales_disc},
            {"Kalem": "Net Satışlar", "Tutar_TL": net_sales},
            {"Kalem": "Satışların Maliyeti (-62)", "Tutar_TL": -cogs},
            {"Kalem": "Brüt Satış Kârı / Zararı", "Tutar_TL": gross_profit},
            {"Kalem": "Faaliyet Giderleri (-63)", "Tutar_TL": -opex},
            {"Kalem": "Dönem Kârı / Zararı (Vergi Öncesi)", "Tutar_TL": net_income},
        ])

    curr_ratio = round(ca / stl, 2) if stl > 0 else 0.0
    quick_ratio = round((ca - inv) / stl, 2) if stl > 0 else 0.0
    ar_turnover = round(net_sales / ar, 2) if ar > 0 else 0.0
    dso_days = round(365.0 / ar_turnover, 1) if ar_turnover > 0 else 0.0
    gross_margin = round((gross_profit / net_sales) * 100.0, 2) if net_sales > 0 else 0.0
    net_margin = round((net_income / net_sales) * 100.0, 2) if net_sales > 0 else 0.0

    if lang == "EN":
        rasyolar = pd.DataFrame([
            {"Ratio": "Current Ratio (CA / STL)", "Value": f"{curr_ratio:.2f}", "Note": "1.50+ generally healthy"},
            {"Ratio": "Quick Ratio ((CA - Inv.) / STL)", "Value": f"{quick_ratio:.2f}", "Note": "Excludes inventory"},
            {"Ratio": "Receivables Turnover (Net Sales / AR)", "Value": f"{ar_turnover:.2f}x", "Note": f"Avg. collection (DSO): {dso_days:.1f} days"},
            {"Ratio": "Gross Margin (%)", "Value": f"{gross_margin:.2f}%", "Note": "Gross profit / Net sales"},
            {"Ratio": "Pre-Tax Net Margin (%)", "Value": f"{net_margin:.2f}%", "Note": "Pre-tax income / Net sales"},
            {"Ratio": "Cash & Bank (100-108)", "Value": fmt_num(cash_bank), "Note": "TL"},
            {"Ratio": "Trade Receivables (120-127)", "Value": fmt_num(ar), "Note": "TL"},
            {"Ratio": "Unallocated Class-7 (710-780)", "Value": fmt_num(unalloc_7), "Note": "TL"},
        ])
    else:
        rasyolar = pd.DataFrame([
            {"Oran": "Cari Oran (Dönen Varlık / KVYK)", "Değer": f"{curr_ratio:.2f}", "Not": "1,50+ genelde sağlıklı"},
            {"Oran": "Likidite Oranı ((Dönen - Stok) / KVYK)", "Değer": f"{quick_ratio:.2f}", "Not": "Stoksuz likidite"},
            {"Oran": "Alacak Devir Hızı (Net Satış / Ticari Alacak)", "Değer": f"{ar_turnover:.2f}x", "Not": f"Ort. tahsilat süresi: {dso_days:.1f} gün"},
            {"Oran": "Brüt Kâr Marjı (%)", "Değer": f"%{gross_margin:.2f}", "Not": "Brüt kâr / Net satış"},
            {"Oran": "Net Kâr Marjı (%)", "Değer": f"%{net_margin:.2f}", "Not": "Vergi öncesi kâr / Net satış"},
            {"Oran": "Kasa + Banka (100-108)", "Değer": fmt_num(cash_bank), "Not": "TL"},
            {"Oran": "Ticari Alacaklar (120-127)", "Değer": fmt_num(ar), "Not": "TL"},
            {"Oran": "Yansıtılmamış 7'li Hesaplar (710-780)", "Değer": fmt_num(unalloc_7), "Not": "TL"},
        ])

    return {
        "mizan": mizan,
        "bilanco": bilanco,
        "gelir": gelir,
        "rasyolar": rasyolar,
        "kpis": {
            "net_sales": net_sales,
            "net_income": net_income,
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
            "Severity" if lang == "EN" else "Risk": "High" if lang == "EN" else "Yüksek",
            "Type" if lang == "EN" else "Tür": "Unbalanced Journal Entries" if lang == "EN" else "Dengesiz Yevmiye Fişi",
            "Detail" if lang == "EN" else "Detay": f"{len(unbalanced)} entries have Debit != Credit." if lang == "EN" else f"{len(unbalanced)} yevmiye fişinde Borç ≠ Alacak farkı var.",
        })

    if not mizan.empty:
        for _, r in mizan.iterrows():
            c = str(r["MainAcc"])
            db, cb = float(r["DebitBal"]), float(r["CreditBal"])
            if c in ("100", "102", "120", "153") and cb > 0.01:
                findings.append({
                    "Severity" if lang == "EN" else "Risk": "High" if lang == "EN" else "Yüksek",
                    "Type" if lang == "EN" else "Tür": "Abnormal Credit Balance (Asset)" if lang == "EN" else "Ters Bakiye (Aktif)",
                    "Detail" if lang == "EN" else "Detay": f"{c} ({r['AccountName']}) has {fmt_num(cb)} TL credit balance." if lang == "EN" else f"{c} ({r['AccountName']}) hesabında {fmt_num(cb)} TL alacak (ters) bakiye var.",
                })
            if c in ("320", "391") and db > 0.01:
                findings.append({
                    "Severity" if lang == "EN" else "Risk": "Medium" if lang == "EN" else "Orta",
                    "Type" if lang == "EN" else "Tür": "Abnormal Debit Balance (Liability)" if lang == "EN" else "Ters Bakiye (Pasif)",
                    "Detail" if lang == "EN" else "Detay": f"{c} ({r['AccountName']}) has {fmt_num(db)} TL debit balance." if lang == "EN" else f"{c} ({r['AccountName']}) hesabında {fmt_num(db)} TL borç (ters) bakiye var.",
                })
            if c.startswith("7") and max(db, cb) > 0.01:
                findings.append({
                    "Severity" if lang == "EN" else "Risk": "Medium" if lang == "EN" else "Orta",
                    "Type" if lang == "EN" else "Tür": "Unallocated Expense Account" if lang == "EN" else "Kapanmamış 7'li Gider",
                    "Detail" if lang == "EN" else "Detay": f"{c} still holds {fmt_num(max(db, cb))} TL balance." if lang == "EN" else f"{c} hesabında {fmt_num(max(db, cb))} TL açık bakiye var.",
                })

    flagged = df_j[
        df_j["Description"].astype(str).str.lower().str.contains(
            r"iptal|hata|düzeltme|duzeltme|kkeg|ceza|mükerrer|mukerrer|error|void|penalty",
            regex=True,
        )
    ]
    if not flagged.empty:
        findings.append({
            "Severity" if lang == "EN" else "Risk": "Medium" if lang == "EN" else "Orta",
            "Type" if lang == "EN" else "Tür": "Flagged Descriptions / KKEG" if lang == "EN" else "Şüpheli Açıklama / KKEG",
            "Detail" if lang == "EN" else "Detay": f"{len(flagged)} lines contain correction/penalty/KKEG keywords." if lang == "EN" else f"{len(flagged)} satırda iptal/düzeltme/ceza/KKEG ifadesi bulundu.",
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
    rows = []
    for d in range(1, 10):
        cnt = digits.count(d)
        act_pct = round((cnt / total) * 100.0, 2)
        exp_pct = round(BENFORD_EXP[d], 2)
        rows.append({
            "Digit" if lang == "EN" else "Rakam": d,
            "Count" if lang == "EN" else "Adet": cnt,
            "Actual (%)" if lang == "EN" else "Gerçekleşen (%)": act_pct,
            "Expected (%)" if lang == "EN" else "Benford Beklenen (%)": exp_pct,
            "Diff (pp)" if lang == "EN" else "Sapma (yp)": round(act_pct - exp_pct, 2),
        })
    return pd.DataFrame(rows)


def build_cfo_response(
    question: str,
    lang: str,
    api_key: str,
    acc_summary: pd.DataFrame,
    anomalies_df: pd.DataFrame,
    ratios_df: pd.DataFrame,
    comp_df: pd.DataFrame,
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
        table_title = "Account Summary (Formatted)" if lang == "EN" else "Hesap Özeti (Ondalıklı)"
    elif any(k in q for k in ["anormal", "hata", "bulgu", "ters", "denetim", "risk", "anomal", "audit", "error"]):
        table = anomalies_df
        table_title = "Detected Ledger Anomalies" if lang == "EN" else "Saptanan Defter Anormallikleri"
    elif any(k in q for k in ["rasyo", "oran", "cari", "likidite", "alacak devir", "devir hızı", "ratio", "current", "turnover", "receivable"]):
        table = ratios_df
        table_title = "Financial Ratios & Receivables Turnover" if lang == "EN" else "Finansal Rasyolar & Alacak Devir Hızı"
    elif any(k in q for k in ["benford", "rakam", "digit"]):
        table = benford_df
        table_title = "Benford's Law First-Digit Check" if lang == "EN" else "Benford Yasası İlk Rakam Analizi"
    elif any(k in q for k in ["önceki", "onceki", "karşılaştır", "karsilastir", "24", "yıl", "yil", "year", "compare", "previous"]):
        table = comp_df.head(30)
        table_title = "Multi-Year / Period Comparison" if lang == "EN" else "Yıllar / Dönemler Arası Karşılaştırma"

    if api_key.strip():
        client = genai.Client(api_key=api_key.strip())
        prompt = (
            f"Respond in {'English' if lang == 'EN' else 'Turkish'}. "
            "Act as a senior audit partner and strategic CFO. Format all currency amounts as 1.234.567,89 TL.\n\n"
            f"Question: {question}\n"
            f"Ratios:\n{ratios_df.to_string(index=False) if not ratios_df.empty else 'N/A'}\n"
            f"Anomalies:\n{anomalies_df.to_string(index=False) if not anomalies_df.empty else 'N/A'}\n"
            f"Account Match:\n{acc_summary.to_string(index=False) if not acc_summary.empty else 'N/A'}\n"
            f"Balance Sheet:\n{bilanco_df.to_string(index=False) if not bilanco_df.empty else 'N/A'}\n"
            f"Income Statement:\n{gelir_df.to_string(index=False) if not gelir_df.empty else 'N/A'}"
        )
        ans = client.models.generate_content(model="gemini-3.5-flash-lite", contents=prompt).text or ""
        return {"text": ans, "table": table, "table_title": table_title}

    if not acc_summary.empty:
        lines = [
            f"- **{r['AccountCode']} — {r['AccountName']}**: "
            f"{'Debit' if lang == 'EN' else 'Borç'} **{fmt_num(r['TotalDebit'])} TL**, "
            f"{'Credit' if lang == 'EN' else 'Alacak'} **{fmt_num(r['TotalCredit'])} TL**, "
            f"{'Net' if lang == 'EN' else 'Net Bakiye'} **{fmt_num(r['NetBalance'])} TL**"
            for _, r in acc_summary.iterrows()
        ]
        prefix = "Matched accounts:\n\n" if lang == "EN" else "Eşleşen hesap verileri:\n\n"
        return {"text": prefix + "\n".join(lines), "table": table, "table_title": table_title}

    if any(k in q for k in ["anormal", "hata", "bulgu", "ters", "denetim", "risk", "anomal", "audit", "error"]):
        if anomalies_df.empty:
            txt = "No ledger anomalies detected." if lang == "EN" else "Defterlerde belirgin bir anormallik saptanmadı."
        else:
            sev_col = "Severity" if lang == "EN" else "Risk"
            typ_col = "Type" if lang == "EN" else "Tür"
            det_col = "Detail" if lang == "EN" else "Detay"
            items = [f"- **[{r[sev_col]}] {r[typ_col]}:** {r[det_col]}" for _, r in anomalies_df.iterrows()]
            txt = ("Detected anomalies:\n\n" if lang == "EN" else "Tespit edilen anormallikler:\n\n") + "\n".join(items)
        return {"text": txt, "table": table, "table_title": table_title}

    if any(k in q for k in ["rasyo", "oran", "cari", "likidite", "alacak devir", "devir hızı", "ratio", "current", "turnover", "receivable"]):
        if ratios_df.empty:
            txt = "Upload e-Defter files first to compute ratios." if lang == "EN" else "Rasyoları hesaplamak için önce e-Defter dosyası yükleyin."
        else:
            r_col, v_col, n_col = ("Ratio", "Value", "Note") if lang == "EN" else ("Oran", "Değer", "Not")
            items = [f"- **{r[r_col]}:** **{r[v_col]}** ({r[n_col]})" for _, r in ratios_df.iterrows()]
            txt = ("Key ratios & receivables turnover:\n\n" if lang == "EN" else "Finansal rasyolar ve alacak devir hızı:\n\n") + "\n".join(items)
        return {"text": txt, "table": table, "table_title": table_title}

    txt = (
        "Ask about an account code/name (e.g. `120`, `receivables` / `alıcılar`), `anomalies`, `ratios & receivables turnover`, or `year comparison`."
        if lang == "EN"
        else "Hesap kodu/adı (`120`, `alıcılar`), `anormallikler`, `alacak devir hızı ve cari oran` veya `önceki yıl ile karşılaştır` şeklinde sorabilirsin."
    )
    return {"text": txt, "table": table, "table_title": table_title}


def export_excel_bytes(
    summary_df: pd.DataFrame,
    mizan_df: pd.DataFrame,
    bilanco_df: pd.DataFrame,
    gelir_df: pd.DataFrame,
    ratios_df: pd.DataFrame,
    anomalies_df: pd.DataFrame,
    comp_df: pd.DataFrame,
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
        ("Monthly_Summary", summary_df),
        ("Trial_Balance", mizan_df),
        ("Balance_Sheet", bilanco_df),
        ("Income_Statement", gelir_df),
        ("Ratios", ratios_df),
        ("Anomalies", anomalies_df),
        ("Year_Comparison", comp_df),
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
