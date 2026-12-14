from __future__ import annotations

import hashlib
import io
import re
import sqlite3
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any

import pandas as pd


def _get_conn(db_path: str) -> sqlite3.Connection:
    Path(db_path).parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(db_path)
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS journal_entries (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            file_hash TEXT,
            source_file TEXT,
            period_ym TEXT,
            period_y TEXT,
            entry_date TEXT,
            entry_no TEXT,
            account_code TEXT,
            account_name TEXT,
            description TEXT,
            debit REAL,
            credit REAL
        )
        """
    )
    conn.execute("CREATE INDEX IF NOT EXISTS idx_je_acc ON journal_entries(account_code)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_je_ym ON journal_entries(period_ym)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_je_y ON journal_entries(period_y)")
    conn.commit()
    return conn


def _parse_amount(val: Any) -> float:
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val) if pd.notna(val) else 0.0
    s = re.sub(r"[^\d,.-]", "", str(val).strip())
    if not s:
        return 0.0
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".") if s.rfind(",") > s.rfind(".") else s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


def _normalize_date_and_period(raw_date: str, file_name: str) -> tuple[str, str, str]:
    d = (raw_date or "").strip()
    m_iso = re.search(r"(\d{4})[-./](\d{1,2})[-./](\d{1,2})", d)
    if m_iso:
        y, m, day = m_iso.group(1), m_iso.group(2).zfill(2), m_iso.group(3).zfill(2)
        return f"{y}-{m}-{day}", f"{y}-{m}", y

    m_tr = re.search(r"(\d{1,2})[./-](\d{1,2})[./-](\d{4})", d)
    if m_tr:
        day, m, y = m_tr.group(1).zfill(2), m_tr.group(2).zfill(2), m_tr.group(3)
        return f"{y}-{m}-{day}", f"{y}-{m}", y

    # Dosya adından YYYYMM veya YYYY-MM yakalama yedeği
    m_fn = re.search(r"(20\d{2})[-_]?(\d{2})", file_name)
    if m_fn:
        y, m = m_fn.group(1), m_fn.group(2)
        return f"{y}-{m}-01", f"{y}-{m}", y

    return d[:10], "Bilinmiyor", "Bilinmiyor"


def _parse_xml(raw_bytes: bytes, file_name: str, file_hash: str) -> list[tuple[Any, ...]]:
    root = ET.fromstring(raw_bytes)
    rows: list[tuple[Any, ...]] = []

    for header in root.iter():
        if header.tag.split("}")[-1].lower() != "entryheader":
            continue

        entry_no = ""
        entry_date = ""
        header_desc = ""
        details: list[ET.Element] = []

        for elem in header.iter():
            tag = elem.tag.split("}")[-1].lower()
            txt = (elem.text or "").strip()
            if tag in ("entrynumber", "entrynumbercounter") and txt and not entry_no:
                entry_no = txt
            elif tag in ("entereddate", "postingdate", "issuedate", "date") and txt and not entry_date:
                entry_date = txt
            elif tag in ("entrycomment", "description") and txt and not header_desc:
                header_desc = txt
            elif tag == "entrydetail":
                details.append(elem)

        iso_date, ym, yr = _normalize_date_and_period(entry_date, file_name)

        for det in details:
            acc_main, acc_sub = "", ""
            acc_main_name, acc_sub_name = "", ""
            dc = ""
            amt = 0.0
            line_desc = ""

            for ch in det.iter():
                tag = ch.tag.split("}")[-1].lower()
                txt = (ch.text or "").strip()
                if tag == "accountmainid" and txt:
                    acc_main = txt
                elif tag == "accountsubid" and txt:
                    acc_sub = txt
                elif tag == "accountmaindescription" and txt:
                    acc_main_name = txt
                elif tag == "accountsubdescription" and txt:
                    acc_sub_name = txt
                elif tag in ("debitcreditcode", "drcr", "side") and txt:
                    dc = txt.upper()
                elif tag in ("amount", "debitamount", "creditamount") and txt:
                    val = _parse_amount(txt)
                    if tag == "debitamount" and val > 0:
                        dc = "D"
                        amt = val
                    elif tag == "creditamount" and val > 0:
                        dc = "C"
                        amt = val
                    elif val != 0:
                        amt = val
                elif tag in ("detailcomment", "lineexplanation", "description") and txt and not line_desc:
                    line_desc = txt

            code = acc_sub or acc_main
            name = acc_sub_name or acc_main_name
            desc = line_desc or header_desc
            debit = round(amt, 2) if dc in ("D", "DEBIT", "B", "BORC", "BORÇ") else 0.0
            credit = round(amt, 2) if dc in ("C", "CREDIT", "A", "ALACAK") else 0.0

            if code or debit != 0.0 or credit != 0.0:
                rows.append((file_hash, file_name, ym, yr, iso_date, entry_no, code, name, desc, debit, credit))

    return rows


def ingest_files(uploaded_files: list[Any] | None, db_path: str) -> dict[str, Any]:
    if not uploaded_files:
        return {"added_rows": 0, "skipped_files": 0, "errors": []}

    conn = _get_conn(db_path)
    added = 0
    skipped = 0
    errors: list[str] = []

    def process_blob(fname: str, blob: bytes) -> None:
        nonlocal added, skipped
        low = fname.lower()
        if low.endswith(".zip"):
            try:
                with zipfile.ZipFile(io.BytesIO(blob)) as zf:
                    for info in zf.infolist():
                        if not info.is_dir():
                            process_blob(f"{fname}/{info.filename}", zf.read(info.filename))
            except Exception as exc:
                errors.append(f"ZIP error ({fname}): {exc}")
            return

        if not low.endswith(".xml"):
            return

        fhash = hashlib.sha256(blob).hexdigest()[:24]
        if conn.execute("SELECT 1 FROM journal_entries WHERE file_hash = ? LIMIT 1", (fhash,)).fetchone():
            skipped += 1
            return

        try:
            rows = _parse_xml(blob, fname, fhash)
            if rows:
                conn.executemany(
                    """
                    INSERT INTO journal_entries
                    (file_hash, source_file, period_ym, period_y, entry_date, entry_no, account_code, account_name, description, debit, credit)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    rows,
                )
                added += len(rows)
        except Exception as exc:
            errors.append(f"XML error ({fname}): {exc}")

    for uf in uploaded_files:
        process_blob(uf.name, uf.getvalue())

    conn.commit()
    conn.close()
    return {"added_rows": added, "skipped_files": skipped, "errors": errors}


def get_monthly_summary(db_path: str) -> pd.DataFrame:
    conn = _get_conn(db_path)
    df = pd.read_sql_query(
        """
        SELECT
            period_ym AS Period,
            period_y AS Year,
            COUNT(DISTINCT source_file) AS Files,
            COUNT(DISTINCT entry_no) AS Entries,
            COUNT(*) AS Lines,
            ROUND(SUM(debit), 2) AS TotalDebit,
            ROUND(SUM(credit), 2) AS TotalCredit,
            ROUND(SUM(debit) - SUM(credit), 2) AS Diff
        FROM journal_entries
        GROUP BY period_ym, period_y
        ORDER BY period_ym
        """,
        conn,
    )
    conn.close()
    return df


def load_journal(db_path: str, year_filter: str = "ALL", period_filter: str = "ALL") -> pd.DataFrame:
    conn = _get_conn(db_path)
    clauses = ["1=1"]
    params: list[Any] = []

    if year_filter and year_filter != "ALL":
        clauses.append("period_y = ?")
        params.append(year_filter)
    if period_filter and period_filter != "ALL":
        clauses.append("period_ym = ?")
        params.append(period_filter)

    df = pd.read_sql_query(
        f"""
        SELECT
            period_ym AS Period, period_y AS Year, entry_date AS Date, entry_no AS EntryNo,
            account_code AS AccountCode, account_name AS AccountName, description AS Description,
            debit AS Debit, credit AS Credit, ROUND(debit - credit, 2) AS Net
        FROM journal_entries
        WHERE {' AND '.join(clauses)}
        ORDER BY period_ym, entry_date, CAST(entry_no AS INTEGER), id
        """,
        conn,
        params=params,
    )
    conn.close()
    return df


def query_account_or_text(
    db_path: str,
    query: str,
    year_filter: str = "ALL",
    period_filter: str = "ALL",
) -> tuple[pd.DataFrame, pd.DataFrame]:
    conn = _get_conn(db_path)
    codes = re.findall(r"\b\d{2,6}\b", query or "")
    low = (query or "").lower()

    alias_map = {
        "alıcı": "120", "alici": "120", "müşteri": "120", "musteri": "120", "receivable": "120", "customer": "120",
        "satıcı": "320", "satici": "320", "tedarikçi": "320", "tedarikci": "320", "payable": "320", "supplier": "320",
        "kasa": "100", "cash": "100", "banka": "102", "bank": "102",
        "stok": "153", "inventory": "153", "kdv": "191", "vat": "191",
        "genel yönetim": "770", "admin": "770", "satış": "60", "sales": "60", "revenue": "60",
    }
    for kw, c in alias_map.items():
        if kw in low and c not in codes:
            codes.append(c)

    clauses: list[str] = []
    params: list[Any] = []
    extra_sql = ""
    extra_params: list[Any] = []

    if year_filter and year_filter != "ALL":
        extra_sql += " AND period_y = ?"
        extra_params.append(year_filter)
    if period_filter and period_filter != "ALL":
        extra_sql += " AND period_ym = ?"
        extra_params.append(period_filter)

    if codes:
        clauses.append("(" + " OR ".join(["REPLACE(REPLACE(REPLACE(account_code, '.', ''), ' ', ''), '-', '') LIKE ?" for _ in codes]) + ")")
        params.extend([f"{re.sub(r'\\D', '', c)}%" for c in codes])

    ignore_words = {
        "hesap", "kodları", "kodlari", "getir", "göster", "goster", "bakiye", "bakiyesi", "nedir",
        "account", "code", "show", "balance", "what", "the", "and", "ve", "ile", "vs",
    }
    words = [w for w in re.findall(r"[a-zA-ZçğıöşüÇĞİÖŞÜ0-9]{3,}", low) if w not in ignore_words]
    if not clauses and words:
        parts = []
        for w in words[:4]:
            parts.append("(LOWER(account_name) LIKE ? OR LOWER(description) LIKE ?)")
            params.extend([f"%{w}%", f"%{w}%"])
        clauses.append("(" + " OR ".join(parts) + ")")

    if not clauses:
        conn.close()
        return pd.DataFrame(), pd.DataFrame()

    where_sql = " AND ".join(clauses) + extra_sql
    summary_df = pd.read_sql_query(
        f"""
        SELECT
            period_ym AS Period,
            account_code AS AccountCode,
            MAX(account_name) AS AccountName,
            COUNT(*) AS TxCount,
            ROUND(SUM(debit), 2) AS TotalDebit,
            ROUND(SUM(credit), 2) AS TotalCredit,
            ROUND(SUM(debit) - SUM(credit), 2) AS NetBalance
        FROM journal_entries
        WHERE {where_sql}
        GROUP BY period_ym, account_code
        ORDER BY period_ym, account_code
        """,
        conn,
        params=params + extra_params,
    )
    detail_df = pd.read_sql_query(
        f"""
        SELECT
            period_ym AS Period, entry_date AS Date, entry_no AS EntryNo,
            account_code AS AccountCode, account_name AS AccountName, description AS Description,
            debit AS Debit, credit AS Credit, ROUND(debit - credit, 2) AS Net
        FROM journal_entries
        WHERE {where_sql}
        ORDER BY period_ym, entry_date, CAST(entry_no AS INTEGER), id
        LIMIT 250
        """,
        conn,
        params=params + extra_params,
    )
    conn.close()
    return summary_df, detail_df


def compare_years_and_months(db_path: str) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    1) Yıl bazında (Year) ana hesap karşılaştırması
    2) Yıl içindeki her ayı (Period: YYYY-MM) ayrı kolon/satır olarak kıyaslayan dönem tablosu
    """
    conn = _get_conn(db_path)
    df = pd.read_sql_query(
        """
        SELECT
            period_y AS Year,
            period_ym AS Period,
            SUBSTR(REPLACE(REPLACE(REPLACE(TRIM(account_code), '.', ''), ' ', ''), '-', ''), 1, 3) AS MainAccount,
            MAX(account_name) AS AccountName,
            ROUND(SUM(debit) - SUM(credit), 2) AS NetBalance
        FROM journal_entries
        WHERE LENGTH(REPLACE(REPLACE(REPLACE(TRIM(account_code), '.', ''), ' ', ''), '-', '')) >= 3
        GROUP BY period_y, period_ym, MainAccount
        ORDER BY period_ym, MainAccount
        """,
        conn,
    )
    conn.close()
    if df.empty:
        return pd.DataFrame(), pd.DataFrame()

    yr_piv = df.pivot_table(
        index=["MainAccount", "AccountName"],
        columns="Year",
        values="NetBalance",
        aggfunc="sum",
        fill_value=0.0,
    ).reset_index()
    yrs = sorted([c for c in yr_piv.columns if c not in ("MainAccount", "AccountName")])
    if len(yrs) >= 2:
        yr_piv[f"Delta_{yrs[-1]}_{yrs[-2]}"] = (yr_piv[yrs[-1]] - yr_piv[yrs[-2]]).round(2)

    mo_piv = df.pivot_table(
        index=["MainAccount", "AccountName"],
        columns="Period",
        values="NetBalance",
        aggfunc="sum",
        fill_value=0.0,
    ).reset_index()

    return yr_piv, mo_piv


def clear_db(db_path: str) -> None:
    conn = _get_conn(db_path)
    conn.execute("DELETE FROM journal_entries")
    conn.commit()
    conn.close()
