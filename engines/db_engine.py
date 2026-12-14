from __future__ import annotations

import hashlib
import io
import json
import re
import sqlite3
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any

import pandas as pd

MAX_MONTHS = 24


def _local_name(tag: str) -> str:
    if not tag:
        return ""
    if "}" in tag:
        tag = tag.split("}", 1)[1]
    if ":" in tag:
        tag = tag.split(":", 1)[1]
    return tag.strip().lower()


def _get_conn(db_path: str) -> sqlite3.Connection:
    clean_path = (db_path or "data/edefter_24ay.db").strip()
    Path(clean_path).parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(clean_path)
    conn.execute("PRAGMA journal_mode=WAL;")
    conn.execute("PRAGMA synchronous=NORMAL;")
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS journal_entries (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            file_hash TEXT,
            source_file TEXT,
            company_name TEXT,
            company_id TEXT,
            period_ym TEXT,
            period_y TEXT,
            entry_date TEXT,
            entry_no TEXT,
            account_code TEXT,
            account_name TEXT,
            main_code TEXT,
            main_name TEXT,
            description TEXT,
            debit REAL,
            credit REAL
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS company_profiles (
            company_key TEXT PRIMARY KEY,
            company_name TEXT,
            company_id TEXT,
            periods_json TEXT,
            total_lines INTEGER,
            updated_at TEXT
        )
        """
    )
    cols = [r[1] for r in conn.execute("PRAGMA table_info(journal_entries)").fetchall()]
    for c_name, c_def in [
        ("company_name", "TEXT DEFAULT ''"),
        ("company_id", "TEXT DEFAULT ''"),
        ("main_code", "TEXT DEFAULT ''"),
        ("main_name", "TEXT DEFAULT ''"),
    ]:
        if c_name not in cols:
            conn.execute(f"ALTER TABLE journal_entries ADD COLUMN {c_name} {c_def}")

    conn.execute("CREATE INDEX IF NOT EXISTS idx_je_acc ON journal_entries(account_code)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_je_main ON journal_entries(main_code)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_je_ym ON journal_entries(period_ym)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_je_y ON journal_entries(period_y)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_je_eno ON journal_entries(entry_no)")
    conn.commit()
    return conn


def _parse_amount(val: Any) -> float:
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val) if pd.notna(val) else 0.0
    s = re.sub(r"[^\d,.-]", "", str(val).strip())
    if not s or s in ("-", ".", ","):
        return 0.0
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".") if s.rfind(",") > s.rfind(".") else s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


def _normalize_date_and_period(raw_date: str, fallback_ym: str, file_name: str) -> tuple[str, str, str]:
    for cand in (raw_date or "", fallback_ym or "", file_name or ""):
        s = str(cand).strip()
        m_iso = re.search(r"(\d{4})[-./](\d{1,2})[-./](\d{1,2})", s)
        if m_iso:
            y, m, day = m_iso.group(1), m_iso.group(2).zfill(2), m_iso.group(3).zfill(2)
            if 1 <= int(m) <= 12:
                return f"{y}-{m}-{day}", f"{y}-{m}", y

        m_tr = re.search(r"(\d{1,2})[./-](\d{1,2})[./-](\d{4})", s)
        if m_tr:
            day, m, y = m_tr.group(1).zfill(2), m_tr.group(2).zfill(2), m_tr.group(3)
            if 1 <= int(m) <= 12:
                return f"{y}-{m}-{day}", f"{y}-{m}", y

        m_ym = re.search(r"(20\d{2})[-_]?(\d{2})", s)
        if m_ym:
            y, m = m_ym.group(1), m_ym.group(2)
            if 1 <= int(m) <= 12:
                return f"{y}-{m}-01", f"{y}-{m}", y

    return (raw_date or "")[:10], "Bilinmiyor", "Bilinmiyor"


def _extract_main3(code: str) -> str:
    digits = re.sub(r"\D", "", code or "")
    return digits[:3] if len(digits) >= 3 else digits


def _parse_xml_streaming(
    raw_bytes: bytes,
    file_name: str,
    file_hash: str,
    conn: sqlite3.Connection,
    existing_periods: set[str],
) -> tuple[int, bool]:
    """
    iterparse ile XML'i parça parça okur, işlenen her entryHeader'ı bellekten temizler (elem.clear())
    ve 5.000 satırlık paketler halinde doğrudan SQLite'a yazar. RAM şişmesini önler.
    """
    comp_name = ""
    comp_id = ""
    doc_ym = ""

    m_vkn = re.match(r"^(\d{10,11})[-_]", file_name.split("/")[-1])
    if m_vkn:
        comp_id = m_vkn.group(1)

    batch: list[tuple[Any, ...]] = []
    added_count = 0
    limit_hit = False

    stream = io.BytesIO(raw_bytes)
    context = ET.iterparse(stream, events=("end",))

    for _, elem in context:
        tag = _local_name(elem.tag)
        txt = (elem.text or "").strip()

        if tag == "organizationidentifier" and txt and not comp_name:
            if not re.fullmatch(r"[\d\s-]+", txt):
                comp_name = txt
            elif not comp_id:
                comp_id = txt
        elif tag in ("entityname", "partyname", "registrationname", "businessname", "companyname") and txt and not comp_name:
            comp_name = txt
        elif tag == "identifier" and txt and not comp_id and re.search(r"\d{5,}", txt):
            comp_id = txt
        elif tag in ("periodcoveredstart", "fiscalyearstart") and len(txt) >= 7 and not doc_ym:
            doc_ym = txt[:7]

        elif tag in ("entryheader", "journalentry", "entry"):
            eff_comp = comp_name or file_name.split("/")[-1].rsplit(".", 1)[0] or "e-Defter İşletmesi"
            eff_id = comp_id or "-"

            entry_no = ""
            entry_date = ""
            header_desc = ""
            details: list[ET.Element] = []

            for child in list(elem):
                ctag = _local_name(child.tag)
                ctxt = (child.text or "").strip()
                if ctag in ("entrynumber", "entrynumbercounter", "journalnumber") and ctxt and not entry_no:
                    entry_no = ctxt
                elif ctag in ("entereddate", "postingdate", "issuedate", "date") and ctxt and not entry_date:
                    entry_date = ctxt
                elif ctag in ("entrycomment", "description", "comment") and ctxt and not header_desc:
                    header_desc = ctxt
                elif ctag in ("entrydetail", "lineitem", "detail"):
                    details.append(child)

            iso_date, ym, _ = _normalize_date_and_period(entry_date, doc_ym, file_name)

            for det in details:
                acc_main, acc_sub = "", ""
                acc_main_name, acc_sub_name = "", ""
                dc = ""
                amt = 0.0
                debit_val = 0.0
                credit_val = 0.0
                line_desc = ""
                det_date = iso_date

                for ch in det.iter():
                    dtag = _local_name(ch.tag)
                    dtxt = (ch.text or "").strip()
                    if not dtxt:
                        continue
                    if dtag in ("accountmainid", "mainaccountcode", "accountid") and not acc_main:
                        acc_main = dtxt
                    elif dtag in ("accountsubid", "subaccountcode", "accountcode") and not acc_sub:
                        acc_sub = dtxt
                    elif dtag in ("accountmaindescription", "mainaccountname") and not acc_main_name:
                        acc_main_name = dtxt
                    elif dtag in ("accountsubdescription", "subaccountname", "accountname") and not acc_sub_name:
                        acc_sub_name = dtxt
                    elif dtag in ("debitcreditcode", "drcr", "side") and not dc:
                        dc = dtxt.upper()
                    elif dtag in ("debitamount", "borc", "borç"):
                        debit_val += _parse_amount(dtxt)
                    elif dtag in ("creditamount", "alacak"):
                        credit_val += _parse_amount(dtxt)
                    elif dtag == "amount":
                        amt = _parse_amount(dtxt)
                    elif dtag in ("detailcomment", "lineexplanation") and not line_desc:
                        line_desc = dtxt
                    elif dtag == "postingdate" and not det_date:
                        det_date = dtxt

                d_iso, d_ym, d_yr = _normalize_date_and_period(det_date, ym if ym != "Bilinmiyor" else doc_ym, file_name)
                if d_ym not in existing_periods and len(existing_periods) >= MAX_MONTHS:
                    limit_hit = True
                    continue
                if d_ym and d_ym != "Bilinmiyor":
                    existing_periods.add(d_ym)

                full_code = acc_sub or acc_main
                full_name = acc_sub_name or acc_main_name
                main_code = _extract_main3(acc_main or full_code)
                main_name = acc_main_name or full_name
                desc = line_desc or header_desc

                if debit_val > 0 or credit_val > 0:
                    debit = round(debit_val, 2)
                    credit = round(credit_val, 2)
                else:
                    debit = round(amt, 2) if dc in ("D", "DEBIT", "B", "BORC", "BORÇ") else 0.0
                    credit = round(amt, 2) if dc in ("C", "CREDIT", "A", "ALACAK") else 0.0

                if full_code or debit != 0.0 or credit != 0.0:
                    batch.append((
                        file_hash,
                        file_name,
                        eff_comp,
                        eff_id,
                        d_ym,
                        d_yr,
                        d_iso,
                        entry_no,
                        full_code,
                        full_name,
                        main_code,
                        main_name,
                        desc,
                        debit,
                        credit,
                    ))

            # İşlenen fiş düğümünü RAM'den hemen serbest bırak
            elem.clear()

            if len(batch) >= 5000:
                conn.executemany(
                    """
                    INSERT INTO journal_entries
                    (file_hash, source_file, company_name, company_id, period_ym, period_y,
                     entry_date, entry_no, account_code, account_name, main_code, main_name,
                     description, debit, credit)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    batch,
                )
                added_count += len(batch)
                batch.clear()

    if batch:
        conn.executemany(
            """
            INSERT INTO journal_entries
            (file_hash, source_file, company_name, company_id, period_ym, period_y,
             entry_date, entry_no, account_code, account_name, main_code, main_name,
             description, debit, credit)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            batch,
        )
        added_count += len(batch)
        batch.clear()

    return added_count, limit_hit


def _refresh_company_profile(conn: sqlite3.Connection) -> None:
    cur = conn.execute(
        """
        SELECT
            COALESCE(NULLIF(TRIM(company_name), ''), 'e-Defter İşletmesi') AS cname,
            COALESCE(NULLIF(TRIM(company_id), ''), '-') AS cid,
            COUNT(*) AS cnt
        FROM journal_entries
        GROUP BY cname, cid
        ORDER BY cnt DESC
        LIMIT 1
        """
    ).fetchone()
    if not cur:
        conn.execute("DELETE FROM company_profiles")
        return

    cname, cid, cnt = cur[0], cur[1], int(cur[2])
    periods = [
        r[0]
        for r in conn.execute(
            "SELECT DISTINCT period_ym FROM journal_entries WHERE period_ym IS NOT NULL AND period_ym != '' ORDER BY period_ym"
        ).fetchall()
    ]
    conn.execute("DELETE FROM company_profiles")
    conn.execute(
        """
        INSERT INTO company_profiles (company_key, company_name, company_id, periods_json, total_lines, updated_at)
        VALUES ('ACTIVE', ?, ?, ?, ?, datetime('now'))
        """,
        (cname, cid, json.dumps(periods, ensure_ascii=False), cnt),
    )


def get_company_card(db_path: str) -> dict[str, Any]:
    conn = _get_conn(db_path)
    has_lines = conn.execute("SELECT COUNT(1) FROM journal_entries").fetchone()[0]
    if not has_lines:
        conn.execute("DELETE FROM company_profiles")
        conn.commit()
        conn.close()
        return {"company_name": "", "company_id": "", "periods": [], "years": [], "total_lines": 0, "updated_at": ""}

    row = conn.execute(
        "SELECT company_name, company_id, periods_json, total_lines, updated_at FROM company_profiles WHERE company_key = 'ACTIVE'"
    ).fetchone()
    if not row:
        _refresh_company_profile(conn)
        conn.commit()
        row = conn.execute(
            "SELECT company_name, company_id, periods_json, total_lines, updated_at FROM company_profiles WHERE company_key = 'ACTIVE'"
        ).fetchone()
    conn.close()

    if not row:
        return {"company_name": "", "company_id": "", "periods": [], "years": [], "total_lines": 0, "updated_at": ""}

    periods = json.loads(row[2] or "[]")
    years = sorted({p[:4] for p in periods if len(p) >= 4 and p[:4].isdigit()})
    return {
        "company_name": row[0],
        "company_id": row[1],
        "periods": periods,
        "years": years,
        "total_lines": int(row[3] or 0),
        "updated_at": row[4] or "",
    }


def ingest_files(uploaded_files: list[Any] | None, db_path: str) -> dict[str, Any]:
    if not uploaded_files:
        return {"added_rows": 0, "skipped_files": 0, "errors": []}

    conn = _get_conn(db_path)
    added = 0
    skipped = 0
    errors: list[str] = []

    existing_periods = {
        r[0]
        for r in conn.execute(
            "SELECT DISTINCT period_ym FROM journal_entries WHERE period_ym IS NOT NULL AND period_ym != ''"
        ).fetchall()
    }

    def process_blob(fname: str, blob: bytes) -> None:
        nonlocal added, skipped
        low = fname.lower()
        if low.endswith(".zip"):
            try:
                with zipfile.ZipFile(io.BytesIO(blob)) as zf:
                    for info in zf.infolist():
                        if not info.is_dir():
                            data = zf.read(info.filename)
                            process_blob(f"{fname}/{info.filename}", data)
                            del data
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
            cnt, lim = _parse_xml_streaming(blob, fname, fhash, conn, existing_periods)
            added += cnt
            if cnt == 0 and not lim:
                errors.append(f"Satır bulunamadı ({fname}): XML içinde yevmiye/hesap satırı okunamadı.")
            if lim:
                errors.append(f"Maksimum {MAX_MONTHS} aylık sınır nedeniyle fazla dönem satırları atlandı ({fname}).")
        except Exception as exc:
            errors.append(f"XML error ({fname}): {exc}")

    for uf in uploaded_files:
        raw = uf.getvalue()
        process_blob(uf.name, raw)
        del raw

    _refresh_company_profile(conn)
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
            CASE
                WHEN LENGTH(TRIM(main_code)) >= 3 THEN TRIM(main_code)
                ELSE SUBSTR(REPLACE(REPLACE(REPLACE(TRIM(account_code), '.', ''), ' ', ''), '-', ''), 1, 3)
            END AS MainCode,
            COALESCE(NULLIF(TRIM(main_name), ''), TRIM(account_name), '') AS MainName,
            account_code AS AccountCode, COALESCE(TRIM(account_name), '') AS AccountName,
            description AS Description, debit AS Debit, credit AS Credit,
            ROUND(debit - credit, 2) AS Net
        FROM journal_entries
        WHERE {' AND '.join(clauses)}
        ORDER BY period_ym, entry_date, id
        """,
        conn,
        params=params,
    )
    conn.close()
    return df


def query_by_entry_no(
    db_path: str,
    entry_no_input: str,
    year_filter: str = "ALL",
    period_filter: str = "ALL",
) -> pd.DataFrame:
    raw = (entry_no_input or "").strip()
    if not raw:
        return pd.DataFrame()

    tokens = [t.strip() for t in re.split(r"[,\s;]+", raw) if t.strip()]
    if not tokens:
        return pd.DataFrame()

    conn = _get_conn(db_path)
    or_parts = []
    params: list[Any] = []
    for tok in tokens:
        if tok.isdigit():
            or_parts.append("(TRIM(entry_no) = ? OR CAST(TRIM(entry_no) AS INTEGER) = ?)")
            params.extend([tok, int(tok)])
        else:
            or_parts.append("TRIM(entry_no) LIKE ?")
            params.append(f"%{tok}%")

    clauses = [f"({' OR '.join(or_parts)})"]
    if year_filter and year_filter != "ALL":
        clauses.append("period_y = ?")
        params.append(year_filter)
    if period_filter and period_filter != "ALL":
        clauses.append("period_ym = ?")
        params.append(period_filter)

    df = pd.read_sql_query(
        f"""
        SELECT
            period_ym AS Period,
            entry_date AS Date,
            entry_no AS EntryNo,
            account_code AS AccountCode,
            account_name AS AccountName,
            description AS Description,
            debit AS Debit,
            credit AS Credit,
            ROUND(debit - credit, 2) AS Net
        FROM journal_entries
        WHERE {' AND '.join(clauses)}
        ORDER BY period_ym, entry_date, id
        LIMIT 1000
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
    raw = (query or "").strip()
    if not raw:
        return pd.DataFrame(), pd.DataFrame()

    conn = _get_conn(db_path)
    low = raw.lower()

    dotted_codes = re.findall(r"\b\d{2,3}(?:[.\s-]\d{1,6})+\b", raw)
    plain_codes = re.findall(r"\b\d{2,6}\b", raw)
    codes = list(dict.fromkeys(dotted_codes + plain_codes))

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
        code_parts = []
        for c in codes:
            clean_digits = re.sub(r"\D", "", c)
            code_parts.append(
                "(TRIM(account_code) LIKE ? OR REPLACE(REPLACE(REPLACE(account_code, '.', ''), ' ', ''), '-', '') LIKE ?)"
            )
            params.extend([f"{c}%", f"{clean_digits}%"])
        clauses.append("(" + " OR ".join(code_parts) + ")")

    ignore_words = {
        "hesap", "kodları", "kodlari", "getir", "göster", "goster", "bakiye", "bakiyesi", "nedir",
        "account", "code", "show", "balance", "what", "the", "and", "ve", "ile", "vs",
    }
    words = [w for w in re.findall(r"[a-zA-ZçğıöşüÇĞİÖŞÜ0-9]{2,}", low) if w not in ignore_words]
    if not clauses and words:
        parts = []
        for w in words[:4]:
            parts.append("(LOWER(account_name) LIKE ? OR LOWER(main_name) LIKE ? OR LOWER(description) LIKE ?)")
            params.extend([f"%{w}%", f"%{w}%", f"%{w}%"])
        clauses.append("(" + " OR ".join(parts) + ")")

    if not clauses:
        conn.close()
        return pd.DataFrame(), pd.DataFrame()

    where_sql = " AND ".join(clauses) + extra_sql
    summary_df = pd.read_sql_query(
        f"""
        SELECT
            period_y AS Year,
            period_ym AS Period,
            CASE
                WHEN LENGTH(TRIM(main_code)) >= 3 THEN TRIM(main_code)
                ELSE SUBSTR(REPLACE(REPLACE(REPLACE(TRIM(account_code), '.', ''), ' ', ''), '-', ''), 1, 3)
            END AS MainCode,
            account_code AS AccountCode,
            MAX(COALESCE(account_name, '')) AS AccountName,
            COUNT(*) AS TxCount,
            ROUND(SUM(debit), 2) AS TotalDebit,
            ROUND(SUM(credit), 2) AS TotalCredit,
            ROUND(SUM(debit) - SUM(credit), 2) AS NetBalance
        FROM journal_entries
        WHERE {where_sql}
        GROUP BY period_y, period_ym, MainCode, account_code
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
        ORDER BY period_ym, entry_date, id
        LIMIT 500
        """,
        conn,
        params=params + extra_params,
    )
    conn.close()
    return summary_df, detail_df


def compare_years_and_months(db_path: str) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    conn = _get_conn(db_path)
    df = pd.read_sql_query(
        """
        SELECT
            period_y AS Year,
            period_ym AS Period,
            CASE
                WHEN LENGTH(TRIM(main_code)) >= 3 THEN TRIM(main_code)
                ELSE SUBSTR(REPLACE(REPLACE(REPLACE(TRIM(account_code), '.', ''), ' ', ''), '-', ''), 1, 3)
            END AS MainAccount,
            MAX(COALESCE(NULLIF(TRIM(main_name), ''), TRIM(account_name), '')) AS MainName,
            account_code AS SubAccount,
            MAX(COALESCE(account_name, '')) AS SubName,
            ROUND(SUM(debit) - SUM(credit), 2) AS NetBalance
        FROM journal_entries
        WHERE LENGTH(
            CASE
                WHEN LENGTH(TRIM(main_code)) >= 3 THEN TRIM(main_code)
                ELSE SUBSTR(REPLACE(REPLACE(REPLACE(TRIM(account_code), '.', ''), ' ', ''), '-', ''), 1, 3)
            END
        ) >= 3
        GROUP BY period_y, period_ym, MainAccount, account_code
        ORDER BY period_ym, account_code
        """,
        conn,
    )
    conn.close()
    if df.empty:
        return pd.DataFrame(), pd.DataFrame(), pd.DataFrame()

    df["MainName"] = df["MainName"].fillna("").astype(str)
    df["SubName"] = df["SubName"].fillna("").astype(str)

    yr_main = df.pivot_table(
        index=["MainAccount", "MainName"],
        columns="Year",
        values="NetBalance",
        aggfunc="sum",
        fill_value=0.0,
        dropna=False,
    ).reset_index()
    yrs = sorted([c for c in yr_main.columns if c not in ("MainAccount", "MainName")])
    if len(yrs) >= 2:
        y_prev, y_curr = yrs[-2], yrs[-1]
        yr_main[f"Fark ({y_curr}-{y_prev})"] = (yr_main[y_curr] - yr_main[y_prev]).round(2)
        yr_main["Değişim (%)"] = yr_main.apply(
            lambda r: round(((r[y_curr] - r[y_prev]) / abs(r[y_prev])) * 100.0, 2) if abs(r[y_prev]) > 0.001 else 0.0,
            axis=1,
        )

    yr_sub = df.pivot_table(
        index=["MainAccount", "SubAccount", "SubName"],
        columns="Year",
        values="NetBalance",
        aggfunc="sum",
        fill_value=0.0,
        dropna=False,
    ).reset_index()
    yrs_s = sorted([c for c in yr_sub.columns if c not in ("MainAccount", "SubAccount", "SubName")])
    if len(yrs_s) >= 2:
        y1, y2 = yrs_s[-2], yrs_s[-1]
        yr_sub[f"Fark ({y2}-{y1})"] = (yr_sub[y2] - yr_sub[y1]).round(2)
        yr_sub["Değişim (%)"] = yr_sub.apply(
            lambda r: round(((r[y2] - r[y1]) / abs(r[y1])) * 100.0, 2) if abs(r[y1]) > 0.001 else 0.0,
            axis=1,
        )

    mo_piv = df.pivot_table(
        index=["MainAccount", "MainName"],
        columns="Period",
        values="NetBalance",
        aggfunc="sum",
        fill_value=0.0,
        dropna=False,
    ).reset_index()

    return yr_main, yr_sub, mo_piv


def clear_db(db_path: str) -> None:
    conn = _get_conn(db_path)
    conn.execute("DELETE FROM journal_entries")
    conn.execute("DELETE FROM company_profiles")
    conn.commit()
    conn.close()
