# -*- coding: utf-8 -*-
"""
資料輸入處理
============
負責把三種輸入模式（上傳xlsx／貼上文字／手動輸入）統一轉換成
標準欄位的 DataFrame，供畫面上的可編輯表格使用。

三種模式的原始資料欄位可能跟標準欄位對不上（例如廠商網站複製出來的
欄位順序不同、有些欄位甚至沒有），所以流程是：

    原始資料（欄位不明） -> 欄位對應（使用者指定哪一欄對應到哪個標準欄位）
    -> 標準化 DataFrame（給可編輯表格使用）

手動輸入模式因為本來就是標準欄位的空白表格，不需要欄位對應這一步。
"""

import io
import re
from datetime import datetime

import pandas as pd
import openpyxl

from procurement.config import TARGET_COLUMNS, NUMERIC_COLUMNS
from procurement import importers as importers


def empty_manual_df(n_rows: int = 5) -> pd.DataFrame:
    """手動輸入模式：回傳一份空白的標準欄位表格"""
    df = pd.DataFrame([[None] * len(TARGET_COLUMNS) for _ in range(n_rows)], columns=TARGET_COLUMNS)
    return df


def _load_grid_rows(uploaded_file):
    """把上傳檔案（不論.xlsx或.xls）讀成統一的『原始表格』(list of tuple)，供後續辨識/解析使用"""
    filename = getattr(uploaded_file, "name", "") or ""
    data = uploaded_file.getvalue()

    if filename.lower().endswith(".xls"):
        # 舊版 .xls 格式，要用 xlrd 引擎讀（openpyxl 不支援 .xls）
        df_raw = pd.read_excel(io.BytesIO(data), header=None, engine="xlrd")
        rows = []
        for r in df_raw.itertuples(index=False, name=None):
            rows.append(tuple(None if (isinstance(c, float) and pd.isna(c)) else c for c in r))
    else:
        wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
        rows = list(wb.active.iter_rows(values_only=True))

    return rows, filename


def parse_dat_upload(uploaded_file) -> dict:
    """
    讀取 .DAT 檔（Tab 分隔）：第1欄是模式代碼（不讀取），第2欄 ISBN/EAN，
    第3欄空白，第4欄價格，第5欄數量（例如 +0002）。回傳格式同 read_excel_upload。
    """
    filename = getattr(uploaded_file, "name", "") or ""
    raw = uploaded_file.getvalue()
    for enc in ("utf-8-sig", "cp950", "shift_jis", "latin-1"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    records, skipped = [], 0
    for line in text.splitlines():
        if not line.strip():
            continue
        parts = line.split("\t")
        try:
            barcode = _clean_barcode(parts[1])
            price = float(parts[3].strip()) if len(parts) > 3 and parts[3].strip() else None
            qty = int(parts[4].strip().replace("+", "")) if len(parts) > 4 and parts[4].strip() else None
        except (ValueError, IndexError):
            skipped += 1
            continue
        if not barcode:
            skipped += 1
            continue
        records.append({"商品條碼": barcode, "數量": qty, "定價": price})
    df = pd.DataFrame(records, columns=["商品條碼", "數量", "定價"])
    for c in TARGET_COLUMNS:
        if c not in df.columns:
            df[c] = None
    df = df[TARGET_COLUMNS]
    note = "DAT 檔只有條碼、價格（當作定價）、數量，沒有書名與折扣；書名可按下方「自動查詢缺少書名」補上。"
    if skipped:
        note += f" 有 {skipped} 行格式看不懂，已略過。"
    return {
        "matched": True, "df": df,
        "guessed_date": importers.guess_date_from_filename(filename) or datetime.today().strftime("%Y.%m.%d"),
        "guessed_invoice": None, "vendor_label": "DAT 檔", "note": note, "source_total": None,
    }


def read_excel_upload(uploaded_file) -> dict:
    """
    讀取使用者上傳的 xlsx/xls 檔。

    先嘗試用 importers.sniff_and_parse() 自動辨識已知的經銷商格式；
    認得出來就直接回傳「已經是標準欄位」的 DataFrame，畫面上會跳過手動欄位
    對應那一步；認不出來的格式，回傳原始表格，交給使用者手動對應欄位
    （這是保底機制，之後遇到新格式的經銷商，程式不會壞掉、只是要多做
    一次手動對應，等熟悉了格式，之後再幫忙加進 importers.py 就能自動辨識）。

    回傳 dict：
        matched: bool，是否被自動辨識
        df: DataFrame（matched=True 時已是標準欄位；False 時是原始表格）
        guessed_date: 猜測到的日期字串或 None
        guessed_invoice: 猜測到的訂單編號或 None
        vendor_label: 辨識出來的格式名稱或 None
        note: 給使用者看的補充提醒（例如「這個格式沒有折扣資訊」）
    """
    if (getattr(uploaded_file, "name", "") or "").lower().endswith(".dat"):
        return parse_dat_upload(uploaded_file)

    rows, filename = _load_grid_rows(uploaded_file)

    result = importers.sniff_and_parse(rows, filename)
    if result["matched"]:
        return result

    if not rows:
        df = pd.DataFrame()
    else:
        header = rows[0]
        df = pd.DataFrame(
            rows[1:],
            columns=[str(h) if h is not None else f"欄位{i+1}" for i, h in enumerate(header)],
        )

    guessed_date = importers.guess_date_from_filename(filename) or datetime.today().strftime("%Y.%m.%d")
    return {
        "matched": False, "df": df, "guessed_date": guessed_date,
        "guessed_invoice": None, "vendor_label": None, "note": "", "source_total": None,
    }


def _extract_number(line: str):
    """從一行文字裡抓出第一個看起來像數字的片段（支援千分位逗號），抓不到回傳 None"""
    m = re.search(r"[\d,]+(?:\.\d+)?", line)
    if not m:
        return None
    try:
        return float(m.group().replace(",", ""))
    except ValueError:
        return None


def parse_pasted_text(raw_text: str) -> dict:
    """
    貼上文字模式：把使用者從網頁複製貼上的表格文字轉成 DataFrame。
    自動判斷是 Tab 分隔還是逗號分隔（廠商網站複製出來通常是 Tab）。
    第一列當作欄位名稱；如果第一列看起來就是資料（不是文字標題），
    也沒關係，欄位對應步驟裡使用者可以直接忽略欄名，用內容判斷。

    有些經銷商網站複製出來的內容會夾帶「稅額」「總金額」這類摘要列——
    這些不是單本商品的資料，不會放進商品表格裡（放進去欄位會對不齊）。
    但「總金額」這個數字本身很重要，拿來跟系統自己逐筆加總算出來的
    總金額互相核對，可以抓出漏抓資料或金額打錯的狀況，所以會另外把
    這個數字抓出來一併回傳，不會就這樣丟掉。

    回傳 dict：
        df：商品資料表格（已濾掉摘要列）
        source_total：從貼上內容裡抓到的「總金額」數字，抓不到是 None
    """
    SUMMARY_KEYWORDS = ("稅額", "總金額", "總計", "小計:", "合計")
    TOTAL_KEYWORDS = ("總金額", "總計", "合計")

    raw_lines = [line for line in raw_text.strip().splitlines() if line.strip() != ""]

    source_total = None
    lines = []
    for line in raw_lines:
        if any(kw in line for kw in SUMMARY_KEYWORDS):
            if source_total is None and any(kw in line for kw in TOTAL_KEYWORDS):
                source_total = _extract_number(line)
            continue
        lines.append(line)

    if not lines:
        return {"df": pd.DataFrame(), "source_total": source_total}

    delimiter = "\t" if "\t" in lines[0] else ","
    rows = [line.split(delimiter) for line in lines]

    max_len = max(len(r) for r in rows)
    rows = [r + [None] * (max_len - len(r)) for r in rows]

    header = rows[0]
    body = rows[1:] if len(rows) > 1 else []

    # 如果第一列每一格都能轉成數字，代表這不是表頭而是資料，改用「欄位1、欄位2...」
    def looks_like_header(row):
        for cell in row:
            if cell is None or cell.strip() == "":
                continue
            try:
                float(cell)
                return False
            except ValueError:
                continue
        return True

    if looks_like_header(header):
        columns = [h.strip() if h and h.strip() else f"欄位{i+1}" for i, h in enumerate(header)]
    else:
        columns = [f"欄位{i+1}" for i in range(max_len)]
        body = rows

    df = pd.DataFrame(body, columns=columns)
    return {"df": df, "source_total": source_total}


def guess_mapping(source_columns: list[str]) -> dict[str, str]:
    """
    依欄位名稱關鍵字，猜測原始欄位對應到哪個標準欄位，減少使用者手動選擇的次數。
    猜不到的欄位就先設成「(不使用)」，由使用者自己選。
    """
    keyword_map = {
        "商品條碼": ["jan", "條碼", "isbn", "barcode"],
        "商品名": ["書名", "品名", "商品名", "title"],
        "出版社": ["出版社", "publisher"],
        "數量": ["冊數", "數量", "qty", "quantity"],
        "定價": ["定價", "價格", "price"],
        "折扣": ["折數", "折扣", "discount"],
        "售價": ["售價", "單價", "unit"],
        "小計": ["小計", "金額", "total", "subtotal"],
    }

    mapping = {}
    used_sources = set()
    for target, keywords in keyword_map.items():
        best = None
        for src in source_columns:
            if src in used_sources:
                continue
            src_lower = str(src).lower()
            if any(kw.lower() in src_lower for kw in keywords):
                best = src
                break
        if best:
            mapping[target] = best
            used_sources.add(best)
        else:
            mapping[target] = "(不使用)"
    return mapping


def apply_mapping(raw_df: pd.DataFrame, mapping: dict[str, str]) -> pd.DataFrame:
    """依照使用者確認過的欄位對應，把原始 DataFrame 轉成標準欄位的 DataFrame"""
    data = {}
    for target in TARGET_COLUMNS:
        src = mapping.get(target, "(不使用)")
        if src != "(不使用)" and src in raw_df.columns:
            data[target] = raw_df[src].values
        else:
            data[target] = [None] * len(raw_df)
    return pd.DataFrame(data, columns=TARGET_COLUMNS)


def coerce_numeric(df: pd.DataFrame) -> pd.DataFrame:
    """把數值欄位轉成數字型別，轉不了的維持原樣但會在畫面上提示錯誤"""
    df = df.copy()
    for col in NUMERIC_COLUMNS:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")

    if "商品條碼" in df.columns:
        df["商品條碼"] = df["商品條碼"].apply(_clean_barcode)

    return df


def _clean_barcode(val):
    """
    條碼欄位常見的髒資料：前後多了空白/tab（例如從別的檔案複製貼上時
    不小心夾帶進來的隱藏字元），或是因為Excel把純數字條碼讀成浮點數
    多了一個「.0」尾巴。這裡統一清乾淨，避免後面「978開頭」這類判斷
    因為多了看不見的字元而失敗。
    """
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return val
    text = str(val).strip()
    if text.endswith(".0"):
        text = text[:-2]
    return text


last_fill_stats = {}


def fill_missing_titles(df: pd.DataFrame, progress_callback=None) -> tuple:
    """
    對「商品名」是空的列，依「商品條碼」去查書名／出版社（見 book_lookup.py）。
    progress_callback(done, total, isbn) 會在每查完一本後被呼叫一次，方便畫面顯示進度。
    回傳 (更新後的df, 成功補上幾筆, 查不到的ISBN清單)。
    """
    from procurement import book_lookup as book_lookup
    from procurement import catalog_lookup as catalog_lookup

    df = df.copy()
    missing_mask = df["商品名"].isna() | (df["商品名"].astype(str).str.strip() == "")
    targets = df[missing_mask & df["商品條碼"].notna()]

    # 先批次查自家資料庫（快、準），剩下的才去爬外部網站
    local = catalog_lookup.lookup_many([book_lookup.clean_isbn(str(v)) for v in targets["商品條碼"]])

    filled = 0
    not_found = []
    stats = {}
    total = len(targets)
    for done, (idx, row) in enumerate(targets.iterrows(), start=1):
        isbn = str(row["商品條碼"]).strip()
        result = local.get(book_lookup.clean_isbn(isbn)) or book_lookup.lookup_title(isbn)
        if result and result.get("書名"):
            df.at[idx, "商品名"] = result["書名"]
            if not str(df.at[idx, "出版社"] or "").strip() and result.get("出版社"):
                df.at[idx, "出版社"] = result["出版社"]
            if pd.isna(df.at[idx, "定價"]) and result.get("定價"):
                df.at[idx, "定價"] = result["定價"]
            src = result.get("來源", "")
            stats[src] = stats.get(src, 0) + 1
            filled += 1
        else:
            not_found.append(isbn)
        if progress_callback:
            progress_callback(done, total, isbn)

    global last_fill_stats
    last_fill_stats = stats
    return df, filled, not_found


def validate(df: pd.DataFrame) -> list[str]:
    """回傳一份人類看得懂的錯誤訊息清單；沒有錯誤就回傳空list"""
    errors = []
    if df.empty:
        errors.append("目前沒有任何資料列。")
        return errors

    for idx, row in df.iterrows():
        line_no = idx + 1
        if not row.get("商品條碼") or str(row.get("商品條碼")).strip() == "":
            errors.append(f"第 {line_no} 列：商品條碼是空的。")
        if pd.isna(row.get("數量")):
            errors.append(f"第 {line_no} 列：數量不是有效數字。")
        if pd.isna(row.get("定價")):
            errors.append(f"第 {line_no} 列：定價不是有效數字。")
    return errors
