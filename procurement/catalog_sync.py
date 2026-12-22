# -*- coding: utf-8 -*-
"""
把進貨資料同步到「中文書籍查詢系統」的書目資料庫（books.db）
==============================================================
Step 3 執行輸出時，順便把這批進貨的書登進查詢系統：

- 只處理 978／979 開頭的 ISBN（書籍）；其他條碼（雜誌、文具、周邊）略過。
- 只補空白：查詢系統裡還沒有的書 → 新增；已經有的書 → 只補上原本空白的欄位，
  已經有值的（例如整理好的類別、書名、出版社）一律不動。
- 書名＝商品名、定價＝定價、出版社＝進貨系統選擇的經銷商（各家出版社時用 Step 2 填的出版社名稱）。
- 依 Step 0 選的店家寫進該店的資料庫：南港店 → books.db、明曜店 → books_mingyao.db（兩間店的母檔分開）。

寫入方式跟查詢系統的資料維護頁相同：從 GitHub 抓最新的 books.db → 合併 → 帶著版本號寫回；
如果這段期間有人先發佈了，自動重抓再合併一次，不會互相蓋掉。

Streamlit Secrets（沿用 catalog_lookup.py 的 [catalog_db]，token 要有寫入權限）：

    [catalog_db]
    repo   = "帳號/查詢系統的repo名稱"
    path   = "books.db"
    branch = "main"
    token  = "github_pat_xxx"    # 權限：只勾查詢系統的 repo，Contents: Read and write
"""

import base64
import os
import re
import sqlite3
import tempfile
import unicodedata
from datetime import datetime, timedelta, timezone

import requests

API = "https://api.github.com"
TIMEOUT = 60
TAIPEI = timezone(timedelta(hours=8))
# 各店的書目資料庫（兩間店的母檔分開）：沒列到的店用 [catalog_db] 的 path（預設 books.db）
STORE_PATHS = {"明曜店": "books_mingyao.db"}
EMPTY_SCHEMA = """
CREATE TABLE IF NOT EXISTS books (
    isbn TEXT PRIMARY KEY, title TEXT NOT NULL DEFAULT '', author TEXT NOT NULL DEFAULT '',
    price TEXT NOT NULL DEFAULT '', publisher TEXT NOT NULL DEFAULT '', category TEXT NOT NULL DEFAULT '',
    search_key TEXT NOT NULL DEFAULT '', updated_at TEXT
)"""
FILL_COLUMNS = ["title", "price", "publisher"]      # 會寫入的欄位（作者、類別進貨資料沒有，維持空白）
SEARCH_COLUMNS = ["isbn", "title", "author", "publisher", "category"]


class SyncError(Exception):
    pass


# ---------------------------------------------------------------- 設定
def path_for_store(cfg, store: str) -> str:
    """這家店要寫進哪個資料庫檔。Secrets 可用 [catalog_db.store_paths] 覆寫。"""
    paths = dict(STORE_PATHS)
    try:
        paths.update(dict(cfg.get("store_paths", {})))
    except Exception:
        pass
    return paths.get(store) or cfg.get("path", "books.db")


def empty_db_bytes() -> bytes:
    """這家店還沒有資料庫時，建一個空的（欄位跟查詢系統的中文書相同）。"""
    with tempfile.TemporaryDirectory() as d:
        p = os.path.join(d, "books.db")
        con = sqlite3.connect(p)
        con.execute(EMPTY_SCHEMA)
        con.commit()
        con.close()
        with open(p, "rb") as f:
            return f.read()


def get_config():
    try:
        import streamlit as st
        if "catalog_db" in st.secrets:
            cfg = dict(st.secrets["catalog_db"])
            return cfg if cfg.get("repo") and cfg.get("token") else None
    except Exception:
        pass
    return None


# ---------------------------------------------------------------- 資料整理
def _normalize(s) -> str:
    if s is None:
        return ""
    s = str(s)
    if s.lower() in ("nan", "none"):
        return ""
    return unicodedata.normalize("NFKC", s).lower().strip()


def clean_isbn(raw):
    """各種寫法的 ISBN → 13 碼；不是 978／979 開頭的書籍條碼回傳 None。"""
    s = _normalize(raw).upper()
    if s.endswith(".0"):
        s = s[:-2]
    s = re.sub(r"[^0-9X]", "", s)
    if len(s) == 10 and s[:9].isdigit():
        core = "978" + s[:9]
        total = sum(int(d) * (1 if i % 2 == 0 else 3) for i, d in enumerate(core))
        s = core + str((10 - total % 10) % 10)
    if len(s) == 13 and s.isdigit() and s[:3] in ("978", "979"):
        return s
    return None


def _price_text(v) -> str:
    try:
        f = float(str(v).replace(",", ""))
    except (TypeError, ValueError):
        return ""
    if f <= 0:
        return ""
    return str(int(f)) if f.is_integer() else str(f)


def build_records(df, publisher: str):
    """進貨資料（標準欄位 DataFrame）→ 要同步的書。回傳 (records, 略過的非書籍條碼數)。"""
    records, skipped = {}, 0
    for _, row in df.iterrows():
        isbn = clean_isbn(row.get("商品條碼"))
        if not isbn:
            skipped += 1
            continue
        title = "" if row.get("商品名") is None else str(row.get("商品名")).strip()
        if title.lower() in ("nan", "none"):
            title = ""
        records[isbn] = {"isbn": isbn, "title": title,
                         "price": _price_text(row.get("定價")), "publisher": publisher.strip()}
    return list(records.values()), skipped


# ---------------------------------------------------------------- 合併（在 books.db 的複本上）
def merge(db_bytes: bytes, records, editor: str, source: str):
    """回傳 (新的 db bytes, 新增數, 補上空白的書數, 已完整而未變動的書數)。"""
    if not db_bytes or not db_bytes.startswith(b"SQLite format 3"):
        raise SyncError("下載的 books.db 不是 SQLite 資料庫，請確認 [catalog_db] 的 path。")
    now = datetime.now(TAIPEI).strftime("%Y-%m-%d %H:%M:%S")
    with tempfile.TemporaryDirectory() as d:
        p = os.path.join(d, "books.db")
        with open(p, "wb") as f:
            f.write(db_bytes)
        con = sqlite3.connect(p)
        try:
            cols = [r[1] for r in con.execute("PRAGMA table_info(books)")]
            if "isbn" not in cols:
                raise SyncError("books.db 裡找不到 books 表格。")
            fill = [c for c in FILL_COLUMNS if c in cols]
            inserted = filled = unchanged = 0
            for r in records:
                row = con.execute(f"SELECT {', '.join(fill)} FROM books WHERE isbn = ?", (r["isbn"],)).fetchone()
                if row is None:
                    con.execute(
                        f"INSERT INTO books (isbn, {', '.join(fill)}, updated_at) VALUES (?, {', '.join('?' * len(fill))}, ?)",
                        [r["isbn"]] + [r.get(c, "") for c in fill] + [now])
                    inserted += 1
                    continue
                updates = {c: r.get(c, "") for c, old in zip(fill, row) if not (old or "").strip() and r.get(c)}
                if updates:
                    sets = ", ".join(f"{c} = ?" for c in updates)
                    con.execute(f"UPDATE books SET {sets}, updated_at = ? WHERE isbn = ?",
                                list(updates.values()) + [now, r["isbn"]])
                    filled += 1
                else:
                    unchanged += 1

            # 搜尋欄位（查詢系統啟動時也會重算，這裡先算好讓新書馬上查得到）
            if "search_key" in cols:
                sk = [c for c in SEARCH_COLUMNS if c in cols]
                for r in records:
                    vals = con.execute(f"SELECT {', '.join(sk)} FROM books WHERE isbn = ?", (r["isbn"],)).fetchone()
                    con.execute("UPDATE books SET search_key = ? WHERE isbn = ?",
                                (" ".join(_normalize(v) for v in vals), r["isbn"]))

            # 登錄紀錄（查詢系統資料維護頁下方會顯示）
            con.execute("CREATE TABLE IF NOT EXISTS publish_log (time TEXT, editor TEXT, filename TEXT, "
                        "inserted INTEGER, updated INTEGER)")
            con.execute("INSERT INTO publish_log VALUES (?, ?, ?, ?, ?)", (now, editor, source, inserted, filled))
            con.commit()
            con.execute("VACUUM")
        finally:
            con.close()
        with open(p, "rb") as f:
            return f.read(), inserted, filled, unchanged


# ---------------------------------------------------------------- GitHub 讀寫
def _session(cfg):
    s = requests.Session()
    s.headers.update({"Authorization": f"Bearer {cfg['token']}", "X-GitHub-Api-Version": "2022-11-28"})
    return s


def _fetch(s, cfg):
    url = f"{API}/repos/{cfg['repo']}/contents/{cfg.get('path', 'books.db')}"
    params = {"ref": cfg.get("branch", "main")}
    meta = s.get(url, params=params, headers={"Accept": "application/vnd.github+json"}, timeout=TIMEOUT)
    if meta.status_code == 404:
        if cfg.get("create_if_missing"):
            return empty_db_bytes(), None              # 這家店第一次同步：從空的資料庫開始
        raise SyncError(f"在 {cfg['repo']} 找不到 {cfg.get('path', 'books.db')}，請確認 [catalog_db] 的 repo／path。")
    meta.raise_for_status()
    raw = s.get(url, params=params, headers={"Accept": "application/vnd.github.raw+json"}, timeout=TIMEOUT)
    raw.raise_for_status()
    return raw.content, meta.json()["sha"]


def _save(s, cfg, content: bytes, sha: str, message: str) -> bool:
    """寫回 GitHub；版本號對不上（有人先發佈）回傳 False。"""
    url = f"{API}/repos/{cfg['repo']}/contents/{cfg.get('path', 'books.db')}"
    body = {"message": message, "content": base64.b64encode(content).decode("ascii"),
            "branch": cfg.get("branch", "main")}
    if sha:
        body["sha"] = sha
    r = s.put(url, json=body, timeout=TIMEOUT)
    if r.status_code in (409, 422):
        return False
    if r.status_code == 403:
        raise SyncError("GitHub 拒絕寫入：[catalog_db] 的 token 需要查詢系統 repo 的「Contents: Read and write」權限。")
    r.raise_for_status()
    return True


def sync(df, publisher: str, source: str, editor: str = "採購工具", cfg=None, retries: int = 3,
         store: str | None = None) -> str:
    """把進貨資料同步到查詢系統（依店家寫進該店的資料庫），回傳給畫面顯示的結果訊息。"""
    cfg = cfg or get_config()
    if not cfg:
        raise SyncError("尚未設定 [catalog_db]（需要 repo 與有寫入權限的 token）。")
    if store:
        path = path_for_store(cfg, store)
        cfg = dict(cfg, path=path, create_if_missing=(path != cfg.get("path", "books.db")))
    records, skipped = build_records(df, publisher)
    note = f"（略過 {skipped} 筆非書籍條碼）" if skipped else ""
    if not records:
        return f"這批沒有 978／979 開頭的書籍，沒有同步{note}。"

    s = _session(cfg)
    for _ in range(retries):
        current, sha = _fetch(s, cfg)
        new_bytes, ins, fil, same = merge(current, records, editor, source)
        if ins == 0 and fil == 0:
            return f"查詢系統：{len(records)} 本都已經登錄且資料完整，沒有變更{note}。"
        msg = f"{editor} 同步進貨：{source}（新增 {ins}、補空白 {fil}）"
        if _save(s, cfg, new_bytes, sha, msg):
            return f"查詢系統（{cfg.get('path', 'books.db')}）：新增 {ins} 本、補上空白欄位 {fil} 本、已完整未變動 {same} 本{note}。"
    raise SyncError("有其他人同時在更新查詢系統，重試幾次仍失敗，請稍後再按一次。")
