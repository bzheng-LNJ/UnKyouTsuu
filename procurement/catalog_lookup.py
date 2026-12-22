# -*- coding: utf-8 -*-
"""
自家書目資料庫查詢（中文書籍查詢系統的 books.db）
====================================================
進貨系統只有 ISBN／定價／數量、沒有書名時，先到「中文書籍查詢系統」
已建檔的 SQLite 資料庫查書名、出版社、定價；查不到才退回 NBINet／博客來／Google Books。

資料庫檔案放在另一個 GitHub repo，這裡直接從 GitHub 下載、快取在記憶體/暫存檔，
1 小時自動更新一次，也可以在畫面上按「重新載入」立刻更新。

Streamlit Secrets 設定（沒設定就自動略過，不影響原本的爬蟲查詢）：

    [catalog_db]
    repo   = "帳號/中文書籍查詢系統的repo名稱"
    path   = "books.db"          # 檔案在 repo 內的路徑
    branch = "main"
    token  = "github_pat_xxx"    # repo 是 private 才需要；只給「Contents: Read-only」權限
"""

import os
import sqlite3
import tempfile
import time

import requests

CACHE_SECONDS = 3600
_state = {"path": None, "loaded_at": 0.0, "error": None, "rows": 0}


def _get_config():
    try:
        import streamlit as st
        if "catalog_db" in st.secrets:
            return dict(st.secrets["catalog_db"])
    except Exception:
        pass
    return None


def _download(cfg) -> str:
    repo, path = cfg["repo"], cfg.get("path", "books.db")
    branch = cfg.get("branch", "main")
    headers = {"Accept": "application/vnd.github.raw+json", "X-GitHub-Api-Version": "2022-11-28"}
    if cfg.get("token"):
        headers["Authorization"] = f"Bearer {cfg['token']}"
    url = f"https://api.github.com/repos/{repo}/contents/{path}"
    r = requests.get(url, headers=headers, params={"ref": branch}, timeout=60)
    r.raise_for_status()
    if not r.content.startswith(b"SQLite format 3"):
        raise ValueError("下載的內容不是 SQLite 資料庫檔案，請確認 path 設定。")
    tmp = os.path.join(tempfile.gettempdir(), "catalog_books.db")
    with open(tmp + ".new", "wb") as f:
        f.write(r.content)
    os.replace(tmp + ".new", tmp)
    return tmp


def load(force: bool = False) -> bool:
    """確保本機有最新資料庫。回傳是否可用。失敗時記錄原因在 status()['error']。"""
    cfg = _get_config()
    if not cfg:
        _state["error"] = "尚未設定 catalog_db（略過自家資料庫）"
        return False
    fresh = _state["path"] and (time.time() - _state["loaded_at"] < CACHE_SECONDS)
    if fresh and not force:
        return True
    try:
        _state["path"] = _download(cfg)
        _state["loaded_at"] = time.time()
        _state["error"] = None
        con = sqlite3.connect(f"file:{_state['path']}?mode=ro", uri=True)
        _state["rows"] = con.execute("select count(*) from books").fetchone()[0]
        con.close()
        return True
    except Exception as e:
        _state["error"] = f"{type(e).__name__}: {e}"
        return bool(_state["path"])  # 下載失敗但還有舊檔就繼續用舊的


def status() -> dict:
    return dict(_state)


def lookup_many(isbns) -> dict:
    """批次查詢，回傳 {isbn: {"書名","出版社","定價","來源"}}，查不到的不在結果裡。"""
    out = {}
    if not load() or not isbns:
        return out
    con = sqlite3.connect(f"file:{_state['path']}?mode=ro", uri=True)
    try:
        for isbn in set(isbns):
            row = con.execute(
                "select title, publisher, price from books where isbn=?", (isbn,)
            ).fetchone()
            if row and row[0]:
                price = None
                try:
                    price = float(row[2]) if str(row[2]).strip() else None
                except ValueError:
                    pass
                out[isbn] = {"書名": row[0], "出版社": row[1] or "", "定價": price, "來源": "自家資料庫"}
    finally:
        con.close()
    return out
