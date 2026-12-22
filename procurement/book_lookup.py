# -*- coding: utf-8 -*-
"""
書名查詢工具（精簡自 nbinet_books.py）
========================================
有些經銷商的明細檔只有 ISBN、定價、數量，沒有書名（常見於 DAT 檔或部分
出貨單）。這支程式提供 `lookup_title()`，依序查詢：

    1. NBINet（全國圖書書目資訊網）── 最快、最穩定
    2. 博客來 ── NBINet 查不到時的備援
    3. Google Books ── 前兩者都查不到時的最後備援（常見於有年齡驗證的漫畫）

這是「盡力查詢」的工具，查不到就回傳 None，不會讓整個流程失敗，畫面上
會提示使用者哪幾本書需要自己手動填書名。

⚠️ 這支工具會連到外部網站，速度較慢（每本可能要 1~8 秒），設計上是給
使用者在畫面上按按鈕「主動觸發」查詢一小批書，不是每次操作都自動全部查一次。
"""

import random
import re
import time
from urllib.parse import quote

import requests

NBINET_URL = "https://nbinet.primo.exlibrisgroup.com/primaws/rest/pub/pnxs"
BOOKS_SEARCH_URL = "https://search.books.com.tw/search/query/key/{}/cat/all"
HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/151.0.0.0 Safari/537.36"}

NBINET_WAIT_SECONDS = 1
BOOKS_WAIT_SECONDS = 4


def clean_isbn(value) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    if text.endswith(".0"):
        text = text[:-2]
    return re.sub(r"[^0-9Xx]", "", text).upper()


def _search_nbinet(isbn: str):
    params = {
        "citationTrailFilterByAvailability": "true", "limit": 10, "offset": 0,
        "scope": "MyInstitution", "sort": "rank", "tab": "LibraryCatalog",
        "inst": "886NCL_NBINET", "q": f"any,contains,{isbn}",
        "lang": "zh-tw", "vid": "886NCL_NBINET:NBINET",
    }
    try:
        r = requests.get(NBINET_URL, params=params, headers=HEADERS, timeout=20)
        if r.status_code != 200:
            return None
        docs = r.json().get("docs", [])
        if not docs:
            return None
        display = docs[0].get("pnx", {}).get("display", {})
        join = lambda x: "；".join(str(v) for v in (x or []) if str(v).strip())
        title = join(display.get("title"))
        if not title:
            return None
        return {"書名": title, "出版社": join(display.get("publisher"))}
    except Exception:
        return None


def _find_product_url(search_html: str):
    m = re.search(r'/redirect/move/key/[^"\']*?/item/([A-Za-z0-9]+)/', search_html)
    if m:
        return f"https://www.books.com.tw/products/{m.group(1)}"
    candidates = re.findall(r'href=["\'](?:https?:)?//www\.books\.com\.tw/products/([A-Za-z0-9]+)', search_html)
    if candidates:
        return f"https://www.books.com.tw/products/{candidates[0]}"
    candidates = re.findall(r'href=["\']/products/([A-Za-z0-9]+)', search_html)
    if candidates:
        return f"https://www.books.com.tw/products/{candidates[0]}"
    return None


def _extract_from_meta_description(html: str) -> dict:
    m = re.search(r'<meta\s+name=["\']description["\']\s+content=["\'](.*?)["\']\s*/?>', html, re.I | re.S)
    if not m:
        return {}
    content = m.group(1)
    fields = {}
    for key in ["書名", "出版社"]:
        fm = re.search(re.escape(key) + r"：([^，]+)", content)
        if fm:
            fields[key] = fm.group(1).strip()
    return fields


def _looks_like_challenge_page(html: str) -> bool:
    return len(html) < 3000


def _search_books(isbn: str, retries: int = 1):
    session = requests.Session()
    session.headers.update(HEADERS)
    search_url = BOOKS_SEARCH_URL.format(quote(isbn))
    try:
        r = session.get(search_url, timeout=20)
        if r.status_code != 200:
            return None
        product_url = _find_product_url(r.text)
        if not product_url:
            return None

        time.sleep(random.uniform(1.0, 2.0))

        html2 = ""
        for attempt in range(retries + 1):
            r2 = session.get(product_url, timeout=20, headers={"Referer": search_url})
            if r2.status_code == 200 and not _looks_like_challenge_page(r2.text):
                html2 = r2.text
                break
            if attempt < retries:
                time.sleep(8 + attempt * 10)

        if not html2:
            return None

        meta_fields = _extract_from_meta_description(html2)
        title = meta_fields.get("書名", "")
        if not title:
            m = re.search(r"<title[^>]*>(.*?)</title>", html2, re.I | re.S)
            if m:
                title = re.sub(r"\s+", " ", re.sub(r"<.*?>", "", m.group(1))).strip()

        publisher = meta_fields.get("出版社", "")
        if not publisher:
            m = re.search(r'出版社[：:]\s*<a[^>]*>(?:<span>)?([^<]+)', html2, re.I)
            if m:
                publisher = m.group(1).strip()

        if not title:
            return None
        return {"書名": title, "出版社": publisher}
    except Exception:
        return None


def _search_google_books(isbn: str):
    url = f"https://www.googleapis.com/books/v1/volumes?q=isbn:{isbn}"
    try:
        r = requests.get(url, headers=HEADERS, timeout=20)
        if r.status_code != 200:
            return None
        items = r.json().get("items") or []
        if not items:
            return None
        info = items[0].get("volumeInfo", {})
        title = info.get("title", "").strip()
        subtitle = info.get("subtitle", "").strip()
        if subtitle:
            title = f"{title} {subtitle}"
        publisher = info.get("publisher", "").strip()
        if not title:
            return None
        return {"書名": title, "出版社": publisher}
    except Exception:
        return None


def lookup_title(isbn: str):
    """
    依序查 NBINet -> 博客來 -> Google Books，回傳 {"書名":..., "出版社":..., "來源":...}，
    三個都查不到就回傳 None。
    """
    isbn = clean_isbn(isbn)
    if not isbn:
        return None

    result = _search_nbinet(isbn)
    if result:
        result["來源"] = "NBINet"
        time.sleep(NBINET_WAIT_SECONDS)
        return result

    result = _search_books(isbn)
    if result:
        result["來源"] = "博客來"
        time.sleep(BOOKS_WAIT_SECONDS + random.uniform(0, 1.5))
        return result

    result = _search_google_books(isbn)
    if result:
        result["來源"] = "Google Books"
        return result

    return None
