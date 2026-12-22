# -*- coding: utf-8 -*-
"""
經銷商格式自動偵測與轉換
========================
不同經銷商匯出的 Excel 版面都不一樣（欄位順序不同、有些甚至沒有折扣/售價欄位、
有些一個檔案裡塞了好幾個日期的出貨紀錄）。這支程式負責「認出格式、轉成本程式
看得懂的標準欄位」，認不出來的格式就交還給 app.py，走原本「手動選欄位對應」
的流程，不會卡住。

新增一種經銷商格式的方法：
  1. 在 `sniff_and_parse()` 裡加一個新的判斷條件（看這個格式獨有的欄位名稱組合）
  2. 寫一個對應的 `_parse_xxx()` function，回傳標準欄位的 DataFrame
  3. 不需要動 app.py 或其他檔案
"""

import re
from datetime import datetime

import pandas as pd

from procurement.config import TARGET_COLUMNS


def _to_std_row(jan="", name="", publisher="", qty="", price="", discount="", sale="", subtotal=""):
    return {
        "商品條碼": jan, "商品名": name, "出版社": publisher,
        "數量": qty, "定價": price, "折扣": discount, "售價": sale, "小計": subtotal,
    }


def _std_df(rows: list) -> pd.DataFrame:
    if not rows:
        return pd.DataFrame(columns=TARGET_COLUMNS)
    return pd.DataFrame(rows, columns=TARGET_COLUMNS)


def guess_date_from_filename(filename: str) -> str | None:
    """從檔名抓 8 碼西元日期(YYYYMMDD)，或任何一段6碼以上數字流水號的前6碼當YYMMDD猜日期，抓不到回傳 None"""
    m = re.search(r"(20\d{2})[.\-_]?(\d{2})[.\-_]?(\d{2})", filename)
    if m:
        return f"{m.group(1)}.{m.group(2)}.{m.group(3)}"

    for digits in re.findall(r"\d{6,}", filename):
        yy, mm, dd = digits[0:2], digits[2:4], digits[4:6]
        year = 2000 + int(yy)
        if 1 <= int(mm) <= 12 and 1 <= int(dd) <= 31:
            return f"{year}.{mm}.{dd}"
    return None


def _row_has_all(row_values: list, keywords: list) -> bool:
    cleaned = {str(v).strip() for v in row_values if v is not None}
    return all(k in cleaned for k in keywords)


def _find_header_row(rows: list, keywords: list, search_rows: int = 15):
    """在前 search_rows 列裡，找出同時含有所有 keywords 的那一列，回傳其索引；找不到回傳 None"""
    for i, row in enumerate(rows[:search_rows]):
        if _row_has_all(row, keywords):
            return i
    return None


# ---------------------------------------------------------------------------
# 格式一：聯合（本程式原本就支援的格式，第一欄表頭是「編號」）
# ---------------------------------------------------------------------------

def _parse_lianhe(rows: list) -> pd.DataFrame:
    out = []
    header_found = False
    for row in rows:
        if row and row[0] == "編號":
            header_found = True
            continue
        if not header_found:
            continue
        if row[0] is None or str(row[0]).strip() == "":
            break
        out.append(_to_std_row(
            jan=row[1], name=row[2], publisher=row[3], qty=row[4],
            price=row[5], discount=row[6], sale=row[7], subtotal=row[8],
        ))
    return _std_df(out)


# ---------------------------------------------------------------------------
# 格式二：銷貨單格式（含「銷貨單號」「產品代號」「品名規格」等欄位）
# ---------------------------------------------------------------------------

def _parse_sales_order(rows: list, header_idx: int) -> tuple:
    header = [str(c).strip() if c is not None else "" for c in rows[header_idx]]
    col = {name: idx for idx, name in enumerate(header)}

    def get(row, name, default=""):
        idx = col.get(name)
        if idx is None or idx >= len(row):
            return default
        val = row[idx]
        return default if val is None else val

    out = []
    guessed_date = None
    guessed_invoice = None
    source_total = None
    for row in rows[header_idx + 1:]:
        if row is None or get(row, "產品代號", None) in (None, ""):
            continue
        if guessed_date is None:
            raw_date = str(get(row, "銷貨日期", "")).strip()
            m = re.match(r"(\d{4})(\d{2})(\d{2})", raw_date)
            if m:
                guessed_date = f"{m.group(1)}.{m.group(2)}.{m.group(3)}"
        if guessed_invoice is None:
            raw_invoice = str(get(row, "銷貨單號", "")).strip()
            if raw_invoice:
                guessed_invoice = raw_invoice
        if source_total is None:
            raw_total = get(row, "總金額", None)
            if raw_total not in (None, ""):
                try:
                    source_total = float(raw_total)
                except (ValueError, TypeError):
                    pass

        out.append(_to_std_row(
            jan=get(row, "產品代號"), name=get(row, "品名規格"), publisher=get(row, "出版社"),
            qty=get(row, "數量"), price=get(row, "訂價"), discount=get(row, "折扣%"),
            sale=get(row, "單價"), subtotal=get(row, "小計"),
        ))
    return _std_df(out), guessed_date, guessed_invoice, source_total


# ---------------------------------------------------------------------------
# 格式三：大和格式（品號／書名／定價／出版社／採購量／出貨量，沒有折扣、售價欄位）
# ---------------------------------------------------------------------------

def _parse_dahe(rows: list, header_idx: int) -> pd.DataFrame:
    header = [str(c).strip() if c is not None else "" for c in rows[header_idx]]
    col = {name: idx for idx, name in enumerate(header)}

    def get(row, name, default=""):
        idx = col.get(name)
        if idx is None or idx >= len(row):
            return default
        val = row[idx]
        return default if val is None else val

    out = []
    for row in rows[header_idx + 1:]:
        if row is None or get(row, "品號", None) in (None, ""):
            continue
        qty = get(row, "出貨量", "")
        if qty in ("", None, 0):
            qty = get(row, "採購量", "")
        out.append(_to_std_row(
            jan=get(row, "品號"), name=get(row, "書名"), publisher=get(row, "出版社"),
            qty=qty, price=get(row, "定價"),
            # 這個經銷商的檔案沒有折扣／售價／小計資訊，留白讓使用者自己在
            # Step 2 依實際發票補上，避免我們自己亂猜折扣造成金額算錯。
            discount="", sale="", subtotal="",
        ))
    return _std_df(out)


# ---------------------------------------------------------------------------
# 格式四：鴻緯圖書格式（多區塊：客戶發書明細單，一個檔案可能包含多個日期）
# ---------------------------------------------------------------------------

def _parse_hongwei(rows: list) -> tuple:
    """
    這個經銷商的檔案是「一個檔案、好幾個區塊」，每個區塊是某一天的出貨明細，
    區塊之間用公司抬頭跟統計表隔開。做法：找到每個區塊的表頭列（含「書碼」
    「條碼」「折扣」），底下只要第一欄是數字（序號）就當作一筆商品，直到遇到
    不是數字的列（例如「小計: 27本...總額: xxx元」這種結尾列）就結束這個
    區塊，再往下找下一個表頭列，重複直到檔案結束。所有區塊的商品最後合併
    成一批；每個區塊結尾列裡的「總額」也會一併加總，作為整批的來源總金額，
    供之後在畫面上跟系統逐筆加總的結果互相核對。
    """
    header_keywords = ["書碼", "書名", "條碼", "折扣"]
    out = []
    dates_found = []
    source_total = None
    i = 0
    while i < len(rows):
        row = rows[i]
        if row and _row_has_all(row, header_keywords):
            header = [str(c).strip() if c is not None else "" for c in row]
            col = {name: idx for idx, name in enumerate(header)}
            i += 1
            while i < len(rows):
                item = rows[i]
                first_cell = item[0] if item else None
                is_item_row = isinstance(first_cell, (int, float)) or (
                    isinstance(first_cell, str) and first_cell.strip().isdigit()
                )
                if not is_item_row:
                    break

                def get(name, default=""):
                    idx = col.get(name)
                    if idx is None or idx >= len(item):
                        return default
                    val = item[idx]
                    return default if val is None else val

                out.append(_to_std_row(
                    jan=get("條碼"), name=get("書名"), publisher="",
                    qty=get("數量"), price=get("定價"), discount=get("折扣"),
                    sale="", subtotal=get("小計"),
                ))
                i += 1

            # 這個區塊剛結束時所在的那一列，通常就是「小計: N本，總額: X元」
            # 這種結尾列，把「總額」抓出來累加，當作整批的來源總金額
            if i < len(rows) and rows[i]:
                joined = "".join(str(c) for c in rows[i] if c)
                m = re.search(r"總額[：:]\s*([\d,]+)", joined)
                if m:
                    amount = float(m.group(1).replace(",", ""))
                    source_total = (source_total or 0) + amount
            continue

        # 抓區塊上方「日期：115.08.19」這種民國年日期，供猜測整批日期用
        if row:
            joined = "".join(str(c) for c in row if c)
            m = re.search(r"日期[：:]\s*(\d{2,3})[.](\d{2})[.](\d{2})", joined)
            if m:
                roc_year = int(m.group(1))
                year = roc_year + 1911
                dates_found.append(f"{year}.{m.group(2)}.{m.group(3)}")
        i += 1

    guessed_date = dates_found[-1] if dates_found else None
    return _std_df(out), guessed_date, dates_found, source_total


# ---------------------------------------------------------------------------
# 格式五：聯合新書分配清單（已填數量版）
# 店員收到案內信附的新書分配清單後，會自己在Excel裡填「數量」欄、回信給
# 聯合窗口。這份「已經填好數量」的檔案，可以直接拿來這裡做マスタ登録用
# （新書到貨前就先建檔），只保留有填數量的書，其他沒訂的略過。
# ---------------------------------------------------------------------------

def _parse_lianhe_new_book_order(rows: list, header_idx: int) -> pd.DataFrame:
    header = [str(c).strip() if c is not None else "" for c in rows[header_idx]]
    # 忽略空白表頭名稱，避免好幾個空欄互相覆蓋（dict的key重複時後面會蓋掉前面）
    col = {name: idx for idx, name in enumerate(header) if name}

    def get(row, name, default=""):
        idx = col.get(name)
        if idx is None or idx >= len(row):
            return default
        val = row[idx]
        return default if val is None else val

    # 「數量」這一欄，店員常常直接把數字填進去、沒特別打欄位標題，導致表頭是
    # 空白的，這種情況就改用位置去找：緊接在「應稅產品」後面那一欄。如果連
    # 「應稅產品」都找不到（版面差更多），才會真的找不到數量欄。
    qty_col_idx = col.get("數量")
    if qty_col_idx is None and "應稅產品" in col:
        qty_col_idx = col["應稅產品"] + 1

    def get_qty(row):
        if qty_col_idx is None or qty_col_idx >= len(row):
            return None
        return row[qty_col_idx]

    out = []
    r = header_idx + 1
    while r < len(rows):
        row = rows[r]
        first_val = row[0] if row else None
        is_item_row = isinstance(first_val, (int, float)) or (
            isinstance(first_val, str) and first_val.strip().isdigit()
        )
        if not is_item_row:
            break

        qty = get_qty(row)
        try:
            qty_num = float(qty)
        except (TypeError, ValueError):
            qty_num = 0
        if qty_num > 0:
            out.append(_to_std_row(
                jan=get(row, "條碼"), name=get(row, "產品名稱"), publisher=get(row, "出版社"),
                qty=qty, price=get(row, "定價"),
                # 這份清單沒有折扣／售價／小計資訊，留白讓使用者自己補上
                discount="", sale="", subtotal="",
            ))
        r += 1

    return _std_df(out)




# ---------------------------------------------------------------------------
# 對外主要進入點
# ---------------------------------------------------------------------------

def sniff_and_parse(rows: list, filename: str):
    """
    嘗試自動辨識並轉換成標準格式。
    回傳 dict：
      {"matched": True, "df":..., "guessed_date":..., "guessed_invoice":..., "vendor_label":..., "note":..., "source_total":...}
      或 {"matched": False}（表示認不出來，請 app.py 改走手動欄位對應）
    source_total：如果這個格式本身就有標示總金額（例如銷貨單格式的「總金額」欄、
    鴻緯圖書每區塊結尾的「總額」），會抓出來供之後核對用；沒有就是 None。
    """
    if not rows:
        return {"matched": False}

    # 格式一：聯合（「編號」這個表頭列不一定在第一列，掃描前15列找，
    # 跟原本桌面程式的邏輯一致；找到之後 _parse_lianhe 內部還會再自己
    # 掃一次確認起點，這裡只是用來判斷「這是不是聯合格式」）
    if any(row and row[0] == "編號" for row in rows[:15]):
        df = _parse_lianhe(rows)
        return {
            "matched": True, "df": df,
            "guessed_date": guess_date_from_filename(filename),
            "guessed_invoice": None, "vendor_label": "聯合", "note": "", "source_total": None,
        }

    # 格式二：銷貨單格式
    idx = _find_header_row(rows, ["銷貨單號", "產品代號"])
    if idx is not None:
        df, guessed_date, guessed_invoice, source_total = _parse_sales_order(rows, idx)
        if not guessed_date:
            guessed_date = guess_date_from_filename(filename)
        return {
            "matched": True, "df": df, "guessed_date": guessed_date,
            "guessed_invoice": guessed_invoice, "vendor_label": "銷貨單格式", "note": "",
            "source_total": source_total,
        }

    # 格式三：大和
    idx = _find_header_row(rows, ["品號", "書名", "採購量"])
    if idx is not None:
        df = _parse_dahe(rows, idx)
        return {
            "matched": True, "df": df,
            "guessed_date": guess_date_from_filename(filename),
            "guessed_invoice": None, "vendor_label": "大和",
            "note": "這個格式沒有提供折扣／售價／小計資訊，請在下方表格依實際發票手動補上。",
            "source_total": None,
        }

    # 格式四：鴻緯圖書（多區塊）
    idx = _find_header_row(rows, ["書碼", "書名", "條碼", "折扣"])
    if idx is not None:
        df, guessed_date, dates_found, source_total = _parse_hongwei(rows)
        note = ""
        unique_dates = sorted(set(dates_found))
        if len(unique_dates) > 1:
            note = f"這個檔案裡包含 {len(unique_dates)} 個不同日期（{'、'.join(unique_dates)}），已自動合併成一批，日期預設抓最後一筆，請視需要調整或分開處理。"
        return {
            "matched": True, "df": df, "guessed_date": guessed_date,
            "guessed_invoice": None, "vendor_label": "鴻緯圖書", "note": note,
            "source_total": source_total,
        }

    # 格式五：聯合新書分配清單（已填數量版）——用「序號＋條碼＋產品名稱＋
    # 應稅產品」這組關鍵字判斷（不要求一定要有「數量」字樣，因為店員常常
    # 直接把數字填進空白欄位、沒特別打標題），跟鴻緯圖書（序號＋書碼＋條碼
    # ＋折扣）跟聯合的進貨明細（表頭是「編號」不是「序號」）都不會搞混
    idx = _find_header_row(rows, ["序號", "條碼", "產品名稱", "應稅產品"])
    if idx is not None:
        df = _parse_lianhe_new_book_order(rows, idx)
        return {
            "matched": True, "df": df,
            "guessed_date": guess_date_from_filename(filename),
            "guessed_invoice": None, "vendor_label": "聯合新書分配清單",
            "note": "已自動篩選出有填寫數量的新書，其他沒訂的書已略過；這份清單沒有折扣/售價資訊，建議只勾選「マスタ登録」，不要跟一般進貨對帳單混在一起處理。",
            "source_total": None,
        }

    return {"matched": False}
