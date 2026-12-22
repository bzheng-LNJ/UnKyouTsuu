# -*- coding: utf-8 -*-
"""
三種輸出邏輯
============
每一種輸出都是獨立函式，畫面上用勾選框決定要跑哪幾個，
彼此不互相依賴，所以只選其中一種也完全沒問題。
"""

import math
import time
import pandas as pd
from openpyxl.utils import get_column_letter

from procurement.config import DAT_DEPT_CODE, MASTER_SHEETS, MASTER_FIELD_ORDER

# 暫存版マスタ登録試算表裡，「已經人工搬到正式系統」的紀錄所在分頁名稱。
# 如果之後想改分頁名稱，改這裡一個地方就好；分頁不存在時會靜靜跳過，不會出錯。
PROCESSED_WORKSHEET_NAME = "已處理"

# 「入力(輸入通路商)」下面「出版社名」欄位固定在 U 欄（第21欄），
# 跟 jan_col 設定無關，是獨立的一個欄位。
VENDOR_NAME_COL = 21


def round_half_up(x) -> int:
    """
    一般認知的四捨五入（0.5一律進位），不是 Python 內建 round() 的「四捨五入到偶數」。
    Python的 round(9672.5) 會因為9672是偶數而捨去變9672，跟一般人認知的
    四捨五入（應該進位成9673）不一致，金額核對這種場合容易造成誤會，所以
    金額相關的四捨五入都應該用這個函式，不要直接用內建的 round()。
    """
    if x is None or pd.isna(x):
        return 0
    return math.floor(x + 0.5) if x >= 0 else -math.floor(-x + 0.5)


def _safe_num(val, cast=float, default=0):
    """把可能是 NaN / None / 空字串的值安全轉成數字，避免 `NaN or 0` 這種寫法沒有真的擋掉 NaN 的問題"""
    if val is None or pd.isna(val):
        return default
    try:
        return cast(val)
    except (ValueError, TypeError):
        return default


def _clean_cell(v):
    """把 NaN／None 轉成空字串，避免送進 Google Sheets API 時出現
    'Out of range float values are not JSON compliant' 這種錯誤。
    任何欄位（不只是數字欄位）都可能因為來源資料是空的而變成 NaN，
    所以這裡對每一種型別都檢查，不只挑幾個欄位處理。"""
    if v is None:
        return ""
    if isinstance(v, float) and pd.isna(v):
        return ""
    return v


def _clean_block(block: list) -> list:
    """在整批資料送進 ws.update()／ws.append_rows() 之前，統一清過一次每一格"""
    return [[_clean_cell(cell) for cell in row] for row in block]


def classify_jan(jan: str) -> str:
    """978開頭歸類為書籍(book)，其餘（不管條碼開頭是什麼）一律歸類為other，
    不再有「unknown」被漏接、完全沒寫進マスタ登録的情況。"""
    jan = str(jan)
    return "book" if jan.startswith("978") else "other"


# ---------- 輸出1：對帳單（寫入雲端試算表） ----------

STATEMENT_HEADER = [
    "編號", "商品條碼", "書名", "出版社", "冊數", "定價", "折數", "售價", "小計金額", "總金額", "來源總金額(核對用)",
]


def _get_or_create_month_worksheet(sh, date_str: str):
    month = int(date_str.split(".")[1])
    title = f"{month}月對帳單"
    try:
        return sh.worksheet(title)
    except Exception:
        return sh.add_worksheet(title=title, rows=1000, cols=len(STATEMENT_HEADER) + 1)


def append_statement(gc, df: pd.DataFrame, date_str: str, spreadsheet_id: str, source_total: float = None) -> str:
    """
    把資料以區塊方式附加寫入當月對帳單分頁（格式：
    日期列 -> 表頭列 -> 逐筆商品列(小計金額) -> 稅額列 -> 總金額列），回傳結果訊息。
    「總金額」是獨立的一欄，只在最後一列（整批加總）才會有數字，
    逐筆商品列這一欄留白，避免跟每筆的「小計金額」搞混。

    spreadsheet_id：要寫入哪一份對帳單試算表（依「店家 × 經銷商」決定，見 config.STATEMENT_SHEETS）
    source_total：如果資料來源本身有標示總金額（例如從經銷商網站複製時抓到的），
                  會另外寫進「來源總金額」欄位放在總金額那一列旁邊，方便跟系統
                  自己逐筆加總算出來的數字互相核對；沒有這個資訊就留空（None）。
    """
    sh = gc.open_by_key(spreadsheet_id)
    ws = _get_or_create_month_worksheet(sh, date_str)

    existing = ws.get_all_values()
    has_content = any(any(cell.strip() for cell in row) for row in existing)
    start_row = len(existing) + 2 if has_content else 1

    block = [[date_str]]
    block.append(STATEMENT_HEADER)

    total = 0
    for idx, row in enumerate(df.itertuples(index=False), start=1):
        qty = _safe_num(row.數量, int, 0)
        price = _safe_num(row.定價, float, 0)
        sale_price = _safe_num(row.售價, float, 0)
        subtotal = _safe_num(row.小計, float, None)
        if subtotal is None:
            subtotal = sale_price * qty
        total += subtotal
        block.append([
            idx, row.商品條碼, row.商品名, row.出版社, qty,
            price, row.折扣, sale_price, subtotal, "", "",
        ])

    tax = 0
    grand_total = round_half_up(total + tax)
    block.append(["", "", "", "", "", "", "", "", "稅額", tax, ""])
    block.append(["", "", "", "", "", "", "", "", "總金額", grand_total, source_total if source_total is not None else ""])

    end_row = start_row + len(block) - 1
    ws.update(f"A{start_row}:K{end_row}", _clean_block(block), value_input_option="USER_ENTERED")

    msg = f"已寫入 {len(df)} 筆到「{ws.title}」分頁（第 {start_row} 列開始），總金額 {grand_total}。"
    if source_total is not None:
        rounded_source = round_half_up(source_total)
        if grand_total == rounded_source:
            msg += f" 與來源總金額（{rounded_source:,}）核對一致。"
        else:
            msg += f" ⚠️ 與來源總金額（{rounded_source:,}）不一致，差 {grand_total - rounded_source:,}，請確認資料有沒有漏抓或金額打錯。"

    return msg


# ---------- 輸出2：DAT 檔（產生內容，交由畫面下載） ----------

def build_dat_content(df: pd.DataFrame) -> str:
    """回傳 DAT 檔的文字內容（CRLF換行、Tab分隔，格式與原本程式一致）"""
    lines = []
    for row in df.itertuples(index=False):
        jan = str(row.商品條碼)
        dept_code = DAT_DEPT_CODE.get(jan[:3], "11")
        price = _safe_num(row.定價, int, 0)
        qty = _safe_num(row.數量, int, 0)
        lines.append("\t".join([
            dept_code,
            jan,
            " " * 13,
            f"{price:08d}",
            f"+{qty:04d}",
            " " * 13,
        ]))
    return "\r\n".join(lines) + "\r\n"


def build_dat_filename(date_str: str, invoice_tail: str, vendor: str = "") -> str:
    mmdd = date_str.replace(".", "")[4:]
    return f"{vendor}{mmdd}_{invoice_tail}.DAT"


# ---------- 輸出4：建檔下載（把目前表格原樣存成Excel，給貼上文字/手動輸入模式用）----------

def build_export_excel_bytes(df: pd.DataFrame) -> bytes:
    """把畫面上目前的表格（所有標準欄位）存成一份 Excel，回傳檔案的位元組內容供下載"""
    import io
    buf = io.BytesIO()
    df.to_excel(buf, index=False, sheet_name="進貨資料")
    return buf.getvalue()


# ---------- 輸出5：叫貨Excel（給寄信跟出版社叫貨用，只留4個欄位）----------

def build_order_excel_bytes(df: pd.DataFrame) -> bytes:
    """只保留 ISBN／書名／定價／數量 四欄，存成 Excel，給寄信跟出版社叫貨用"""
    import io
    order_df = pd.DataFrame({
        "ISBN": df["商品條碼"],
        "書名": df["商品名"],
        "定價": df["定價"],
        "數量": df["數量"],
    })
    buf = io.BytesIO()
    order_df.to_excel(buf, index=False, sheet_name="叫貨單")
    return buf.getvalue()


# ---------- 輸出3：マスタ登録（寫入雲端試算表） ----------

def ensure_header(ws, jan_col: int):
    if ws.row_values(1):
        return
    for offset, title in enumerate(MASTER_FIELD_ORDER):
        ws.update_cell(1, jan_col + offset, title)


def update_master_sheets(creds, df: pd.DataFrame, vendor_name: str = None) -> list[str]:
    """
    回傳每一類別（book/other）的執行結果訊息，方便畫面上逐項顯示。
    creds：google-auth的Credentials物件（見gsheets.get_credentials()），
    依每個類別在 config.MASTER_SHEETS 裡設定的 format 決定用哪種方式讀寫：
      - "google_sheet"：純血Google試算表，用Sheets API（gspread）
      - "xlsx_drive"：本質是.xlsx檔案，用Drive API（見master_xlsx.py）
    vendor_name：這批資料的經銷商/出版社名稱（Step 0選的經銷商，或選「各家
    出版社」時Step 2填的出版社名稱），會寫進固定的U欄（跟jan_col設定無關），
    表頭是「出版社名」。目前只有 google_sheet 路徑會寫這一欄；xlsx_drive
    路徑因為還沒實際在用，先沒有支援，之後真的要用再補。
    """
    import gspread
    from procurement import master_xlsx as master_xlsx

    messages = []
    groups = {"book": [], "other": []}
    for row in df.itertuples(index=False):
        groups[classify_jan(row.商品條碼)].append(row)

    for key in ("book", "other"):
        pending = groups[key]
        if not pending:
            continue

        cfg = MASTER_SHEETS[key]
        fmt = cfg.get("format", "google_sheet")

        if fmt == "xlsx_drive":
            items = [
                {"JAN": str(r.商品條碼), "商品名": r.商品名, "定價": _safe_num(r.定價, int, 0)}
                for r in pending
            ]
            try:
                msg = master_xlsx.update_master_xlsx(
                    creds, cfg["spreadsheet_id"], cfg["worksheet_name"], cfg.get("jan_col", 1), items
                )
                messages.append(f"[マスタ登録-{key}] {msg}")
            except Exception as e:
                messages.append(f"[錯誤] 寫入「{key}」マスタ登録（.xlsx）失敗：{e}")
            continue

        # ---- 以下是原本的 google_sheet 路徑 ----
        try:
            gc = gspread.authorize(creds)
            sh = gc.open_by_key(cfg["spreadsheet_id"])
            ws = sh.worksheet(cfg["worksheet_name"])
        except Exception as e:
            messages.append(f"[錯誤] 無法開啟「{key}」マスタ登録試算表或分頁：{e}")
            continue

        jan_col = cfg.get("jan_col", 1)

        MAX_RETRY = 3
        for attempt in range(1, MAX_RETRY + 1):
            try:
                ensure_header(ws, jan_col)
                existing_jans = set(ws.col_values(jan_col)[1:])

                # 如果有「已處理」分頁（存放已經人工搬到正式マスタ登録的紀錄），
                # 也一併算進「已存在」的JAN碼，避免這批貨的書之前已經處理過、
                # 卻又被當成新品重複塞進暫存表
                try:
                    processed_ws = sh.worksheet(PROCESSED_WORKSHEET_NAME)
                    existing_jans |= set(processed_ws.col_values(jan_col)[1:])
                except Exception:
                    pass  # 沒有這個分頁就當作沒有任何已處理紀錄，不影響原本邏輯

                rows_to_append = []
                for r in pending:
                    jan = str(r.商品條碼)
                    if jan in existing_jans:
                        continue
                    price = _safe_num(r.定價, int, 0)
                    title = _clean_cell(r.商品名)
                    rows_to_append.append([jan, title, "", 0, price, 0, 1, 4120, 78, "", ""])
                    existing_jans.add(jan)

                if rows_to_append:
                    start_row = len(ws.col_values(jan_col)) + 1
                    end_col_letter = get_column_letter(jan_col + len(MASTER_FIELD_ORDER) - 1)
                    start_col_letter = get_column_letter(jan_col)
                    cell_range = f"{start_col_letter}{start_row}:{end_col_letter}{start_row + len(rows_to_append) - 1}"
                    ws.update(cell_range, _clean_block(rows_to_append), value_input_option="USER_ENTERED")

                    if vendor_name:
                        u_letter = get_column_letter(VENDOR_NAME_COL)
                        vendor_range = f"{u_letter}{start_row}:{u_letter}{start_row + len(rows_to_append) - 1}"
                        vendor_block = [[vendor_name] for _ in rows_to_append]
                        ws.update(vendor_range, vendor_block, value_input_option="USER_ENTERED")
                        # U欄表頭是空的才補上「出版社名」，避免蓋掉你們原本可能已經
                        # 設計好的「入力(輸入通路商)」兩層表頭
                        if not ws.cell(1, VENDOR_NAME_COL).value:
                            ws.update_cell(1, VENDOR_NAME_COL, "出版社名")

                    messages.append(f"[マスタ登録-{key}] 新增 {len(rows_to_append)} 筆")
                else:
                    messages.append(f"[マスタ登録-{key}] 沒有新品需要登錄")
                break
            except Exception as e:
                if attempt < MAX_RETRY:
                    time.sleep(5)
                else:
                    messages.append(f"[錯誤] 寫入「{key}」マスタ登録失敗，已重試{MAX_RETRY}次：{e}")

    return messages
