# -*- coding: utf-8 -*-
"""
設定檔
======
請依照你實際的雲端試算表，把下面「請填入...」的地方換成正確的值。
試算表ID的取得方式：打開雲端試算表，網址列會長得像
https://docs.google.com/spreadsheets/d/【這一串就是ID】/edit
"""

# ---- 目前支援的店家 ----
# 之後要新增店家（例如高雄店），只要：
#   1. 在這個 list 加一行店名
#   2. 在下面 STATEMENT_SHEETS 裡新增一組該店的對帳單試算表設定
# 不需要改動其他任何程式碼。
STORES = ["南港店", "明曜店"]

# ---- 目前支援的經銷商/出版社 ----
# 之後要新增經銷商，只要：
#   1. 在這個 list 加一行名稱
#   2. 在下面 STATEMENT_SHEETS 裡，每間店底下都新增這個經銷商的試算表設定
VENDORS = ["聯合", "楨德", "大和", "鴻緯", "各家出版社"]

# ---- 對帳單：每間店 × 每個經銷商，各自都要一份獨立的雲端試算表 ----
# 建議每組都另外開一份新的雲端試算表專門存對帳單（不要跟マスタ登録共用）。
STATEMENT_SHEETS = {
    "南港店": {
        "聯合": "請填入（ID 放在 Secrets 的 [procurement_sheets]）",
        "楨德": "請填入（ID 放在 Secrets 的 [procurement_sheets]）",
        "大和": "請填入（ID 放在 Secrets 的 [procurement_sheets]）",
        "鴻緯": "請填入（ID 放在 Secrets 的 [procurement_sheets]）",
    },
    "明曜店": {
        "聯合": "請填入 明曜店-聯合 對帳單試算表的ID",
        "楨德": "請填入 明曜店-楨德 對帳單試算表的ID",
        "大和": "請填入 明曜店-大和 對帳單試算表的ID",
        "鴻緯": "請填入 明曜店-鴻緯 對帳單試算表的ID",
    },
}

# ---- マスタ登録要寫入的雲端試算表（目前兩間店共用同一份，之後如果要分店，
#      可以比照 STATEMENT_SHEETS 的做法改成 {店名: {...}} 的結構）----
# ---- マスタ登録要寫入的雲端試算表（目前兩間店共用同一份，之後如果要分店，
#      可以比照 STATEMENT_SHEETS 的做法改成 {店名: {...}} 的結構）----
# format 欄位決定用哪一套技術讀寫：
#   "google_sheet"：純血的 Google 試算表格式，用 Sheets API（gspread）讀寫
#   "xlsx_drive"：本質上是 Excel(.xlsx) 檔案（例如公司正式使用的那份），
#                 Sheets API 打不進去，改用 Drive API 直接讀寫檔案內容
#                 （見 master_xlsx.py）
MASTER_SHEETS = {
    "book": {
        "spreadsheet_id": "請填入（ID 放在 Secrets 的 [procurement_sheets]）",
        "worksheet_name": "工作表1",
        "jan_col": 2,
        "format": "google_sheet",
    },
    "other": {
        "spreadsheet_id": "請填入（ID 放在 Secrets 的 [procurement_sheets]）",
        "worksheet_name": "工作表1",
        "jan_col": 2,
        "format": "google_sheet",
    },
}

# ---- DAT 檔部門代碼對應（JAN碼開頭三碼 -> 部門代碼）----
DAT_DEPT_CODE = {
    "978": "11",
    "471": "03",
}

# ---- マスタ登録欄位順序（沿用原本程式）----
MASTER_FIELD_ORDER = [
    "JANコード", "商品名", "商品名ヨミ", "部門売価", "本体価格",
    "税区分", "税率コード", "レジ大分類コード", "レジ中分類コード",
    "C分類コード", "雑誌コード",
]

# ---- Google OAuth 登入快取檔路徑（本機測試用）----
# 執行 setup_google_login.py 產生。部署到 Streamlit Community Cloud 時，
# 改用 st.secrets["google_oauth_token"]，不需要這個檔案本身（詳見 README.md）。
TOKEN_FILE = "token.json"

# ---- 統一的資料欄位（畫面上表格的欄位、順序）----
# 如果之後要增減欄位，改這裡跟 data_io.py 裡的預設值即可。
TARGET_COLUMNS = ["商品條碼", "商品名", "出版社", "數量", "定價", "折扣", "售價", "小計"]

# 數值型欄位（用來做型別轉換與驗證）
NUMERIC_COLUMNS = ["數量", "定價", "折扣", "售價", "小計"]

# ---- 退書登表：所有中文出版社與經銷商共用的「退貨試算表」----
# 另外開一份新的 Google 試算表專門放退貨資料即可；程式會依出版社／經銷商名稱
# 自動建立同名分頁（例如「聯合」「楨德」「某某出版社」），每批退貨一段一段往下接。
RETURN_SPREADSHEET_ID = "請填入（ID 放在 Secrets 的 [procurement_sheets]）"


# =============================================================================
# 第四個 app：試算表 ID 一律放在 Secrets（repo 是公開的，程式碼裡不放任何 ID）
# =============================================================================
# 上面 STATEMENT_SHEETS、MASTER_SHEETS、RETURN_SPREADSHEET_ID 的 ID 都是空的，
# 由 Secrets 的 [procurement_sheets] 填入；沒填的就不會寫入（畫面會提示要補設定）。
# 測試期間填「複本」的 ID；正式上線時改成正式的 ID，並在 Secrets 加上 env = "production"。
#
#   [procurement_sheets]
#   master_book  = "仮中マ 書籍表的 ID"
#   master_other = "仮中マ 非書籍表的 ID"
#   returns      = "退貨試算表的 ID"
#   [procurement_sheets.statements."南港店"]
#   "聯合" = "南港店-聯合 對帳單的 ID"
#   ...


def _apply_secrets():
    global RETURN_SPREADSHEET_ID
    try:
        import streamlit as st
        ov = st.secrets.get("procurement_sheets", {}) or {}
        ov = {k: (dict(v) if hasattr(v, "keys") else v) for k, v in dict(ov).items()}
    except Exception:                      # 沒有 Secrets 檔：全部不寫入
        ov = {}
    for store, vendors in dict(ov.get("statements", {})).items():
        STATEMENT_SHEETS.setdefault(store, {}).update({k: str(v) for k, v in dict(vendors).items()})
    for kind in ("book", "other"):
        if ov.get(f"master_{kind}"):
            MASTER_SHEETS[kind]["spreadsheet_id"] = str(ov[f"master_{kind}"])
    if ov.get("returns"):
        RETURN_SPREADSHEET_ID = str(ov["returns"])


_apply_secrets()
