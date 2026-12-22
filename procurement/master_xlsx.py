# -*- coding: utf-8 -*-
"""
マスタ登録（正式版 .xlsx，存在 Google Drive 上）
====================================================
公司正式使用的マスタ登録檔案，本質上是一份 Excel（.xlsx）檔案，只是放在
Google Drive 上用「Office 相容編輯」的方式給大家共同編輯——它不是「純血」
的 Google 試算表格式，所以 Sheets API（gspread）沒辦法對它讀寫（會出現
「This operation is not supported for this document. The document must
not be an Office file」這種錯誤）。

解法是改用 Google Drive API：不管檔案是不是「純血」試算表格式，Drive API
都可以把它當一般檔案，整份下載下來、修改、再整份上傳覆蓋回去——概念上
跟 new_order.py 處理「新書分配清單」的方式一樣（下載→用openpyxl修改→
產生新檔案），差別只在這裡的「下載」跟「上傳」是直接對著 Google Drive
上的同一個檔案做，不需要使用者手動下載/上傳。

流程：
  1. download_drive_file()：把 Drive 上的檔案整個下載下來（原始位元組）
  2. 用 openpyxl 打開、檢查已有的 JAN 碼、附加新的商品列（邏輯沿用
     outputs.py 原本 update_master_sheets 的欄位規則）
  3. upload_drive_file()：把修改後的內容整個上傳覆蓋回同一個檔案

⚠️ 這支程式目前還沒有拿真實的正式マスタ登録檔案測試過實際的表格結構
（表頭列在第幾列、欄位順序是否跟原本 Sheets 版一致），第一次實際使用
時很可能需要依照真實檔案的樣子調整 _find_jan_column() 這類細節。
"""

import io

import openpyxl
from google.auth.transport.requests import Request

from procurement.config import MASTER_FIELD_ORDER

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def _get_access_token(creds) -> str:
    """確保憑證是有效的，回傳可以直接放進Authorization header的存取權杖"""
    if not creds.valid:
        creds.refresh(Request())
    return creds.token


def download_drive_file(creds, file_id: str) -> bytes:
    """從 Google Drive 下載檔案的原始內容（不管它是不是純血試算表格式）"""
    import requests

    token = _get_access_token(creds)
    url = f"https://www.googleapis.com/drive/v3/files/{file_id}?alt=media"
    r = requests.get(url, headers={"Authorization": f"Bearer {token}"}, timeout=60)
    r.raise_for_status()
    return r.content


def upload_drive_file(creds, file_id: str, content: bytes, mime_type: str = XLSX_MIME):
    """把修改後的內容整個上傳覆蓋回 Google Drive 上的同一個檔案（檔案ID、分享連結都不會變）"""
    import requests

    token = _get_access_token(creds)
    url = f"https://www.googleapis.com/upload/drive/v3/files/{file_id}?uploadType=media"
    r = requests.patch(
        url,
        headers={"Authorization": f"Bearer {token}", "Content-Type": mime_type},
        data=content,
        timeout=60,
    )
    r.raise_for_status()
    return r.json()


def _find_jan_column(ws, expected_col: int, header_search_rows: int = 5) -> int:
    """
    確認 JAN 碼欄位的實際位置。優先使用 config 裡設定的 expected_col；
    如果那一欄的表頭看起來不像 JAN 相關欄位，就掃描前幾列找找看
    「JAN」「JANコード」這類關鍵字在哪一欄，找不到才退回用 expected_col。
    這是為了防呆：萬一正式檔案的實際欄位順序跟 config 裡假設的不一樣。
    """
    for r in range(1, min(header_search_rows, ws.max_row) + 1):
        val = ws.cell(row=r, column=expected_col).value
        if val and "JAN" in str(val).upper():
            return expected_col
    for r in range(1, min(header_search_rows, ws.max_row) + 1):
        for c in range(1, ws.max_column + 1):
            val = ws.cell(row=r, column=c).value
            if val and "JAN" in str(val).upper():
                return c
    return expected_col


def update_master_xlsx(creds, file_id: str, worksheet_name: str, jan_col: int, items: list) -> str:
    """
    把有效的商品資料寫進 Google Drive 上的正式 マスタ登録.xlsx。
    items：list of dict，至少要有 JAN、商品名、定價 三個key（沿用 outputs.py
    的商品 row 格式）。只會新增「目前檔案裡還沒有的JAN碼」，已存在的略過，
    避免重複登錄。
    回傳一句給畫面顯示的結果訊息。
    """
    raw_bytes = download_drive_file(creds, file_id)
    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes))
    ws = wb[worksheet_name] if worksheet_name in wb.sheetnames else wb.active

    jan_col = _find_jan_column(ws, jan_col)

    existing_jans = set()
    last_row = 1
    for r in range(2, ws.max_row + 1):
        val = ws.cell(row=r, column=jan_col).value
        if val is None or str(val).strip() == "":
            break
        existing_jans.add(str(val).strip())
        last_row = r

    added = 0
    for it in items:
        jan = str(it["JAN"]).strip()
        if jan in existing_jans:
            continue
        last_row += 1
        price = it.get("定價") or 0
        row_values = [jan, it.get("商品名", ""), "", 0, price, 0, 1, 4120, 78, "", ""]
        for offset, val in enumerate(row_values[: len(MASTER_FIELD_ORDER)]):
            ws.cell(row=last_row, column=jan_col + offset, value=val)
        existing_jans.add(jan)
        added += 1

    if added == 0:
        return "沒有新品項需要登錄（都已經存在於マスタ登録裡）。"

    buf = io.BytesIO()
    wb.save(buf)
    upload_drive_file(creds, file_id, buf.getvalue())
    return f"已新增 {added} 筆到マスタ登録（正式 .xlsx 檔案）。"
