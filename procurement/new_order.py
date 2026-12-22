# -*- coding: utf-8 -*-
"""
新書訂購（回寄經銷商的訂購單）
================================
有些經銷商（目前看到的是聯合）新書上市前會寄一份「新書分配清單」，
書店要在上面圈選要訂的新書、填數量，再把同一份檔案寄回去。

這跟「進貨」是完全不同的流程：這裡不會把資料整理成我們自己的標準欄位，
而是盡量保留原始檔案的所有欄位、格式、合併儲存格。大多數情況下清單裡
本來就已經留了一欄「數量」給書店填（只是空著），程式會直接找到這一欄
填數字進去；只有極少數清單完全沒有這一欄時，才會在最右邊多加一欄當備援。

流程：
  1. 上傳經銷商寄來的分配清單
  2. 畫面上顯示每一本書 + 一個可以輸入數量的欄位（其他資訊唯讀，避免不小心改到）
  3. 產生一份「原始檔案 + 填好數量」的新檔案，下載後直接當附件回信寄出

新增其他經銷商的類似格式時，理論上不太需要改這支程式（因為表頭欄位是
動態抓的，不是寫死順序），除非他們的清單結構特殊（例如像鴻緯圖書那種
多區塊格式），真的遇到再另外處理。
"""

import copy
import io

import openpyxl
import pandas as pd
import streamlit as st


def _find_header_row(ws, keywords=("序號", "條碼"), search_rows=15):
    """在前 search_rows 列裡，找出同時含有所有 keywords 的那一列，回傳列號；找不到回傳 None"""
    for r in range(1, min(search_rows, ws.max_row) + 1):
        values = {
            str(ws.cell(row=r, column=c).value).strip()
            for c in range(1, ws.max_column + 1)
            if ws.cell(row=r, column=c).value is not None
        }
        if all(k in values for k in keywords):
            return r
    return None


def _is_item_row(first_cell_value) -> bool:
    """判斷是不是一筆商品列：第一欄（序號）是不是數字"""
    if isinstance(first_cell_value, (int, float)):
        return True
    if isinstance(first_cell_value, str) and first_cell_value.strip().isdigit():
        return True
    return False


PREVIEW_FIELDS = ["序號", "類別", "條碼", "產品名稱", "出版社", "定價", "預定上市日", "新品促銷"]


def parse_allocation_sheet(uploaded_file):
    """
    讀取經銷商寄來的新書分配清單。
    回傳 dict：
        preview_df：給畫面顯示、輸入訂購數量用的表格
        ws_rows：跟 preview_df 每一列對應的「實際工作表列號」（之後寫回原始檔案要用）
        header_row, last_col：表頭列號、原始資料最後一欄的欄號
        qty_col：清單裡原本就有的「數量」欄位在第幾欄；如果原始檔案沒有這欄，
                 是 None（表示之後輸出時要另外加一欄，而不是覆蓋既有欄位）
        raw_bytes：原始檔案內容（保留給輸出時用，確保格式不跑掉）
        filename：原始檔名
    找不到看得懂的表頭時回傳 None。
    """
    raw_bytes = uploaded_file.getvalue()
    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True)
    ws = wb.active

    header_row = _find_header_row(ws)
    if header_row is None:
        return None

    header = [ws.cell(row=header_row, column=c).value for c in range(1, ws.max_column + 1)]
    col_index = {str(h).strip(): i + 1 for i, h in enumerate(header) if h is not None}
    qty_col = col_index.get("數量")

    records = []
    ws_rows = []
    r = header_row + 1
    while r <= ws.max_row:
        first_val = ws.cell(row=r, column=1).value
        if not _is_item_row(first_val):
            break
        record = {}
        for label in PREVIEW_FIELDS:
            c = col_index.get(label)
            record[label] = ws.cell(row=r, column=c).value if c else None
        record["訂購數量"] = None
        records.append(record)
        ws_rows.append(r)
        r += 1

    preview_df = pd.DataFrame(records)
    return {
        "preview_df": preview_df,
        "ws_rows": ws_rows,
        "header_row": header_row,
        "last_col": ws.max_column,
        "qty_col": qty_col,
        "raw_bytes": raw_bytes,
        "filename": getattr(uploaded_file, "name", "新書分配清單.xlsx"),
    }


def build_return_file(raw_bytes: bytes, header_row: int, last_col: int, qty_col, ws_rows: list, quantities: list) -> bytes:
    """
    把訂購數量寫回原始檔案：
      - 如果原始檔案本來就有「數量」欄（qty_col 有值）：直接把數字填進那一欄既有
        的儲存格，其他什麼都不動──這是最常見的情況（例如聯合的分配清單本來就
        留了這一欄給書店填）。
      - 如果原始檔案沒有這一欄（qty_col 是 None）：在最右邊多加一欄「訂購數量」
        （黃色底色標示，方便經銷商一眼看到），當作備援機制。
    不論哪種情況，其他所有欄位、格式、合併儲存格都完全不動。
    """
    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes))
    ws = wb.active

    if qty_col is None:
        qty_col = last_col + 1
        header_cell = ws.cell(row=header_row, column=qty_col, value="訂購數量")
        ref_cell = ws.cell(row=header_row, column=last_col)
        header_cell.font = copy.copy(ref_cell.font)
        header_cell.border = copy.copy(ref_cell.border)
        header_cell.alignment = copy.copy(ref_cell.alignment)
        header_cell.fill = openpyxl.styles.PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        ws.column_dimensions[openpyxl.utils.get_column_letter(qty_col)].width = 12

    total = 0
    for ws_row, qty in zip(ws_rows, quantities):
        if qty and qty > 0:
            ws.cell(row=ws_row, column=qty_col, value=int(qty))
            total += int(qty)

    # 如果清單本身有「總計」列，順便把總訂購量填進去
    for r in range(ws_rows[-1] + 1, ws.max_row + 1):
        if str(ws.cell(row=r, column=1).value or "").strip() == "總計":
            ws.cell(row=r, column=qty_col, value=total)
            break

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def render_new_order():
    """Streamlit 畫面：整個「新書訂購」功能的進入點，被 app.py 呼叫。"""
    st.subheader("📖 新書訂購（回寄經銷商）")
    st.caption("上傳經銷商寄來的新書分配清單，填好要訂的數量，產生一份可以直接回信附件寄出的檔案。")

    uploaded = st.file_uploader("上傳新書分配清單（xlsx）", type=["xlsx"], key="new_order_upload")
    if uploaded is None:
        return

    cache_key = f"new_order_parsed_{uploaded.name}_{uploaded.size}"
    if cache_key not in st.session_state:
        parsed = parse_allocation_sheet(uploaded)
        if parsed is None:
            st.error("這個檔案的表頭格式看不懂（找不到「序號」「條碼」這類欄位），暫時無法處理，麻煩把檔案給我，我幫你加進解析規則。")
            return
        st.session_state[cache_key] = parsed
    parsed = st.session_state[cache_key]

    if parsed["qty_col"] is None:
        st.info("這份清單原本沒有「數量」欄，會在最右邊另外加一欄「訂購數量」。")
    st.success(f"讀到 {len(parsed['preview_df'])} 本新書，請在最右邊「訂購數量」欄位填要訂的數量，不訂的留空即可。")

    edited = st.data_editor(
        parsed["preview_df"],
        use_container_width=True,
        disabled=PREVIEW_FIELDS,  # 只有「訂購數量」欄可以編輯，避免不小心改到書名/條碼等原始資料
        column_config={
            "訂購數量": st.column_config.NumberColumn(min_value=0, step=1),
        },
        key=f"new_order_editor_{uploaded.name}",
    )

    order_count = int((edited["訂購數量"].fillna(0) > 0).sum())
    total_qty = int(edited["訂購數量"].fillna(0).sum())
    st.caption(f"目前已勾選 {order_count} 本、共 {total_qty} 冊。")

    if st.button("📩 產生回寄檔案", type="primary", disabled=order_count == 0):
        quantities = edited["訂購數量"].fillna(0).tolist()
        result_bytes = build_return_file(
            parsed["raw_bytes"], parsed["header_row"], parsed["last_col"],
            parsed["qty_col"], parsed["ws_rows"], quantities,
        )
        out_name = parsed["filename"].rsplit(".", 1)[0] + "_訂購.xlsx"
        st.download_button(
            "⬇️ 下載回寄檔案：" + out_name,
            data=result_bytes,
            file_name=out_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        st.success("檔案已產生，下載後可以直接當附件回信寄給經銷商窗口。")
