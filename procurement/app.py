# -*- coding: utf-8 -*-
"""
聯合進貨自動化 — Web App（Phase 1＋，多經銷商格式版）
========================================================
執行方式：
    streamlit run app.py

畫面流程：
  1. 選擇輸入模式（上傳Excel／貼上文字／手動輸入）
     上傳時會先嘗試自動辨識經銷商格式（見 importers.py），認得出來就直接
     跳到 Step 2；認不出來的格式，多一步「確認欄位對應」讓使用者手動指定。
  2. 在可編輯表格檢查、修改資料（可選：自動查詢缺少的書名）
  3. 勾選要產生哪些輸出，按下按鈕執行
"""

from datetime import datetime

import pandas as pd
import streamlit as st

from procurement.config import TARGET_COLUMNS, STORES, VENDORS, STATEMENT_SHEETS
from procurement import data_io as data_io
from procurement import outputs as outputs
from procurement import new_order as new_order
from procurement import return_entry as return_entry

# （第四個 app：頁面設定統一在 streamlit_app.py）
st.title("📚 中文書進貨自動化")

# ---------------------------------------------------------------------------
# 功能選擇：進貨作業（原本三步驟流程） vs 新書訂購（回寄經銷商）
# 這兩個是完全獨立的工作流程，選了「新書訂購」的話，畫面顯示完就結束
# （st.stop()），不會往下執行進貨作業那一整套邏輯。
# ---------------------------------------------------------------------------
top_mode = st.radio(
    "功能",
    ["📥 進貨作業", "📖 新書訂購（回寄經銷商）", "↩️ 退書登表"],
    horizontal=True,
    label_visibility="collapsed",
)
st.divider()

if top_mode == "📖 新書訂購（回寄經銷商）":
    new_order.render_new_order()
    st.stop()

if top_mode == "↩️ 退書登表":
    return_entry.render_return_entry()
    st.stop()

# ---------------------------------------------------------------------------
# 以下是「進貨作業」的完整流程（Step 0～3）
# ---------------------------------------------------------------------------

# ---------------------------------------------------------------------------
# Session state 初始化
# ---------------------------------------------------------------------------
if "standard_df" not in st.session_state:
    st.session_state.standard_df = None
if "date_str" not in st.session_state:
    st.session_state.date_str = datetime.today().strftime("%Y.%m.%d")
if "invoice_tail" not in st.session_state:
    st.session_state.invoice_tail = ""
if "publisher_name" not in st.session_state:
    st.session_state.publisher_name = ""
if "source_total" not in st.session_state:
    st.session_state.source_total = None

# ---------------------------------------------------------------------------
# Step 0：選擇店家與經銷商（決定對帳單要寫進哪一份試算表）
# ---------------------------------------------------------------------------
st.header("Step 0　選擇店家與經銷商")
store_col, vendor_col = st.columns(2)
with store_col:
    selected_store = st.selectbox("目前操作的店家", STORES)
with vendor_col:
    selected_vendor = st.selectbox("這批資料的經銷商／出版社", VENDORS)
st.caption(f"對帳單會寫入「{selected_store} × {selected_vendor}」專屬的試算表，其他店家/經銷商的資料不會受影響。")

# ---------------------------------------------------------------------------
# Step 1：選擇輸入模式
# ---------------------------------------------------------------------------
st.header("Step 1　選擇輸入模式")
mode = st.radio(
    "資料來源",
    ["上傳 Excel 檔案", "貼上文字（從網站複製）", "手動輸入 / 空白表格"],
    horizontal=True,
    label_visibility="collapsed",
)

raw_df = None

if mode == "上傳 Excel 檔案":
    uploaded = st.file_uploader("選擇經銷商的進貨明細 xlsx／xls／DAT 檔", type=["xlsx", "xls", "dat", "DAT"])
    if uploaded is not None:
        result = data_io.read_excel_upload(uploaded)

        # 只在「這是一個新檔案」時才覆蓋 source_total，避免每次畫面重整
        # （例如在Step 2打字）都把使用者手動輸入/調整過的值蓋掉
        file_identity = f"{uploaded.name}_{uploaded.size}"
        if st.session_state.get("_last_upload_identity") != file_identity:
            st.session_state._last_upload_identity = file_identity
            st.session_state.source_total = result.get("source_total")

        if result["matched"]:
            # 認得出來的經銷商格式：不需要手動對應欄位，直接進 Step 2
            st.session_state.standard_df = data_io.coerce_numeric(result["df"])
            if result.get("guessed_date"):
                st.session_state.date_str = result["guessed_date"]
            if result.get("guessed_invoice"):
                st.session_state.invoice_tail = result["guessed_invoice"]

            msg = f"✅ 已自動辨識為「{result['vendor_label']}」格式，讀取 {len(result['df'])} 筆商品。"
            st.success(msg)
            if result.get("note"):
                st.info(result["note"])
        else:
            raw_df = result["df"]
            st.session_state.date_str = result["guessed_date"]
            st.warning("這個檔案的版面還不在系統認得的格式清單裡，請在下方手動對應欄位（沒關係，一樣可以繼續）。")
            st.dataframe(raw_df.head(10), width='stretch')

elif mode == "貼上文字（從網站複製）":
    st.markdown(
        "<div style='background-color:#FFF3CD;border:1px solid #FFD966;"
        "border-radius:6px;padding:10px 14px;margin-bottom:8px;"
        "font-size:16px;font-weight:600;color:#7A5B00;'>"
        "📌 貼上內容後，請按鍵盤上的 <u>Ctrl + Enter</u>（Mac 是 ⌘ + Enter）才會套用，"
        "不是點旁邊空白處！"
        "</div>",
        unsafe_allow_html=True,
    )
    pasted = st.text_area(
        "把從出貨網站複製的表格內容貼在這裡（保留原本的欄位分隔，不用自己調整格式）",
        height=200,
    )
    st.caption("↑ 貼上後別忘了按 Ctrl + Enter 才會生效")
    if pasted.strip():
        parsed = data_io.parse_pasted_text(pasted)
        raw_df = parsed["df"]

        # 只在「這是新貼上的內容」時才覆蓋 source_total，避免每次畫面重整
        # （例如在Step 2打字）都把使用者手動輸入/調整過的值蓋掉
        paste_identity = hash(pasted)
        if st.session_state.get("_last_paste_identity") != paste_identity:
            st.session_state._last_paste_identity = paste_identity
            st.session_state.source_total = parsed.get("source_total")

        st.success(f"已解析出 {len(raw_df)} 列資料")
        if parsed.get("source_total") is not None:
            st.caption(f"📎 從貼上內容裡抓到來源總金額：{parsed['source_total']:,.0f}（會在Step 2跟系統算出來的總金額互相核對）")
        st.dataframe(raw_df.head(10), width='stretch')

else:  # 手動輸入
    st.info("下方是空白表格，可直接打字輸入，也可以整塊貼上從 Excel 複製的內容。")
    if st.session_state.standard_df is None:
        st.session_state.standard_df = data_io.empty_manual_df()

# ---------------------------------------------------------------------------
# Step 1.5：欄位對應（僅認不出格式的上傳檔案／貼上文字模式需要）
# ---------------------------------------------------------------------------
if raw_df is not None and not raw_df.empty:
    st.header("Step 1.5　確認欄位對應")
    st.caption("系統已嘗試自動猜測，請確認每個標準欄位對應到原始資料的哪一欄；用不到的欄位選「(不使用)」。")

    guessed_mapping = data_io.guess_mapping(list(raw_df.columns))
    options = ["(不使用)"] + list(raw_df.columns)

    mapping = {}
    cols = st.columns(3)
    for i, target in enumerate(TARGET_COLUMNS):
        default = guessed_mapping.get(target, "(不使用)")
        default_idx = options.index(default) if default in options else 0
        with cols[i % 3]:
            mapping[target] = st.selectbox(f"{target} ←", options, index=default_idx, key=f"map_{target}")

    if st.button("套用欄位對應，產生可編輯表格", type="primary"):
        standardized = data_io.apply_mapping(raw_df, mapping)
        st.session_state.standard_df = data_io.coerce_numeric(standardized)
        st.rerun()

# ---------------------------------------------------------------------------
# Step 2：可編輯資料表
# ---------------------------------------------------------------------------
if st.session_state.standard_df is not None:
    st.header("Step 2　檢查與編輯資料")

    st.caption("以下幾項是這一整批資料共用的資訊（不是逐筆商品的欄位），只需要填一次，都是選填。")

    if selected_vendor == "各家出版社":
        publisher_name_input = st.text_input(
            "出版社名稱（會用來命名輸出的檔名，例如「時報文化」，選填）",
            value=st.session_state.publisher_name,
        )
        st.session_state.publisher_name = publisher_name_input
    else:
        st.session_state.publisher_name = ""

    date_col, tail_col = st.columns(2)
    with date_col:
        date_input = st.text_input(
            "本批資料的日期（給對帳單與DAT檔用，格式 YYYY.MM.DD）",
            value=st.session_state.date_str,
        )
        st.session_state.date_str = date_input
    with tail_col:
        tail_input = st.text_input(
            "訂單編號（會用來命名輸出的檔名，例如發票號或發票號末3碼，可自訂）",
            value=st.session_state.invoice_tail,
        )
        st.session_state.invoice_tail = tail_input

    edited_df = st.data_editor(
        st.session_state.standard_df,
        num_rows="dynamic",
        width='stretch',
        key="proc_editor",          # 第四個 app：避免跟查詢系統的登錄者（session_state.editor）撞名
    )
    st.session_state.standard_df = edited_df

    # -----------------------------------------------------------------
    # 自動查詢缺少的書名（給只有 ISBN/定價/數量 沒有書名的資料用）
    # -----------------------------------------------------------------
    missing_title_count = int(
        (edited_df["商品名"].isna() | (edited_df["商品名"].astype(str).str.strip() == "")).sum()
    )
    if missing_title_count > 0:
        st.warning(f"⚠️ 有 {missing_title_count} 筆資料沒有書名。")
        from procurement import catalog_lookup as catalog_lookup
        _c1, _c2 = st.columns([3, 1])
        with _c2:
            if st.button("🔄 重新載入書目資料庫"):
                catalog_lookup.load(force=True)
        _stt = catalog_lookup.status()
        if _stt["rows"]:
            _c1.caption(f"自家書目資料庫：{_stt['rows']} 筆" + (f"（最近一次更新失敗，使用舊檔：{_stt['error']}）" if _stt["error"] else ""))
        elif _stt["error"]:
            _c1.caption(f"自家書目資料庫未啟用：{_stt['error']}")
        if st.button(f"🔍 自動查詢缺少書名的書籍（共 {missing_title_count} 筆，可能需要一點時間）"):
            progress = st.progress(0, text="準備開始查詢...")

            def _update_progress(done, total, isbn):
                progress.progress(done / total, text=f"正在查詢第 {done}/{total} 本（ISBN：{isbn}）...")

            updated_df, filled, not_found = data_io.fill_missing_titles(edited_df, _update_progress)
            progress.empty()

            st.session_state.standard_df = updated_df
            src_txt = "、".join(f"{k} {v} 筆" for k, v in data_io.last_fill_stats.items())
            st.success(f"查詢完成，成功補上 {filled} 筆書名" + (f"（來源：{src_txt}）" if src_txt else "") + "。")
            if not_found:
                st.warning("以下 ISBN 三個來源都查不到，請自己手動填書名：\n\n" + "、".join(not_found))
            st.rerun()

    final_df = data_io.coerce_numeric(st.session_state.standard_df).dropna(how="all")
    errors = data_io.validate(final_df)

    if errors:
        st.warning("有幾個地方需要留意（仍可繼續產生輸出，但建議先確認）：\n\n" + "\n".join(f"- {e}" for e in errors))
    else:
        st.success("資料檢查沒問題。")

    computed_total = float(final_df["小計"].fillna(0).sum()) if not final_df.empty else 0.0
    st.session_state.source_total = st.number_input(
        "本批發票/單據上的總金額（選填，用於核對；有自動抓到的話會預填，也可以手動輸入或修改，例如手動輸入模式可以直接照發票打）",
        min_value=0.0,
        value=float(st.session_state.source_total or 0),
        step=1.0,
    )
    if st.session_state.source_total > 0:
        rounded_computed = outputs.round_half_up(computed_total)
        rounded_source = outputs.round_half_up(st.session_state.source_total)
        if rounded_computed == rounded_source:
            st.success(f"✅ 總金額核對一致：填寫的總金額 {rounded_source:,}，逐筆加總 {rounded_computed:,}。")
        else:
            st.error(
                f"⚠️ 總金額對不上：填寫的總金額 {rounded_source:,}，"
                f"逐筆加總 {rounded_computed:,}，差 {rounded_computed - rounded_source:,}，請檢查有沒有漏抓或金額打錯的資料列。"
            )
    else:
        st.caption("目前沒有填寫總金額可供核對（選填，不影響輸出）。")

    # -----------------------------------------------------------------
    # Step 3：選擇要產生的輸出
    # -----------------------------------------------------------------
    st.header("Step 3　選擇要產生的輸出")

    is_publishers = selected_vendor == "各家出版社"

    if is_publishers:
        # 各家出版社不需要對帳單、也不需要叫貨Excel，永遠顯示這三種即可
        cols = st.columns(3)
        do_statement = False
        do_dat = cols[0].checkbox("💾 DAT檔（下載到本機）", value=True)
        do_master = cols[1].checkbox("☁️ マスタ登録（寫入雲端試算表，書籍/其他都會處理）", value=True)
        do_order = False
        do_export = cols[2].checkbox("📁 建檔下載（存整批資料）", value=True)
    else:
        show_export = mode in ("貼上文字（從網站複製）", "手動輸入 / 空白表格")
        cols = st.columns(5 if show_export else 4)
        do_statement = cols[0].checkbox("📒 對帳單（寫入雲端試算表）", value=True)
        do_dat = cols[1].checkbox("💾 DAT檔（下載到本機）", value=True)
        do_master = cols[2].checkbox("☁️ マスタ登録（寫入雲端試算表）", value=True)
        do_order = cols[3].checkbox("📧 叫貨Excel（供寄信用）", value=False)
        do_export = False
        if show_export:
            do_export = cols[4].checkbox("📁 建檔下載（存整批資料）", value=False)

    # 輸出檔名用：各家出版社優先用Step2填的出版社名稱，沒填就退回經銷商名稱
    name_for_files = st.session_state.publisher_name.strip() if is_publishers and st.session_state.publisher_name.strip() else selected_vendor

    # 同步到中文書籍查詢系統（Secrets 有 [catalog_db] 且含 token 時才顯示）
    from procurement import catalog_sync as catalog_sync
    sync_ready = catalog_sync.get_config() is not None
    do_sync = False
    if sync_ready:
        do_sync = st.checkbox(
            f"🔎 同步到中文書籍查詢系統・{selected_store}母檔（只補空白；出版社填「{name_for_files}」）", value=True,
            help="只處理 978／979 開頭的書籍。查詢系統沒有的書會新增；已經有的書只補原本空白的欄位，"
                 "已整理好的類別、書名、出版社都不會被改動。")

    if st.button("執行所選輸出", type="primary", disabled=final_df.empty):
        chosen = [do_statement, do_dat, do_master, do_order, do_export, do_sync]
        if not any(chosen):
            st.warning("請至少勾選一種輸出方式。")
        else:
            gc = None
            creds = None
            if do_statement or do_master:
                try:
                    from procurement import gsheets as gsheets
                    creds = gsheets.get_credentials()
                    gc = gsheets.get_gspread_client()
                except Exception as e:
                    st.error(f"無法連線 Google，對帳單／マスタ登録都會跳過：{e}")

            if do_statement and gc is not None:
                spreadsheet_id = STATEMENT_SHEETS.get(selected_store, {}).get(selected_vendor)
                if not spreadsheet_id or spreadsheet_id.startswith("請填入"):
                    st.error(
                        f"「{selected_store} × {selected_vendor}」還沒有設定對帳單試算表ID，"
                        "請到 config.py 的 STATEMENT_SHEETS 裡補上（跳過對帳單輸出）。"
                    )
                else:
                    with st.spinner("正在寫入對帳單..."):
                        try:
                            msg = outputs.append_statement(
                                gc, final_df, st.session_state.date_str, spreadsheet_id,
                                source_total=(st.session_state.source_total or None),
                            )
                            st.success(f"對帳單（{selected_store}／{selected_vendor}）：{msg}")
                        except Exception as e:
                            st.error(f"對帳單寫入失敗：{e}")

            if do_dat:
                content = outputs.build_dat_content(final_df)
                filename = outputs.build_dat_filename(
                    st.session_state.date_str, st.session_state.invoice_tail or "000", name_for_files
                )
                st.download_button(
                    "⬇️ 下載 DAT 檔：" + filename,
                    data=content.encode("utf-8"),
                    file_name=filename,
                    mime="text/plain",
                    key="dl_dat",
                )
                st.success("DAT 檔已產生，點上方按鈕下載。")

            if do_master and creds is not None:
                with st.spinner("正在比對並寫入マスタ登録..."):
                    try:
                        messages = outputs.update_master_sheets(creds, final_df, vendor_name=name_for_files)
                        for m in messages:
                            st.write(m)
                    except Exception as e:
                        st.error(f"マスタ登録處理失敗：{e}")

            if do_sync:
                with st.spinner("正在同步到中文書籍查詢系統..."):
                    try:
                        source = f"{selected_store}_{name_for_files}_{st.session_state.date_str}_{st.session_state.invoice_tail or '000'}"
                        st.success(catalog_sync.sync(final_df, name_for_files, source, store=selected_store))
                        try:
                            from procurement import catalog_lookup as catalog_lookup
                            catalog_lookup.load(force=True)       # 自家資料庫查詢也馬上用最新版
                        except Exception:
                            pass
                    except Exception as e:
                        st.error(f"同步到查詢系統失敗（其他輸出不受影響）：{e}")

            if do_order:
                order_bytes = outputs.build_order_excel_bytes(final_df)
                order_filename = f"{selected_store}_{selected_vendor}_叫貨單_{st.session_state.date_str.replace('.', '')}.xlsx"
                st.download_button(
                    "⬇️ 下載叫貨Excel：" + order_filename,
                    data=order_bytes,
                    file_name=order_filename,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="dl_order",
                )
                st.success("叫貨Excel已產生（只含ISBN／書名／定價／數量），點上方按鈕下載。")

            if do_export:
                export_bytes = outputs.build_export_excel_bytes(final_df)
                export_filename = f"{selected_store}_{name_for_files}_進貨資料_{st.session_state.date_str.replace('.', '')}_{st.session_state.invoice_tail or '000'}.xlsx"
                st.download_button(
                    "⬇️ 下載建檔Excel：" + export_filename,
                    data=export_bytes,
                    file_name=export_filename,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="dl_export",
                )
                st.success("建檔Excel已產生，點上方按鈕下載。")

    if st.button("清除資料，重新開始"):
        st.session_state.standard_df = None
        st.rerun()
