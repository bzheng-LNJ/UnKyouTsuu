# -*- coding: utf-8 -*-
"""
退書登表
========
把經銷商開的「返品伝票」（退貨單 PDF，或 DAT 檔）整理好，登入共用的
「退貨試算表」（config.RETURN_SPREADSHEET_ID，所有中文出版社與經銷商共用同一份）
裡「該出版社／經銷商」自己的分頁（分頁名稱＝出版社或經銷商名稱，不存在會自動建立；
每一批資料第一列會標示日期、店家、伝票番號）。

PDF 的版面（以實際檔案為準）：
  - 左右兩半是同一張單據（左：返品伝票，右：返品伝票(控)），只讀左半邊。
  - 表頭：No／商品名／数量／本体価格／備考；每一筆商品佔 3 行：
        商品名
        No   数量   本体価格
        ISBN
  - 最下面一行「合計」：数量合計、金額合計。

登入的欄位（順序比照對帳單：編號、條碼、書名 …）：
    編號｜商品條碼｜書名｜冊數｜本体價格｜小計金額｜總金額｜核對
  每一筆的「小計金額」由程式計算（冊數 × 本体價格）；最後一列「合計」會放
  冊數合計、小計金額加總，以及單據上「合計」的總金額，並在「核對」欄標示
  兩者是否一致。
"""

import io
import re
from datetime import datetime

import pandas as pd

RETURN_HEADER = ["編號", "商品條碼", "書名", "冊數", "本体價格", "小計金額", "總金額", "核對"]
ITEM_COLUMNS = ["商品條碼", "書名", "冊數", "本体價格"]
SLIP_LABEL = "伝票番號："


# ---------------------------------------------------------------------------
# 小工具
# ---------------------------------------------------------------------------

def _to_number(text):
    """'1,234' / '¥360' / '+0002' → 數字；看不懂回傳 None"""
    if text is None:
        return None
    t = str(text).replace(",", "").replace("¥", "").replace("￥", "").replace("+", "").strip()
    if not re.fullmatch(r"-?\d+(\.\d+)?", t):
        return None
    f = float(t)
    return int(f) if f.is_integer() else f


def _is_isbn_like(text) -> bool:
    return bool(re.fullmatch(r"\d{10,13}|\d{9}[\dXx]", str(text).strip()))


def normalize_date(text):
    """'2026/10/09'、'2026-10-9'、'2026.10.09' → '2026.10.09'；看不懂回傳 None"""
    m = re.search(r"(\d{4})[./\-年](\d{1,2})[./\-月](\d{1,2})", str(text or ""))
    if not m:
        return None
    y, mo, d = (int(x) for x in m.groups())
    if not (1 <= mo <= 12 and 1 <= d <= 31):
        return None
    return f"{y:04d}.{mo:02d}.{d:02d}"


def sheet_title_for(name: str) -> str:
    """出版社／經銷商名稱 → 分頁名稱（去掉 Google 試算表不允許的字元，最長 100 字）"""
    t = re.sub(r"[\[\]\*\?:/\\]", "-", str(name or "")).strip()
    return t[:100]


def _group_lines(words, tol=2.5):
    """把同一水平位置（top 相近）的字詞併成一行，回傳 [(top, [words依x排序])]"""
    lines = []
    for w in sorted(words, key=lambda w: (w["top"], w["x0"])):
        if lines and abs(lines[-1][0] - w["top"]) <= tol:
            lines[-1][1].append(w)
        else:
            lines.append([w["top"], [w]])
    return [(top, sorted(ws, key=lambda w: w["x0"])) for top, ws in lines]


# ---------------------------------------------------------------------------
# PDF 解析（核心邏輯只吃「字詞＋座標」，方便測試）
# ---------------------------------------------------------------------------

def parse_pages(pages) -> dict:
    """
    pages：list of (page_width, words)，words 是 pdfplumber 風格的 dict（text, x0, top）。
    回傳 dict：items(list of dict)、date、slip_no、vendor、totals(list of (數量, 金額))、warnings
    """
    items, totals, warnings = [], [], []
    date = slip_no = vendor = None

    for page_no, (width, words) in enumerate(pages, start=1):
        left = [w for w in words if w["x0"] < width / 2]  # 右半邊是同一張單據的存根，不讀
        lines = _group_lines(left)

        # ---- 單據資訊（每頁都有，取第一次看到的）----
        for _, ws in lines:
            texts = [w["text"] for w in ws]
            joined = "".join(texts)
            if date is None and "伝票日付" in joined:
                date = normalize_date(" ".join(texts))
            if slip_no is None and "伝票番号" in joined:
                rest = [t for t in texts if "伝票番号" not in t]
                if rest:
                    slip_no = rest[0].strip()
            if vendor is None and "返品先" in joined:
                rest = [t for t in texts if "返品先" not in t and t != "御中" and "御中" not in t]
                if rest:
                    vendor = " ".join(rest).strip()

        # ---- 表頭欄位位置 ----
        header = None
        for top, ws in lines:
            hx = {w["text"]: w["x0"] for w in ws}
            if "商品名" in hx and "数量" in hx and "本体価格" in hx:
                header = (top, hx)
                break
        if header is None:
            continue  # 這一頁沒有明細表（例如附註頁）
        h_top, hx = header
        qty_lo = hx["数量"] - 12
        price_lo = hx["本体価格"] - 4
        price_hi = hx.get("備考", hx["本体価格"] + 80) - 4

        def col(w):
            x = w["x0"]
            if x >= price_hi:
                return "note"
            if x >= price_lo:
                return "price"
            if x >= qty_lo:
                return "qty"
            return "left"

        pending_title = []
        for top, ws in lines:
            if top <= h_top + 1:
                continue
            texts = " ".join(w["text"] for w in ws)
            if "TCPDF" in texts or "Powered by" in texts:
                continue

            # 合計列
            if any(w["text"] == "合計" for w in ws):
                qty = next((_to_number(w["text"]) for w in ws if col(w) == "qty"), None)
                amt = next((_to_number(w["text"]) for w in ws if col(w) == "price"), None)
                totals.append((qty, amt))
                pending_title = []
                continue

            qty_w = [w for w in ws if col(w) == "qty" and _to_number(w["text"]) is not None]
            price_w = [w for w in ws if col(w) == "price" and _to_number(w["text"]) is not None]
            left_w = [w for w in ws if col(w) == "left"]

            if qty_w and price_w and left_w and _to_number(left_w[0]["text"]) is not None:
                # 數字列：No 数量 本体価格（同一行若還有書名字詞，也算進書名）
                title_parts = pending_title + [w["text"] for w in left_w[1:]]
                items.append({
                    "No": _to_number(left_w[0]["text"]),
                    "書名": " ".join(title_parts).strip(),
                    "冊數": _to_number(qty_w[0]["text"]),
                    "本体價格": _to_number(price_w[0]["text"]),
                    "商品條碼": "",
                })
                pending_title = []
            elif len(ws) == 1 and _is_isbn_like(ws[0]["text"]) and items and not items[-1]["商品條碼"]:
                items[-1]["商品條碼"] = ws[0]["text"].strip()
            elif left_w and not qty_w and not price_w:
                pending_title.append(" ".join(w["text"] for w in left_w))
            else:
                warnings.append(f"第 {page_no} 頁有一行看不懂，已略過：{texts}")

    return {"items": items, "date": date, "slip_no": slip_no, "vendor": vendor,
            "totals": totals, "warnings": warnings}


def parse_pdf(uploaded_file) -> dict:
    """讀取上傳的退貨單 PDF，回傳 {df, date, slip_no, vendor, source_total, source_qty, note, warnings}"""
    try:
        import pdfplumber
    except ImportError as e:
        raise RuntimeError("缺少 pdfplumber 套件，請確認 requirements.txt 已加入 pdfplumber 並重新部署。") from e

    pages = []
    with pdfplumber.open(io.BytesIO(uploaded_file.getvalue())) as pdf:
        for p in pdf.pages:
            pages.append((float(p.width), p.extract_words()))
    return _finish_parse(parse_pages(pages), getattr(uploaded_file, "name", ""))


def _finish_parse(parsed: dict, filename: str) -> dict:
    items = parsed["items"]
    df = pd.DataFrame(
        [{"商品條碼": it["商品條碼"], "書名": it["書名"], "冊數": it["冊數"], "本体價格": it["本体價格"]}
         for it in items],
        columns=ITEM_COLUMNS,
    )
    warnings = list(parsed["warnings"])

    # 「合計」：多頁時可能每頁都有，挑跟明細吻合的那一組
    source_qty = source_total = None
    totals = [t for t in parsed["totals"] if t[1] is not None]
    if totals:
        sum_qty = float(df["冊數"].fillna(0).sum())
        cands = [totals[-1], (sum(t[0] or 0 for t in totals), sum(t[1] for t in totals))]
        pick = next((c for c in cands if c[0] == sum_qty), totals[-1])
        source_qty, source_total = pick
    else:
        warnings.append("找不到「合計」列，總金額請在下方手動輸入。")

    if df.empty:
        warnings.append("沒有讀到任何商品明細，請確認這是返品伝票 PDF。")

    return {
        "df": df, "date": parsed["date"], "slip_no": parsed["slip_no"], "vendor": parsed["vendor"],
        "source_total": source_total, "source_qty": source_qty,
        "note": "", "warnings": warnings,
    }


def parse_dat(uploaded_file) -> dict:
    """DAT 檔：第1欄模式代碼不讀，第2欄 ISBN/EAN，第4欄價格，第5欄數量（沿用 data_io 的讀法）"""
    from procurement import data_io as data_io
    r = data_io.parse_dat_upload(uploaded_file)
    src = r["df"]
    df = pd.DataFrame({
        "商品條碼": src["商品條碼"], "書名": "", "冊數": src["數量"], "本体價格": src["定價"],
    })[ITEM_COLUMNS]
    return {
        "df": df, "date": normalize_date(r.get("guessed_date")), "slip_no": None, "vendor": None,
        "source_total": None, "source_qty": None,
        "note": "DAT 檔沒有書名與總金額：書名可按「自動查詢書名」補上，總金額請依單據手動輸入（不輸入的話，會用程式算出的小計加總）。",
        "warnings": [],
    }


def fill_titles(df: pd.DataFrame, progress_callback=None):
    """沿用進貨系統的書名查詢（先自家書目資料庫，再 NBINet／博客來／Google Books）"""
    from procurement import data_io as data_io
    tmp = pd.DataFrame({
        "商品條碼": df["商品條碼"], "商品名": df["書名"], "出版社": "", "數量": df["冊數"],
        "定價": df["本体價格"], "折扣": None, "售價": None, "小計": None,
    })
    out, filled, not_found = data_io.fill_missing_titles(tmp, progress_callback)
    res = df.copy()
    res["書名"] = out["商品名"].fillna("").values
    return res, filled, not_found


# ---------------------------------------------------------------------------
# 計算
# ---------------------------------------------------------------------------

def compute_subtotals(df: pd.DataFrame, price_is_line_total: bool = False) -> pd.Series:
    """小計金額：預設 冊數 × 本体價格；若本体價格本身就是該筆的總額，則直接等於本体價格"""
    qty = pd.to_numeric(df["冊數"], errors="coerce").fillna(0)
    price = pd.to_numeric(df["本体價格"], errors="coerce").fillna(0)
    return price if price_is_line_total else qty * price


def detect_price_mode(df: pd.DataFrame, source_total):
    """
    用單據上的「合計」金額判斷 本体価格 是單價還是該筆總額。
    回傳 (price_is_line_total, 說明文字)。
    """
    qty = pd.to_numeric(df["冊數"], errors="coerce").fillna(0)
    price = pd.to_numeric(df["本体價格"], errors="coerce").fillna(0)
    unit_sum, line_sum = float((qty * price).sum()), float(price.sum())
    if source_total is None:
        return False, "沒有單據合計可供判斷，預設「本体價格＝單價」。"
    if abs(unit_sum - source_total) < 0.5:
        return False, "冊數 × 本体價格 加總與單據合計一致（本体價格＝單價）。"
    if abs(line_sum - source_total) < 0.5:
        return True, "本体價格加總與單據合計一致，判斷「本体價格＝該筆總額」。"
    return False, "兩種算法都和單據合計對不上，預設「本体價格＝單價」，請檢查明細。"


# ---------------------------------------------------------------------------
# 寫入試算表
# ---------------------------------------------------------------------------

def _num(v):
    if v is None or (isinstance(v, float) and pd.isna(v)) or v == "":
        return ""
    return int(v) if float(v).is_integer() else float(v)


def build_block(df, date_str, slip_no, source_total, price_is_line_total=False, store=None):
    """組出要寫入的列：日期列、表頭、各筆商品、合計列。回傳 (block, 小計加總, 核對文字)"""
    from procurement.outputs import round_half_up
    subs = compute_subtotals(df, price_is_line_total)
    sub_sum = float(subs.sum())

    first = [date_str, store or ""] + ([f"{SLIP_LABEL}{slip_no}"] if slip_no else [])
    block = [first, RETURN_HEADER]
    for i, (row, sub) in enumerate(zip(df.itertuples(index=False), subs), start=1):
        block.append([i, row.商品條碼 or "", row.書名 or "", _num(row.冊數), _num(row.本体價格), _num(sub), "", ""])

    qty_sum = pd.to_numeric(df["冊數"], errors="coerce").fillna(0).sum()
    total = source_total if source_total is not None else None
    if total is None:
        check = "（無單據合計可核對）"
    elif round_half_up(sub_sum) == round_half_up(total):
        check = "一致"
    else:
        check = f"不一致（差 {round_half_up(sub_sum) - round_half_up(total):,}）"
    block.append(["", "", "合計", _num(qty_sum), "", _num(sub_sum),
                  _num(total) if total is not None else _num(sub_sum), check])
    return block, sub_sum, check


def find_existing_slip(ws_values, slip_no) -> bool:
    """這張單據（伝票番號）是不是已經登入過（避免同一張重複寫兩次）"""
    if not slip_no:
        return False
    key = f"{SLIP_LABEL}{slip_no}"
    return any(cell.strip() == key for row in ws_values for cell in row)


def list_return_tabs(gc, spreadsheet_id) -> list:
    """退貨試算表裡目前有哪些分頁（＝已登入過的出版社／經銷商）"""
    return [ws.title for ws in gc.open_by_key(spreadsheet_id).worksheets()]


def write_return_sheet(gc, spreadsheet_id, sheet_name, df, date_str, slip_no, source_total,
                       price_is_line_total=False, allow_duplicate=False, store=None) -> str:
    """
    附加寫入退貨試算表裡「該出版社／經銷商」的分頁（不存在會自動建立），回傳結果訊息。
    已登入過同一張單據且未允許重複時，丟出 ValueError。
    每一批資料第一列是「日期｜店家｜伝票番號」，所以同一個分頁裡可以看出是哪天、哪間店退的。
    """
    from procurement.outputs import _clean_block
    title = sheet_title_for(sheet_name)
    if not title:
        raise ValueError("請先選擇或輸入出版社／經銷商名稱。")
    sh = gc.open_by_key(spreadsheet_id)
    try:
        ws = sh.worksheet(title)
    except Exception:
        ws = sh.add_worksheet(title=title, rows=1000, cols=len(RETURN_HEADER) + 1)

    existing = ws.get_all_values()
    if find_existing_slip(existing, slip_no) and not allow_duplicate:
        raise ValueError(f"「{title}」已經有伝票番號 {slip_no} 的資料了，為避免重複登入，這次沒有寫入。")

    has_content = any(any(c.strip() for c in row) for row in existing)
    start_row = len(existing) + 2 if has_content else 1
    block, sub_sum, check = build_block(df, date_str, slip_no, source_total, price_is_line_total, store)
    end_row = start_row + len(block) - 1
    ws.update(f"A{start_row}:H{end_row}", _clean_block(block), value_input_option="USER_ENTERED")

    msg = f"已寫入 {len(df)} 筆到「{title}」分頁（第 {start_row} 列開始），小計金額加總 {sub_sum:,.0f}。"
    msg += f" 與單據合計核對：{check}。" if source_total is not None else ""
    return msg


# ---------------------------------------------------------------------------
# Streamlit 畫面
# ---------------------------------------------------------------------------

def render_return_entry():
    import streamlit as st
    from procurement import config as config
    from procurement.config import STORES, VENDORS
    from procurement import gsheets as gsheets

    st.subheader("↩️ 退書登表")
    st.caption("上傳退貨單（PDF 或 DAT），登入共用的「退貨試算表」裡該出版社／經銷商自己的分頁。")

    spreadsheet_id = getattr(config, "RETURN_SPREADSHEET_ID", "")
    if not spreadsheet_id or str(spreadsheet_id).startswith("請填入"):
        st.warning("還沒有在 config.py 設定 RETURN_SPREADSHEET_ID（退貨試算表的ID），目前只能預覽、不能寫入。")
        spreadsheet_id = None

    # 目前退貨試算表裡已有的分頁（＝登入過的出版社／經銷商）
    if spreadsheet_id and "ret_tabs" not in st.session_state:
        try:
            st.session_state.ret_tabs = list_return_tabs(gsheets.get_gspread_client(), spreadsheet_id)
        except Exception as e:
            st.session_state.ret_tabs = []
            st.warning(f"讀不到退貨試算表的分頁清單（{type(e).__name__}），仍可手動輸入名稱。")
    known = list(dict.fromkeys(
        [t for t in st.session_state.get("ret_tabs", [])] + [v for v in VENDORS if v != "各家出版社"]
    ))

    c1, c2 = st.columns([1, 2])
    store = c1.selectbox("店家", STORES, key="ret_store")
    NEW = "＋ 新增出版社／經銷商…"
    pick = c2.selectbox("退給哪一家（出版社或經銷商）", known + [NEW], key="ret_target")
    if pick == NEW:
        dest = c2.text_input("輸入出版社／經銷商名稱（會建立同名分頁）", key="ret_new_name").strip()
    else:
        dest = pick
    if spreadsheet_id and c2.button("🔄 重新讀取分頁清單", key="ret_refresh_tabs"):
        st.session_state.pop("ret_tabs", None)
        st.rerun()

    up = st.file_uploader("上傳退貨單（PDF 為主，也可以用 DAT）", type=["pdf", "PDF", "dat", "DAT"], key="ret_upload")
    if up is None:
        return

    identity = f"{up.name}_{up.size}"
    if st.session_state.get("ret_identity") != identity:
        try:
            parsed = parse_dat(up) if up.name.lower().endswith(".dat") else parse_pdf(up)
        except Exception as e:
            st.error(f"讀取失敗：{type(e).__name__}: {e}")
            return
        st.session_state.ret_identity = identity
        st.session_state.ret_df = parsed["df"]
        st.session_state.ret_meta = parsed
        st.session_state.ret_date = parsed["date"] or datetime.today().strftime("%Y.%m.%d")
        st.session_state.ret_slip = parsed["slip_no"] or ""
        st.session_state.ret_total = parsed["source_total"]
        st.session_state.pop("ret_editor", None)
    meta = st.session_state.ret_meta

    st.success(f"讀到 {len(st.session_state.ret_df)} 筆商品" + (f"，退貨對象：{meta['vendor']}" if meta.get("vendor") else "") + "。")
    if meta.get("note"):
        st.info(meta["note"])
    for w in meta.get("warnings", []):
        st.warning(w)

    d1, d2 = st.columns(2)
    date_in = d1.text_input("單據日期（決定寫進幾月的退貨單，格式 2026.10.09）", key="ret_date")
    slip_in = d2.text_input("伝票番號（選填，用來避免同一張重複登入）", key="ret_slip")
    date_str = normalize_date(date_in)
    if date_str is None:
        st.error("日期格式看不懂，請輸入像 2026.10.09 的格式。")
        return
    if meta.get("vendor"):
        st.caption(f"單據上的退貨對象：{meta['vendor']}（請確認上面選的是同一家）")
    st.caption(f"會寫入：退貨試算表的「{sheet_title_for(dest) or '（尚未選擇）'}」分頁，店家：{store}。")

    st.markdown("**明細（可直接修改；編號會自動從 1 開始，小計金額由程式計算）**")
    edited = st.data_editor(
        st.session_state.ret_df, num_rows="dynamic", width="stretch", key="ret_editor",
        column_config={
            "商品條碼": st.column_config.TextColumn(),
            "冊數": st.column_config.NumberColumn(step=1),
            "本体價格": st.column_config.NumberColumn(),
        },
    )
    edited = edited.dropna(how="all").copy()
    edited["商品條碼"] = edited["商品條碼"].fillna("").astype(str).str.strip()
    edited["書名"] = edited["書名"].fillna("").astype(str)

    missing = int((edited["書名"].str.strip() == "").sum())
    if missing:
        st.warning(f"有 {missing} 筆沒有書名。")
        if st.button("🔍 自動查詢書名"):
            bar = st.progress(0, text="查詢中...")
            filled_df, filled, not_found = fill_titles(
                edited, lambda i, n, isbn: bar.progress(i / n, text=f"正在查詢 {i}/{n}（{isbn}）"))
            bar.empty()
            st.session_state.ret_df = filled_df.reset_index(drop=True)
            st.session_state.pop("ret_editor", None)
            st.success(f"成功補上 {filled} 筆書名。" + (f" 查不到：{'、'.join(not_found)}" if not_found else ""))
            st.rerun()

    default_total = st.session_state.get("ret_total")
    total_in = st.number_input(
        "單據上的總金額（來源：「合計」；DAT 沒有的話可手動輸入，0 表示不填）",
        min_value=0.0, value=float(default_total or 0), step=1.0, key=f"ret_total_input_{identity}",
    )
    source_total = total_in if total_in > 0 else None

    auto_line, mode_note = detect_price_mode(edited, source_total)
    mode = st.radio(
        "本体價格代表", ["單價（小計＝冊數×本体價格）", "該筆總額（小計＝本体價格）"],
        index=1 if auto_line else 0, horizontal=True, key=f"ret_mode_{identity}_{int(auto_line)}",
    )
    st.caption(mode_note)
    line_total_mode = mode.startswith("該筆")

    block, sub_sum, check = build_block(edited, date_str, slip_in.strip() or None, source_total, line_total_mode, store)
    m1, m2, m3 = st.columns(3)
    m1.metric("冊數合計", f"{pd.to_numeric(edited['冊數'], errors='coerce').fillna(0).sum():,.0f}")
    m2.metric("小計金額加總（程式計算）", f"{sub_sum:,.0f}")
    m3.metric("單據合計", f"{source_total:,.0f}" if source_total is not None else "—", delta=check if source_total is not None else None, delta_color="off")

    with st.expander("預覽將寫入的內容", expanded=True):
        st.dataframe(pd.DataFrame(block[2:], columns=RETURN_HEADER), width="stretch", hide_index=True)

    dup_ok = st.checkbox("這張單據之前登入過，仍要重複寫入", value=False, key="ret_dup")
    if st.button("📝 寫入退貨單分頁", type="primary", disabled=spreadsheet_id is None or edited.empty or not sheet_title_for(dest)):
        try:
            gc = gsheets.get_gspread_client()
            msg = write_return_sheet(gc, spreadsheet_id, dest, edited, date_str, slip_in.strip() or None,
                                     source_total, line_total_mode, allow_duplicate=dup_ok, store=store)
            st.success(msg)
            st.session_state.pop("ret_tabs", None)  # 下次重新讀分頁清單（可能剛建立了新分頁）
        except ValueError as e:
            st.warning(str(e))
        except Exception as e:
            st.error(f"寫入失敗：{type(e).__name__}: {e}")
