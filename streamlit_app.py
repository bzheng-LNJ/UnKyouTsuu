"""
淳久堂中文書工具（第四個 app）— 進貨自動化＋不太共通商品查詢系統

兩個原本的 app 原樣放在同一個網站，用左邊選單切換：
    procurement/  ← 原「中文書進貨自動化」（bzheng-LNJ/-U-web-app）
    catalog/      ← 原「不太共通商品查詢系統」（bzheng-LNJ/tremanga）
資料檔（books.db、synonyms.csv…）放在 repo 最上層。

・repo 和網站是公開的：整個網站要先用 [editors] 密碼登入；程式碼裡不放任何試算表 ID，
  全部放在 Secrets 的 [procurement_sheets]（見 procurement/config.py 最下面）。
・測試環境（Secrets 沒寫 env = "production" 時）：如果 Secrets 指到正式的 repo 或
  正式的試算表，網站會直接停下來，不會寫入。
"""
import hashlib
import hmac
import re

import streamlit as st

st.set_page_config(page_title="淳久堂中文書工具", page_icon="📚", layout="wide")

# 正式環境的資料位置：測試環境絕對不能寫到這些地方
PRODUCTION_REPOS = {"bzheng-lnj/tremanga"}
PRODUCTION_SHEET_HASHES = {   # 只存雜湊值，公開的程式碼裡看不到真正的 ID
    "7977e39e364eefefe6e03a3ab1a6db947dea7914a2ad0a21b8e89f220e2c1214",   # 仮中マ 書籍
    "5a1f7deab1c364094e907c229bd874ebfcba2dbc10241cccb9067ed7e3c67fc8",   # 仮中マ 非書籍
    "4e28712c4418886abffe5c8c84ed34347821a6b5d3e4a43dc6900965a1f351d8",   # 退貨試算表
    "61b293d970928b97d9e43d251ccf5720ad8d4556cf60c57a94ce709d5e3a4b33",   # 南港店-聯合 對帳單
    "e6808f3f2afb56dd99265c003bf6aa057e82a80e8ca6043cd7e2be1ac7c46986",   # 南港店-楨德
    "e93c1fb353adbfa2209a0476c1a95693ad70e82a1c25d75be24b025633f08141",   # 南港店-大和
    "98e61b7aae25af4a929c30969e699aa792de1f07cb54d0b40ea7ad50670af559",   # 南港店-鴻緯
}


def _secret_text() -> str:
    """把 Secrets 全部攤平成一串文字（只用來檢查有沒有正式的 ID，不會顯示）。"""
    def walk(v):
        if hasattr(v, "keys"):
            return " ".join(walk(v[k]) for k in v.keys())
        if isinstance(v, (list, tuple)):
            return " ".join(walk(x) for x in v)
        return str(v)
    try:
        return walk(st.secrets)
    except Exception:
        return ""


def _environment():
    try:
        env = str(st.secrets.get("env", "test")).strip().lower()
    except Exception:
        env = "test"
    if env == "production":
        return env, []
    problems = []
    text = _secret_text()
    for name in ("github", "catalog_db"):
        try:
            repo = str(st.secrets[name]["repo"]).strip().lower()
        except Exception:
            continue
        if repo in PRODUCTION_REPOS:
            problems.append(f"Secrets [{name}] 的 repo 是正式的 {repo}")
    tokens = set(re.findall(r"[A-Za-z0-9_-]{30,}", text))
    hits = [t for t in tokens if hashlib.sha256(t.encode()).hexdigest() in PRODUCTION_SHEET_HASHES]
    if hits:
        problems.append(f"Secrets 裡有 {len(hits)} 個正式試算表的 ID（例如 マスタ登録表、對帳單、退貨試算表）")
    return env, problems


ENV, PROBLEMS = _environment()
if ENV != "production":
    st.sidebar.warning("🧪 測試環境：只會寫入複本")
if PROBLEMS:
    st.error("⛔ 這是測試環境，但設定指到了正式資料，為了安全網站已停止，不會寫入任何東西：\n\n"
             + "\n".join(f"- {p}" for p in PROBLEMS)
             + "\n\n請把 Secrets 改成複本；確定要上線時，在 Secrets 加上 env = \"production\"。")
    st.stop()

# ---- 整個網站都要登入（repo 和網站是公開的）：用 Secrets 的 [editors] 密碼 ----
# 登入後 session_state.editor ＝登錄者名稱，查詢系統的維護頁沿用同一個登入。
if not st.session_state.get("editor"):
    st.title("📚 淳久堂中文書工具")
    try:
        editors = dict(st.secrets["editors"])
    except Exception:
        st.error("尚未設定登錄密碼（Secrets 的 [editors]），請聯絡管理者。")
        st.stop()
    pw = st.text_input("請輸入登錄密碼", type="password", key="gate_pw")
    if pw:
        name = next((n for n, p in editors.items() if hmac.compare_digest(str(p), pw)), None)
        if name:
            st.session_state.editor = name
            st.session_state.pop("gate_pw", None)
            st.rerun()
        st.error("密碼不正確。")
    st.stop()

st.sidebar.caption(f"登錄者：{st.session_state.editor}")
pg = st.navigation([
    st.Page("procurement/app.py", title="中文書進貨自動化", icon="📥", url_path="procurement", default=True),
    st.Page("catalog/app.py", title="不太共通商品查詢系統", icon="📚", url_path="catalog"),
])
pg.run()
