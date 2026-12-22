# UnKyouTsuu — 淳久堂中文書工具（第四個 app）

把兩個原本的 app **原樣**放在同一個網站，左邊選單切換：

| 頁面 | 來源 | 資料夾 |
|---|---|---|
| 📥 中文書進貨自動化（進貨作業、新書訂購、退書登表） | bzheng-LNJ/-U-web-app | `procurement/` |
| 📚 不太共通商品查詢系統（查詢、資料維護、同義詞表、商品整理、賣上分析） | bzheng-LNJ/tremanga | `catalog/` |

資料檔（`books.db`、`books_mingyao.db`、`stationery.db`、`jumpshop.db`、`synonyms.csv`、`category_rules.csv`、`curation_rules.csv`）放在 repo 最上層，是 2026-12-22 從 tremanga 複製過來的**測試用複本**。

主程式：`streamlit_app.py`

## 跟原本的 app 不一樣的地方（只有這些）

1. 程式搬進 `procurement/`、`catalog/` 兩個資料夾，`import` 寫法改成 `from procurement import …`、`from catalog import …`（兩邊都有 `config.py`，不分開會互相蓋掉）。
2. 頁面設定（`st.set_page_config`）統一在 `streamlit_app.py`。
3. 進貨自動化 Step 2 表格的 key 從 `editor` 改成 `proc_editor`：原本會跟查詢系統記錄「登錄者」的 `editor` 撞名，可能讓維護頁誤判成已登入。
4. 查詢系統的 `BASE_DIR` 改成 repo 最上層（資料檔的位置）。
5. **整個網站要先登入**：repo 和網站是公開的（Streamlit 免費方案只能有一個私人 app，已經給原本的進貨自動化用了），所以進網站要先輸入 `[editors]` 的密碼；查詢系統的維護頁沿用同一個登入。
6. **程式碼裡不放任何試算表 ID**：進貨自動化 `config.py` 原本寫死的對帳單、マスタ登録、退貨試算表 ID 都移到 Secrets 的 `[procurement_sheets]`。
7. **測試環境保護**（見下面）。

## 測試環境／正式環境

Secrets 沒有寫 `env = "production"` 時，一律是**測試環境**：

- 進貨自動化只會寫 `[procurement_sheets]` 指定的試算表（測試期間填複本的 ID）；沒指定的就不寫。
- 如果 Secrets 指到正式的 tremanga repo，或含有正式試算表的 ID，網站會直接停下來，不會寫入任何東西（程式裡只存正式 ID 的雜湊值，看不到 ID 本身）。
- 正式上線時：`[procurement_sheets]` 改填正式的 ID，並加上 `env = "production"`。
- 左邊選單會顯示「🧪 測試環境」。

## 測試用 Secrets 範本

```toml
env = "test"

# ---- Google 登入（這個 app 自己的 token，不要複製舊 app 的）----
[google_oauth_token]
token = "…"
refresh_token = "…"
token_uri = "https://oauth2.googleapis.com/token"
client_id = "…"
client_secret = "…"
scopes = ["https://www.googleapis.com/auth/spreadsheets"]

# ---- 進貨自動化：寫入的複本 ----
[procurement_sheets]
master_book  = "仮中マ 書籍表複本的 ID"
master_other = "仮中マ 非書籍表複本的 ID"
returns      = "退貨試算表複本的 ID"
[procurement_sheets.statements."南港店"]
"聯合" = "複本 ID"
"楨德" = "複本 ID"
"大和" = "複本 ID"
"鴻緯" = "複本 ID"

# ---- 進貨 → 查詢系統同步：指到「這個 repo」----
[catalog_db]
repo   = "bzheng-LNJ/UnKyouTsuu"
path   = "books.db"
branch = "main"
token  = "github_pat_…"     # 只勾這個 repo，Contents: Read and write

# ---- 查詢系統：發佈到「這個 repo」----
[github]
repo   = "bzheng-LNJ/UnKyouTsuu"
token  = "github_pat_…"     # 可以跟上面同一個
branch = "main"

[editors]
"小鄭" = "登錄密碼"

# ---- 查詢系統：附加到マスタ登録表的複本 ----
[master_sheet.book]
url = "仮中マ 書籍表複本的網址"
[master_sheet.other]
url = "仮中マ 非書籍表複本的網址"
```

信箱附件（`[mail_inbox]` 等）測試期間先不要設定，避免把正式附件清單標成「已建檔」。

## 工具

- `setup_google_login.py`：在自己電腦上產生 `token.json`（同原本的進貨自動化）。
