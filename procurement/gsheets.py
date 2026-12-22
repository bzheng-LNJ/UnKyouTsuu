# -*- coding: utf-8 -*-
"""
Google 試算表／雲端硬碟連線 —— OAuth 版（沿用舊版已經成功的登入方式）
================================================================
因為服務帳戶（Service Account）在你們的 Google 帳號環境下無法申請，
改成沿用舊版桌面程式的 OAuth 登入方式，但只需要「登入一次」：

  1. 在自己電腦上執行一次 setup_google_login.py（跟舊版桌面程式做的事一樣：
     跳出瀏覽器，用店裡的 Gmail 帳號登入並同意授權），會產生一個 token.json
  2. 這個 token.json 裡面存的「refresh token」可以讓程式之後自動換發新的
     存取權限，不需要再跳瀏覽器、不需要任何人再登入
  3. 把 token.json 放到 web app 的資料夾（本機測試），或是把內容貼進
     Streamlit 的 Secrets 設定（部署到雲端時）

⚠️ 重要：如果 Google Cloud Console 裡這個 OAuth 用戶端的「發布狀態」還是
「測試中(Testing)」，refresh token 只能撐 7 天就會失效，需要重新跑一次
setup_google_login.py。要讓它長期有效，請把發布狀態改成「正式版(In production)」
（不需要通過Google審核，過程中會看到一個「未驗證的應用程式」的警告畫面，
直接選擇「繼續」即可，不影響使用）。詳細步驟見 README.md。

（曾經嘗試過加上 Drive 權限，讓マスタ登録可以直接讀寫「本質是.xlsx檔案」
的正式檔案，見 master_xlsx.py。但 Drive 完整存取屬於 Google 的「受限」
範圍，只要發布狀態是「正式版」就一定要通過 Google 的正式安全審查才能用，
「測試中」狀態雖然不用審查，但 refresh token 又會變回 7 天就過期，兩邊
都不划算，後來決定放棄這條路，改成先寫進一份Google試算表格式的暫存檔，
再人工複製貼上到正式的.xlsx檔案。master_xlsx.py 這支程式留著沒刪，
之後如果真的要走 Google 審查那條路，還是能直接拿來用。）
"""

import os
import streamlit as st
import gspread
from google.oauth2.credentials import Credentials

from procurement.config import TOKEN_FILE

SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]


@st.cache_resource(show_spinner=False)
def get_credentials():
    """
    優先嘗試從 Streamlit secrets 讀取登入資訊（部署到雲端時使用），
    找不到的話退回讀取本機的 token.json 檔案（本機測試時使用）。
    兩種情況都不需要跳瀏覽器登入。
    回傳的是原始的 google-auth Credentials 物件。目前只有 Sheets API
    在用；如果之後決定啟用 master_xlsx.py（Drive API），要記得把
    SCOPES 加回 drive 權限、發布狀態改回測試中並加入測試使用者。
    """
    if "google_oauth_token" in st.secrets:
        info = dict(st.secrets["google_oauth_token"])
        return Credentials.from_authorized_user_info(info, scopes=SCOPES)
    elif os.path.exists(TOKEN_FILE):
        return Credentials.from_authorized_user_file(TOKEN_FILE, scopes=SCOPES)
    else:
        raise FileNotFoundError(
            f"找不到 Google 登入資訊。請先執行 setup_google_login.py 產生 '{TOKEN_FILE}'，"
            "或確認 Streamlit secrets 裡有設定 'google_oauth_token'（詳見 README.md）。"
        )


@st.cache_resource(show_spinner=False)
def get_gspread_client():
    """給對帳單輸出用的 gspread 連線（Sheets API）"""
    return gspread.authorize(get_credentials())
