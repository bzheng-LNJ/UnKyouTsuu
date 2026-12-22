# -*- coding: utf-8 -*-
"""
一次性 Google 登入工具
======================
只需要在自己電腦上執行「一次」，用店裡的 Gmail 帳號登入、同意授權，
就會產生 token.json，之後 web app 就能一直用它連線 Google 試算表跟
雲端硬碟，不需要任何人再登入。

這次多要求了雲端硬碟（Drive）的權限：因為公司正式的マスタ登録檔案本質上
是 Excel(.xlsx) 檔案，不是純血的 Google 試算表格式，Sheets API 沒辦法
對它讀寫，需要改用 Drive API（詳見 master_xlsx.py）。如果你之前已經
執行過一次舊版（只有 Sheets 權限）的登入，需要重新執行一次這支程式，
產生新的 token.json 換掉舊的，才會有 Drive 權限。

前置作業：
  1. 到 Google Cloud Console 建立 OAuth 用戶端（類型選「桌面應用程式」），
     下載設定檔，改名成 oauth_client.json，放在跟這支程式同一個資料夾。
     （如果你舊版桌面程式已經有這個檔案，直接拿來用即可，不用重新申請）
  2. 確認這個 OAuth 用戶端的「發布狀態」是「正式版(In production)」，
     這樣產生的登入才會長期有效（詳見 README.md）。

執行方式：
    python setup_google_login.py

執行後會跳出瀏覽器，用店裡要操作試算表的 Gmail 帳號登入、同意授權即可。
看到「Google 尚未驗證這個應用程式」的警告畫面是正常的（因為這是你們自己
的內部工具，沒有送 Google 審核），選擇「進階」→「繼續前往(不安全)」即可。
"""

import os
import sys

import gspread

OAUTH_CLIENT_FILE = "oauth_client.json"
TOKEN_FILE = "token.json"


def main():
    if not os.path.exists(OAUTH_CLIENT_FILE):
        print(f"找不到 {OAUTH_CLIENT_FILE}，請先依照本檔案開頭的說明申請並放好這個檔案。")
        sys.exit(1)

    print("即將跳出瀏覽器，請用店裡要操作試算表的 Gmail 帳號登入並同意授權...")
    gspread.oauth(
        scopes=[
            "https://www.googleapis.com/auth/spreadsheets",
            "https://www.googleapis.com/auth/drive",
        ],
        credentials_filename=OAUTH_CLIENT_FILE,
        authorized_user_filename=TOKEN_FILE,
    )
    print(f"\n✅ 登入成功！已產生 {TOKEN_FILE}。")
    print("本機測試：這個檔案留在原地即可，app.py 會自動讀取。")
    print("部署到雲端：請打開這個檔案，把裡面的內容依 README.md 的格式貼進 Streamlit 的 Secrets 設定。")


if __name__ == "__main__":
    main()
