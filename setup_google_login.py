# -*- coding: utf-8 -*-
"""
UnKyouTsuu 的 Google 登入工具（只需要在自己電腦上執行一次）
==========================================================
產生「UnKyouTsuu 專用」的 Google 登入權杖，並直接印出可以貼進 Streamlit Secrets 的內容。

這個 app 用自己的 OAuth 用戶端，跟舊的進貨自動化、查詢系統、分類 app 的 token 互不影響。
權限只要求 Google 試算表（進貨、查詢系統、分類 app 用到的都只有試算表）。

前置作業：
  1. 在 Google Cloud Console 建立 OAuth 用戶端（類型選「桌面應用程式」），名稱例如 UnKyouTsuu，
     下載 JSON 設定檔，改名成 oauth_client.json，跟這支程式放在同一個資料夾。
  2. 安裝套件（裝過就不用）：pip install gspread

執行方式：
    python setup_google_login.py

會跳出瀏覽器，用平常操作這些試算表的 Google 帳號登入、同意授權即可。
完成後畫面會印出一段 [google_oauth_token]，整段複製貼到 Streamlit 的 Secrets 最下面。
⚠️ 這段內容等同於帳號權限，不要貼到聊天、信件或任何公開的地方。
"""

import json
import os
import sys

import gspread

OAUTH_CLIENT_FILE = "oauth_client.json"
TOKEN_FILE = "token.json"
SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]


def toml_block(info: dict) -> str:
    lines = ["[google_oauth_token]"]
    for key in ("token", "refresh_token", "token_uri", "client_id", "client_secret", "expiry"):
        if info.get(key):
            lines.append(f"{key} = {json.dumps(str(info[key]), ensure_ascii=False)}")
    lines.append(f"scopes = {json.dumps(info.get('scopes') or SCOPES)}")
    return "\n".join(lines)


def main():
    if not os.path.exists(OAUTH_CLIENT_FILE):
        print(f"找不到 {OAUTH_CLIENT_FILE}，請先依照本檔案開頭的說明下載並放好這個檔案。")
        sys.exit(1)
    if os.path.exists(TOKEN_FILE):
        os.remove(TOKEN_FILE)          # 一定重新登入，產生這個 app 專用的新 token

    print("即將跳出瀏覽器，請用操作試算表的 Google 帳號登入並同意授權...")
    gspread.oauth(scopes=SCOPES, credentials_filename=OAUTH_CLIENT_FILE,
                  authorized_user_filename=TOKEN_FILE)

    with open(TOKEN_FILE, encoding="utf-8") as f:
        info = json.load(f)
    if not info.get("refresh_token"):
        print("⚠️ 這次登入沒有拿到 refresh_token，部署後會很快失效。"
              "請到 https://myaccount.google.com/permissions 移除這個應用程式的授權，再執行一次。")
        sys.exit(1)

    print("\n✅ 登入成功！把下面兩條線之間的內容整段貼到 Streamlit Secrets 的最下面：\n")
    print("-" * 60)
    print(toml_block(info))
    print("-" * 60)
    print(f"\n（同樣的內容也存在 {TOKEN_FILE}，請自己保管好，不要上傳到 GitHub。）")


if __name__ == "__main__":
    main()
