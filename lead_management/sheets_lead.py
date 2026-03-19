import os
from datetime import datetime
from google.oauth2.service_account import Credentials
from googleapiclient.discovery import build

SPREADSHEET_ID = os.getenv("GOOGLE_SHEETS_SPREADSHEET_ID")
SHEET_NAME = "リード管理"
SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]

def get_service():
    creds = Credentials.from_service_account_file(
        os.getenv("GOOGLE_SERVICE_ACCOUNT_JSON"),
        scopes=SCOPES
    )
    return build("sheets", "v4", credentials=creds)

def append_lead(lead: dict):
    service = get_service()

    url = lead.get("url", "")
    source = lead.get("source", "不明")

    row = [
        datetime.now().strftime("%Y-%m-%d %H:%M"),
        lead.get("company", ""),
        lead.get("name", ""),
        lead.get("phone", ""),
        lead.get("email", ""),
        lead.get("message", ""),
        url,
        source,
        "新規",  # ステータス初期値
    ]

    service.spreadsheets().values().append(
        spreadsheetId=SPREADSHEET_ID,
        range=f"{SHEET_NAME}!A:I",
        valueInputOption="USER_ENTERED",
        body={"values": [row]}
    ).execute()

    print(f"Sheets記録完了: {lead.get('company')}")
