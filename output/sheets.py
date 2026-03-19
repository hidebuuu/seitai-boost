import os
import json
from datetime import datetime
from google.oauth2.service_account import Credentials
from googleapiclient.discovery import build

SPREADSHEET_ID = os.getenv("GOOGLE_SHEETS_SPREADSHEET_ID")
SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]

def get_service():
    creds = Credentials.from_service_account_file(
        os.getenv("GOOGLE_SERVICE_ACCOUNT_JSON"),
        scopes=SCOPES
    )
    return build("sheets", "v4", credentials=creds)

def append_result(result: dict):
    """分析結果をSheetsに1行追記"""
    service = get_service()

    scores = result.get("scores", {})
    improvements = "\n".join(result.get("improvements", []))
    risk_flags = ", ".join(result.get("risk_flags", []))

    row = [
        result.get("created_at", ""),
        result.get("title", ""),
        result.get("duration_min", ""),
        scores.get("hearing", ""),
        scores.get("evidence", ""),
        scores.get("objection", ""),
        scores.get("closing", ""),
        scores.get("total", ""),
        result.get("win_probability", ""),
        improvements,
        risk_flags,
        result.get("summary", ""),
        result.get("transcript_id", "")
    ]

    service.spreadsheets().values().append(
        spreadsheetId=SPREADSHEET_ID,
        range="Sheet1!A:M",
        valueInputOption="USER_ENTERED",
        body={"values": [row]}
    ).execute()

    print(f"Sheets書き込み完了: {result.get('title')}")
