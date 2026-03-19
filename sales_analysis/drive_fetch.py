import os
import json
from datetime import datetime, timedelta
from google.oauth2.service_account import Credentials
from googleapiclient.discovery import build

FOLDER_ID = os.getenv("GOOGLE_DRIVE_FOLDER_ID")
PROCESSED_LOG = "processed_files.json"
SCOPES = [
    "https://www.googleapis.com/auth/drive.readonly",
    "https://www.googleapis.com/auth/spreadsheets"
]

def get_drive_service():
    creds = Credentials.from_service_account_file(
        os.getenv("GOOGLE_SERVICE_ACCOUNT_JSON"),
        scopes=SCOPES
    )
    return build("drive", "v3", credentials=creds)

def load_processed():
    """処理済みファイルIDを記録したログを読む"""
    if os.path.exists(PROCESSED_LOG):
        with open(PROCESSED_LOG, "r") as f:
            return set(json.load(f))
    return set()

def save_processed(processed: set):
    with open(PROCESSED_LOG, "w") as f:
        json.dump(list(processed), f)

def get_new_transcripts():
    """未処理のtxtファイルを取得"""
    service = get_drive_service()
    processed = load_processed()

    # 過去48時間以内のtxtファイルを取得
    since = (datetime.utcnow() - timedelta(hours=48)).isoformat() + "Z"

    results = service.files().list(
        q=f"'{FOLDER_ID}' in parents and mimeType='text/plain' and createdTime > '{since}'",
        fields="files(id, name, createdTime)",
        orderBy="createdTime desc"
    ).execute()

    files = results.get("files", [])
    new_files = [f for f in files
                 if f["id"] not in processed
                 and "SB" in f["name"]]

    transcripts = []
    for file in new_files:
        content = service.files().get_media(fileId=file["id"]).execute()
        text = content.decode("utf-8")

        transcripts.append({
            "id": file["id"],
            "title": file["name"].replace(".txt", ""),
            "text": text,
            "created_at": file["createdTime"],
            "duration": estimate_duration(text)
        })

    return transcripts, processed

def estimate_duration(text: str) -> int:
    """文字数から大まかな商談時間を推定（秒）"""
    # 日本語は1分あたり約300文字の発話が目安
    chars = len(text)
    return int(chars / 300 * 60)

def mark_processed(file_ids: list, processed: set):
    processed.update(file_ids)
    save_processed(processed)
