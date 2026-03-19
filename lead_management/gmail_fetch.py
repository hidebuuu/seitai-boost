import os
import base64
import re
from google.oauth2.service_account import Credentials
from googleapiclient.discovery import build

LABEL_NAME = "seitai-boost-lead"
SCOPES = [
    "https://www.googleapis.com/auth/gmail.readonly",
    "https://www.googleapis.com/auth/gmail.modify"
]

def get_gmail_service():
    creds = Credentials.from_service_account_file(
        os.getenv("GOOGLE_SERVICE_ACCOUNT_JSON"),
        scopes=SCOPES
    )
    # GmailはDelegated Authorityが必要
    delegated = creds.with_subject(os.getenv("GMAIL_ADDRESS"))
    return build("gmail", "v1", credentials=delegated)

def get_unread_leads():
    service = get_gmail_service()

    results = service.users().messages().list(
        userId="me",
        labelIds=[get_label_id(service)],
        q="is:unread"
    ).execute()

    messages = results.get("messages", [])
    leads = []

    for msg in messages:
        detail = service.users().messages().get(
            userId="me",
            messageId=msg["id"],
            format="full"
        ).execute()

        body = extract_body(detail)
        lead = parse_lead(body)
        lead["message_id"] = msg["id"]
        leads.append(lead)

        # 既読にする
        service.users().messages().modify(
            userId="me",
            id=msg["id"],
            body={"removeLabelIds": ["UNREAD"]}
        ).execute()

    return leads

def get_label_id(service):
    labels = service.users().labels().list(userId="me").execute()
    for label in labels.get("labels", []):
        if label["name"] == LABEL_NAME:
            return label["id"]
    raise ValueError(f"ラベル '{LABEL_NAME}' が見つかりません")

def extract_body(detail):
    parts = detail.get("payload", {}).get("parts", [])
    for part in parts:
        if part["mimeType"] == "text/plain":
            data = part["body"].get("data", "")
            return base64.urlsafe_b64decode(data).decode("utf-8")
    # partsがない場合
    data = detail.get("payload", {}).get("body", {}).get("data", "")
    return base64.urlsafe_b64decode(data).decode("utf-8")

def parse_lead(body: str) -> dict:
    """メール本文から各項目を抽出"""
    def extract(pattern):
        m = re.search(pattern, body)
        return m.group(1).strip() if m else ""

    return {
        "company":  extract(r"会社名[（(]店舗名[）)][:：]\s*(.+)"),
        "name":     extract(r"担当者名[:：]\s*(.+)"),
        "phone":    extract(r"電話番号[:：]\s*(.+)"),
        "email":    extract(r"メールアドレス[:：]\s*(.+)"),
        "message":  extract(r"ご相談内容[:：]\s*([\s\S]+?)(?:\n\n|\Z)"),
        "url":      extract(r"(https?://[^\s]+)"),
    }

def detect_source(url: str) -> str:
    if not url:
        return "不明"
    if "utm_source=google" in url:
        return "Google広告"
    elif "utm_source=meta" in url or "utm_source=facebook" in url:
        return "Meta広告"
    elif "utm_source=organic" in url:
        return "SEO"
    elif "utm_source" not in url:
        return "直接流入"
    else:
        return url
