import os
from dotenv import load_dotenv
from lead_management.gmail_fetch import get_unread_leads, detect_source
from lead_management.sheets_lead import append_lead
from lead_management.notify_lead import notify

load_dotenv()

def main():
    print("リード取得を開始します...")

    leads = get_unread_leads()

    if not leads:
        print("新規の問い合わせはありませんでした")
        return

    print(f"{len(leads)}件の問い合わせを処理します")

    for lead in leads:
        try:
            lead["source"] = detect_source(lead.get("url", ""))
            append_lead(lead)
            notify(lead)
            print(f"完了: {lead.get('company')}")
        except Exception as e:
            print(f"エラー: {lead.get('company')} - {e}")
            continue

if __name__ == "__main__":
    main()
