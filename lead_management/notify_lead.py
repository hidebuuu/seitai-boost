import os
import requests

CHATWORK_API_TOKEN = os.getenv("CHATWORK_API_TOKEN")
CHATWORK_ROOM_ID = os.getenv("CHATWORK_ROOM_ID")

def notify(lead: dict):
    message = f"""[info][title]🔔 整体ブースト 新規問い合わせ[/title]
🏢 会社名：{lead.get('company', '')}
👤 担当者：{lead.get('name', '')}
📞 電話：{lead.get('phone', '')}
📧 メール：{lead.get('email', '')}
📣 流入経路：{lead.get('source', '不明')}
🔗 URL：{lead.get('url', 'なし')}

💬 相談内容
{lead.get('message', '')}
[/info]"""

    requests.post(
        f"https://api.chatwork.com/v2/rooms/{CHATWORK_ROOM_ID}/messages",
        headers={"X-ChatWorkToken": CHATWORK_API_TOKEN},
        data={"body": message}
    )
    print(f"Chatwork通知完了: {lead.get('company')}")
