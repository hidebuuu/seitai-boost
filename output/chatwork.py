import os
import requests

CHATWORK_API_TOKEN = os.getenv("CHATWORK_API_TOKEN")
CHATWORK_ROOM_ID = os.getenv("CHATWORK_ROOM_ID")

def notify(result: dict):
    scores = result.get("scores", {})
    improvements = result.get("improvements", [])
    risk_flags = result.get("risk_flags", [])

    # リスクフラグがあれば冒頭に警告
    flag_line = ""
    if risk_flags:
        flag_line = f"[info][title]⚠️ 失注リスクあり[/title]{chr(10).join(risk_flags)}[/info]\n"

    improvements_text = "\n".join([f"・{i}" for i in improvements])

    message = f"""[info][title]📊 商談分析レポート｜{result.get('title', '')}[/title]
🕐 時間：{result.get('duration_min', '')}分
🎯 受注可能性：{result.get('win_probability', '')}
📈 スコア：{scores.get('total', '')}/40点
　├ ヒアリング：{scores.get('hearing', '')}/10
　├ 数字根拠：{scores.get('evidence', '')}/10
　├ 反論対応：{scores.get('objection', '')}/10
　└ クロージング：{scores.get('closing', '')}/10

💬 総評
{result.get('summary', '')}
[/info]
{flag_line}
[info][title]🔧 改善点[/title]
{improvements_text}
[/info]"""

    requests.post(
        f"https://api.chatwork.com/v2/rooms/{CHATWORK_ROOM_ID}/messages",
        headers={"X-ChatWorkToken": CHATWORK_API_TOKEN},
        data={"body": message}
    )
    print(f"Chatwork通知完了: {result.get('title')}")
