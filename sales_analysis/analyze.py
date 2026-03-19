import os
import json
import anthropic
from pathlib import Path

client = anthropic.Anthropic(api_key=os.getenv("ANTHROPIC_API_KEY"))

def load_prompt():
    prompt_path = Path(__file__).parent / "prompts" / "sales_eval.md"
    return prompt_path.read_text(encoding="utf-8")

def analyze_transcript(transcript: dict) -> dict:
    """商談テキストをClaudeで分析"""
    system_prompt = load_prompt()

    user_message = f"""
## 商談タイトル
{transcript['title']}

## 商談時間
{transcript['duration'] // 60}分

## 文字起こし
{transcript['text']}
"""

    message = client.messages.create(
        model="claude-sonnet-4-5-20250929",
        max_tokens=1500,
        system=system_prompt,
        messages=[{"role": "user", "content": user_message}]
    )

    raw = message.content[0].text

    # JSON部分だけ抽出
    start = raw.find("{")
    end = raw.rfind("}") + 1
    result = json.loads(raw[start:end])

    return {
        "transcript_id": transcript["id"],
        "title": transcript["title"],
        "created_at": transcript["created_at"],
        "duration_min": transcript["duration"] // 60,
        **result
    }
