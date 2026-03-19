import os
from dotenv import load_dotenv
from sales_analysis.drive_fetch import get_new_transcripts, mark_processed
from sales_analysis.analyze import analyze_transcript
from output.sheets import append_result
from output.chatwork import notify

load_dotenv()

def main():
    print("商談分析を開始します...")

    transcripts, processed = get_new_transcripts()

    if not transcripts:
        print("新規の文字起こしはありませんでした")
        return

    print(f"{len(transcripts)}件の商談を処理します")

    processed_ids = []
    for t in transcripts:
        try:
            # 短すぎる録音はスキップ（推定5分未満）
            if t["duration"] < 300:
                print(f"スキップ（短すぎる）: {t['title']}")
                continue

            result = analyze_transcript(t)
            append_result(result)
            notify(result)

            processed_ids.append(t["id"])
            print(f"完了: {t['title']}")

        except Exception as e:
            print(f"エラー: {t['title']} - {e}")
            continue

    mark_processed(processed_ids, processed)
    print("全件処理完了")

if __name__ == "__main__":
    main()
