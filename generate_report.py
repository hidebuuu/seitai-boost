"""
整体ブースト LP分析 + 競合リサーチ → Word文書出力
使い方: python generate_report.py
"""

from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from datetime import datetime
import os

OUTPUT_DIR = os.path.dirname(os.path.abspath(__file__))
OUTPUT_FILE = os.path.join(OUTPUT_DIR, "整体ブースト_LP分析レポート.docx")


def set_cell_shading(cell, color_hex):
    """セルの背景色を設定"""
    shading = cell._element.get_or_add_tcPr()
    shading_elm = shading.makeelement(qn("w:shd"), {
        qn("w:fill"): color_hex,
        qn("w:val"): "clear",
    })
    shading.append(shading_elm)


def add_heading_with_style(doc, text, level=1):
    """見出しを追加"""
    heading = doc.add_heading(text, level=level)
    for run in heading.runs:
        run.font.color.rgb = RGBColor(0x33, 0x33, 0x33)
    return heading


def add_table(doc, headers, rows, col_widths=None):
    """テーブルを追加"""
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Light Grid Accent 1"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    # ヘッダー行
    for i, header in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = header
        for paragraph in cell.paragraphs:
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in paragraph.runs:
                run.bold = True
                run.font.size = Pt(9)
        set_cell_shading(cell, "F4A460")

    # データ行
    for row_idx, row_data in enumerate(rows):
        for col_idx, val in enumerate(row_data):
            cell = table.rows[row_idx + 1].cells[col_idx]
            cell.text = str(val)
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.font.size = Pt(9)

    return table


def build_document():
    doc = Document()

    # デフォルトフォント設定
    style = doc.styles["Normal"]
    font = style.font
    font.name = "游ゴシック"
    font.size = Pt(10.5)
    style.element.rPr.rFonts.set(qn("w:eastAsia"), "游ゴシック")

    # ============================================================
    # 表紙
    # ============================================================
    for _ in range(6):
        doc.add_paragraph("")

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("整体ブースト LP分析レポート")
    run.font.size = Pt(28)
    run.bold = True
    run.font.color.rgb = RGBColor(0xE8, 0x8D, 0x3F)

    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = subtitle.add_run("競合市場リサーチ & LP改善提案")
    run.font.size = Pt(16)
    run.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

    doc.add_paragraph("")

    date_p = doc.add_paragraph()
    date_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = date_p.add_run(f"作成日: {datetime.now().strftime('%Y年%m月%d日')}")
    run.font.size = Pt(12)
    run.font.color.rgb = RGBColor(0x99, 0x99, 0x99)

    doc.add_page_break()

    # ============================================================
    # 目次
    # ============================================================
    add_heading_with_style(doc, "目次", level=1)
    toc_items = [
        "第1章 エグゼクティブサマリー",
        "第2章 現状LP構成分析",
        "第3章 競合市場リサーチ（17社）",
        "第4章 競合料金比較表",
        "第5章 整体ブーストのポジショニング分析",
        "第6章 LP改善提案",
        "第7章 アクション優先度TOP10",
    ]
    for item in toc_items:
        p = doc.add_paragraph(item)
        p.paragraph_format.space_after = Pt(4)

    doc.add_page_break()

    # ============================================================
    # 第1章 エグゼクティブサマリー
    # ============================================================
    add_heading_with_style(doc, "第1章 エグゼクティブサマリー", level=1)

    doc.add_paragraph(
        "本レポートは、整体ブーストのLP（ランディングページ）の現状分析と、"
        "整体院・治療院向け広告運用代行市場における競合17社のリサーチ結果をまとめたものです。"
    )

    add_heading_with_style(doc, "主な調査結果", level=2)
    findings = [
        "整体ブーストの月額5万円〜（広告運用+制作+売上設計すべて込み）は、業界で最もコスパの高い価格帯に位置する",
        "競合の広告代理店は一般的に広告費の20%（最低月額15〜25万円）を請求し、LP制作は別費用",
        "治療院特化コンサル（クドケン等）は月額10〜30万円が相場",
        "「1エリア1院限定」は他社に類を見ない独自の差別化ポイント",
        "LPの構成は強力だが、改善余地のあるセクションが複数存在する",
    ]
    for f in findings:
        doc.add_paragraph(f, style="List Bullet")

    doc.add_page_break()

    # ============================================================
    # 第2章 現状LP構成分析
    # ============================================================
    add_heading_with_style(doc, "第2章 現状LP構成分析", level=1)

    doc.add_paragraph(
        "現在のLPは全20ページ（スマートフォン表示）で構成されています。"
        "以下に各セクションの構成と内容を整理します。"
    )

    lp_sections = [
        ["FV（ファーストビュー）", "「月10万円の広告費で月間新規予約60件以上を実現」\n月額5万円〜 / CTA「今すぐ無料で売上改善診断を受ける」", "★★★★☆"],
        ["実績紹介", "根っこる整体: CPA¥1,802/月61件\nHiloment: 広告費¥217,687/92件\nPLEVE: 実績表示あり", "★★★★★"],
        ["料金プラン", "月額5万円〜\n含まれる内容リスト（広告運用、動画制作、売上設計等）", "★★★☆☆"],
        ["課題提起", "「なぜこの価格で提供できるのか」\nお悩みリスト / 広告の設計問題", "★★★★☆"],
        ["問題深掘り", "「広告は出しているのに儲かる構造になっていない」\n「広告は設定して終わりではない」", "★★★★☆"],
        ["差別化", "「整体ブーストは違います」\n100店舗以上の運用データ\n1人生産性60万→100万超え", "★★★★★"],
        ["推薦者の声", "レインボウ(約200店舗)/Le pilates(約70店舗)\n代表取締役 東様", "★★★★☆"],
        ["お客様の声（3件）", "Voice01: ELEMENT 全国64店舗\nVoice02: PLEVE 青木様\nVoice03: Hiloment 平田心様", "★★★★☆"],
        ["限定オファー", "今月3社限定 / 初回2万円キャッシュバック", "★★★☆☆"],
        ["選ばれる3つの理由", "①月5万円〜で全て込み ②自社6店舗経営 ③1エリア1院限定", "★★★★★"],
        ["利用の流れ", "Step01〜04（申込→診断→契約→運用開始 最短1週間）", "★★★☆☆"],
        ["代表プロフィール", "小林英樹 / 整体院広告100店舗以上支援 / 自社6店舗経営", "★★★★☆"],
        ["お問い合わせフォーム", "会社名・担当者名・電話番号・メールアドレス・相談内容", "★★★☆☆"],
        ["Q&A（5問）", "料金・サポート品質・小規模対応・変化スピード・解約条件", "★★★★☆"],
        ["感情訴求＋最終CTA", "「技術があるのに埋もれている整体院を救いたい」\n「現状を診断してみませんか？」", "★★★★☆"],
    ]

    add_table(doc, ["セクション", "内容概要", "評価"], lp_sections)

    doc.add_page_break()

    # ============================================================
    # 第3章 競合市場リサーチ
    # ============================================================
    add_heading_with_style(doc, "第3章 競合市場リサーチ（17社）", level=1)

    doc.add_paragraph(
        "整体院・治療院向けの広告運用代行・集客支援サービスを提供する "
        "主要17社を調査しました。"
    )

    competitors = [
        {
            "name": "クドケン（株式会社クドケン）",
            "price": "月額10万〜30万円",
            "initial": "要問合せ",
            "service": "治療院専門の経営コンサル、HP制作、PPC広告運用、チラシ制作、リピート対策、院内オペレーション改善",
            "strength": "治療院業界で最も知名度が高い。DVD教材・セミナー等教育コンテンツ豊富。累計クライアント数多数",
            "target": "治療院全般",
            "period": "6ヶ月〜",
        },
        {
            "name": "プロデュース・アクティビスト",
            "price": "月額3万〜5万円",
            "initial": "HP制作費30万〜80万円",
            "service": "治療院専門HP制作、SEO対策、PPC広告運用代行、MEO対策",
            "strength": "治療院特化Web制作。制作実績豊富で訴求ポイントを理解したデザイン・コピー",
            "target": "治療院全般",
            "period": "要問合せ",
        },
        {
            "name": "セルフル（クドケン系列）",
            "price": "月額6,980〜14,980円",
            "initial": "無料〜数万円",
            "service": "治療院専用HP作成ツール（テンプレート型）、SEO対策済みテンプレート",
            "strength": "低コストでHP自作可能。テンプレートが治療院に最適化",
            "target": "治療院全般",
            "period": "要問合せ",
        },
        {
            "name": "エミシア",
            "price": "月額5万〜15万円",
            "initial": "要問合せ",
            "service": "治療院専門Web集客支援、リスティング広告運用、HP制作・改善、MEO対策",
            "strength": "治療院業界専門。データに基づいた広告運用と改善提案",
            "target": "治療院全般",
            "period": "要問合せ",
        },
        {
            "name": "ヘルスケアマーケティング",
            "price": "要問合せ",
            "initial": "要問合せ",
            "service": "治療院向けマーケティング支援、HP制作、広告運用、コンサル",
            "strength": "ヘルスケア領域特化のマーケティング支援",
            "target": "治療院・ヘルスケア事業全般",
            "period": "要問合せ",
        },
        {
            "name": "グリーンツリー（治療院集客ラボ）",
            "price": "月額5万〜10万円",
            "initial": "要問合せ",
            "service": "治療院向け集客コンサル、PPC広告運用、HP改善、LINE公式活用支援",
            "strength": "治療院特化の集客コンサル。PPC広告に強み",
            "target": "治療院全般",
            "period": "要問合せ",
        },
        {
            "name": "バリューワン（からだケア/しんきゅうコンパス）",
            "price": "無料〜数万円",
            "initial": "無料〜",
            "service": "治療院ポータルサイト掲載、口コミ集客、予約システム",
            "strength": "ポータルサイト型集客。しんきゅうコンパスは業界最大級",
            "target": "整体院・鍼灸院・接骨院",
            "period": "要問合せ",
        },
        {
            "name": "ジニアス・ブレイン",
            "price": "月額10万〜20万円",
            "initial": "要問合せ",
            "service": "治療院向け経営コンサル、集客戦略立案、スタッフ教育、広告戦略",
            "strength": "経営全般の総合支援。売上アップ+経営改善",
            "target": "治療院全般",
            "period": "6ヶ月〜",
        },
        {
            "name": "田村剛志（治療院マーケティング研究所）",
            "price": "月額3万〜10万円",
            "initial": "要問合せ",
            "service": "治療院専門の経営・集客コンサル、グループコンサル、セミナー",
            "strength": "業界著名コンサルタント。実践的ノウハウと多くの成功事例",
            "target": "治療院全般（特に整骨院・接骨院）",
            "period": "要問合せ",
        },
        {
            "name": "プレジャーサポート",
            "price": "月額5万円〜",
            "initial": "要問合せ",
            "service": "整骨院・治療院向けHP制作、リスティング広告運用、MEO対策、SNS運用",
            "strength": "治療院業界特化のWeb集客支援",
            "target": "整骨院・治療院",
            "period": "要問合せ",
        },
        {
            "name": "サクラス（ほねぺじ）",
            "price": "月額5,500円〜",
            "initial": "0円〜",
            "service": "整骨院・接骨院専門のHP制作（テンプレート型）",
            "strength": "低価格HP制作。初期費用を抑えて開始可能",
            "target": "接骨院・整骨院",
            "period": "12ヶ月〜（推定）",
        },
        {
            "name": "リグア（LIGUA）",
            "price": "高額帯（要問合せ）",
            "initial": "要問合せ",
            "service": "整骨院向け経営支援、Web集客支援、レセプトシステム、研修、物販支援",
            "strength": "上場企業。集客だけでなく経営基盤全体をサポート。業界最大手級",
            "target": "整骨院・接骨院（柔整業界メイン）",
            "period": "要問合せ",
        },
        {
            "name": "DYM（DYMリスティング）",
            "price": "広告費の20%（最低月額25万円〜）",
            "initial": "要問合せ",
            "service": "リスティング広告運用代行、SNS広告、ディスプレイ広告、LP制作",
            "strength": "大手広告代理店。多業種の広告運用実績。医療・ヘルスケア領域実績あり",
            "target": "多業種（治療院含む）",
            "period": "要問合せ",
        },
        {
            "name": "一般的な広告代理店",
            "price": "広告費の20%（最低月額10万〜50万円）",
            "initial": "5万〜10万円",
            "service": "リスティング広告運用、Facebook/Instagram広告、LP制作、アクセス解析",
            "strength": "広告運用ノウハウは豊富だが治療院特化ではない",
            "target": "多業種",
            "period": "3〜6ヶ月",
        },
        {
            "name": "TOGL（MEO専門）",
            "price": "月額2万〜5万円",
            "initial": "要問合せ",
            "service": "MEO対策（Googleビジネスプロフィール最適化）、口コミ対策、Web集客支援",
            "strength": "MEO対策に特化。店舗型ビジネスのローカル検索上位表示",
            "target": "店舗型ビジネス全般",
            "period": "6ヶ月〜",
        },
        {
            "name": "一人治療院集客サポート",
            "price": "月額3万〜8万円",
            "initial": "要問合せ",
            "service": "一人治療院向け集客支援、HP制作、PPC広告運用、SNS活用",
            "strength": "一人経営の小規模院に特化。低予算向け",
            "target": "一人治療院・小規模整体院",
            "period": "要問合せ",
        },
        {
            "name": "メディカルブレイン",
            "price": "月額3万〜5万円",
            "initial": "要問合せ",
            "service": "治療院向けSEO対策、コンテンツマーケティング、リスティング広告運用",
            "strength": "医療・治療院領域のSEOに強み",
            "target": "治療院・医療機関",
            "period": "6ヶ月〜",
        },
    ]

    for i, comp in enumerate(competitors, 1):
        add_heading_with_style(doc, f"{i}. {comp['name']}", level=3)
        details = [
            f"月額料金: {comp['price']}",
            f"初期費用: {comp['initial']}",
            f"サービス内容: {comp['service']}",
            f"強み・特徴: {comp['strength']}",
            f"ターゲット: {comp['target']}",
            f"最低契約期間: {comp['period']}",
        ]
        for d in details:
            doc.add_paragraph(d, style="List Bullet")

    doc.add_page_break()

    # ============================================================
    # 第4章 競合料金比較表
    # ============================================================
    add_heading_with_style(doc, "第4章 競合料金比較表", level=1)

    doc.add_paragraph("月額料金の安い順に並べた比較表です。整体ブーストを太字で強調しています。")

    price_rows = [
        ["1", "ほねぺじ（サクラス）", "5,500円〜", "0円〜", "HP制作のみ"],
        ["2", "セルフル", "6,980円〜", "無料〜", "HP制作ツール"],
        ["3", "からだケア等ポータル", "無料〜数万円", "無料〜", "ポータル掲載"],
        ["4", "MEO専門（TOGL等）", "2万〜5万円", "要問合せ", "MEOのみ"],
        ["5", "一人治療院集客サポート", "3万円〜", "要問合せ", "小規模向け集客"],
        ["6", "メディカルブレイン", "3万〜5万円", "要問合せ", "SEO・広告運用"],
        ["7", "田村剛志/グループコンサル", "3万円〜", "要問合せ", "コンサル中心"],
        ["8", "プロデュース・アクティビスト", "3万〜5万円", "30万〜80万円", "HP制作+集客"],
        ["★", "【整体ブースト】", "5万円〜", "込み", "広告運用+制作+売上設計すべて込み"],
        ["9", "エミシア", "5万〜15万円", "要問合せ", "Web集客全般"],
        ["10", "プレジャーサポート", "5万円〜", "要問合せ", "HP+広告+MEO"],
        ["11", "グリーンツリー", "5万〜10万円", "要問合せ", "集客コンサル"],
        ["12", "クドケン", "10万〜30万円", "要問合せ", "総合コンサル"],
        ["13", "ジニアス・ブレイン", "10万〜20万円", "要問合せ", "経営コンサル"],
        ["14", "DYM等大手代理店", "広告費の20%", "別途", "広告運用のみ"],
        ["15", "リグア", "高額帯", "要問合せ", "経営支援全般"],
    ]

    add_table(
        doc,
        ["順位", "会社名", "月額料金", "初期費用", "主な内容"],
        price_rows,
    )

    doc.add_page_break()

    # ============================================================
    # 第5章 ポジショニング分析
    # ============================================================
    add_heading_with_style(doc, "第5章 整体ブーストのポジショニング分析", level=1)

    add_heading_with_style(doc, "市場における位置づけ", level=2)
    doc.add_paragraph(
        "整体ブーストは月額5万円で「広告運用 + LP/HP制作 + 売上設計」をすべて含むワンパッケージ型サービスです。"
        "この価格帯は市場において中価格帯の下限に位置しますが、含まれるサービス範囲を考慮すると"
        "圧倒的にコストパフォーマンスが高いポジションにあります。"
    )

    add_heading_with_style(doc, "競合カテゴリ別比較", level=2)
    positioning_rows = [
        ["月額料金", "5万円〜", "10万〜30万円", "3万〜5万円", "広告費の20%\n+最低15万円〜"],
        ["初期費用", "込み", "別途発生", "30万〜80万円", "5万〜10万円"],
        ["広告運用", "含む", "含む\n（別料金の場合あり）", "別料金 or なし", "含む"],
        ["HP/LP制作", "含む", "別料金", "含む", "別料金"],
        ["売上設計", "含む", "含む", "なし", "なし"],
        ["業界特化", "整体院特化", "治療院全般", "治療院全般", "多業種"],
        ["エリア限定", "1エリア1院", "なし", "なし", "なし"],
    ]
    add_table(
        doc,
        ["比較軸", "整体ブースト", "大手コンサル\n（クドケン等）", "HP制作会社", "一般広告代理店"],
        positioning_rows,
    )

    doc.add_paragraph("")

    add_heading_with_style(doc, "競争優位性", level=2)
    advantages = [
        ("オールインワンの明朗会計",
         "広告運用・制作・売上設計がすべて月額5万円に含まれるのは競合で類を見ないコスパ。"
         "HP制作会社に頼むだけで初期費用30万円以上が業界相場であり、初期費用込みで月額5万円は極めて強い訴求力がある。"),
        ("1エリア1院限定の独占モデル",
         "これは最大の差別化要素。競合コンサル会社は同エリアに複数クライアントを持つことがあり、"
         "利益相反の問題が生じうる。「あなたのエリアではあなたの院だけ」という約束は安心感が高い。"),
        ("売上設計まで含む包括サービス",
         "多くの集客支援サービスは「集客」だけで終わる。売上設計（単価設定、リピート率向上、LTV最大化）"
         "まで含む点は、クドケン等の高額コンサルと同等のサービス範囲を低価格で実現。"),
        ("自社6店舗経営の実践知",
         "机上の空論ではなく、自社で整体院・ピラティス6店舗を経営している実績がある。"
         "「経営者視点」での提案ができるのは、純粋な広告代理店にはない強み。"),
    ]
    for title, desc in advantages:
        p = doc.add_paragraph()
        run = p.add_run(f"■ {title}")
        run.bold = True
        doc.add_paragraph(desc)

    add_heading_with_style(doc, "注意すべき課題", level=2)
    challenges = [
        "「安すぎて不安」という心理障壁: クドケン等が月額10〜30万円の中、5万円は逆に不安を感じさせる可能性あり。実績・事例の充実が重要",
        "1エリア1院限定 = スケーラビリティの制約: 事業成長の上限が地理的に制約される。逆に「希少価値」「早い者勝ち」として訴求することで緊急性を生み出せる",
        "「月額5万円〜」の「〜」部分の透明性: 上限がいくらになるのか明確にすることで信頼感が増す",
    ]
    for c in challenges:
        doc.add_paragraph(c, style="List Bullet")

    doc.add_page_break()

    # ============================================================
    # 第6章 LP改善提案
    # ============================================================
    add_heading_with_style(doc, "第6章 LP改善提案", level=1)

    # 6-1 FV改善
    add_heading_with_style(doc, "6-1. ファーストビュー（FV）の改善", level=2)
    doc.add_paragraph("現状: 「月10万円の広告費で月間新規予約60件以上を実現」/ 月額5万円〜")
    improvements = [
        "数字の具体性を強化: 「月10万円の広告費」は良いが、「CPA 1,802円」等の具体数値をFVに入れるとインパクト増",
        "ターゲットの明確化: 「整体院オーナー様」等、誰向けのサービスかをFV内で明示する",
        "ベネフィットの追加: 「広告費月10万円」だけでなく「利益率○%アップ」等の経営者が本当に欲しい数字を入れる",
        "社会的証明の追加: 「100店舗以上の支援実績」をFVに入れる（現状は中盤にある）",
        "CTAボタンの改善: 「今すぐ無料で売上改善診断を受ける」は良いが、ボタン周辺に「30秒で完了」「無料」等のマイクロコピーを追加",
    ]
    for imp in improvements:
        doc.add_paragraph(imp, style="List Bullet")

    # 6-2 実績セクション
    add_heading_with_style(doc, "6-2. 実績紹介セクションの改善", level=2)
    doc.add_paragraph("現状: 根っこる整体・Hiloment・PLEVEの3社の実績を表示")
    improvements2 = [
        "Before/After形式で表示: 「導入前 CPA ¥5,000 → 導入後 CPA ¥1,802」のような比較形式にする",
        "実績数を5社以上に増やす: 3社では「たまたま上手くいった」と思われる可能性あり",
        "業態バリエーション: 整体院・整骨院・ピラティスなど異なる業態の事例を見せる",
        "グラフ・チャートの活用: 数字だけでなく視覚的にインパクトのあるグラフを使う",
        "「開始○ヶ月で達成」等の時間軸を追加: 成果までのスピード感を伝える",
    ]
    for imp in improvements2:
        doc.add_paragraph(imp, style="List Bullet")

    # 6-3 料金セクション
    add_heading_with_style(doc, "6-3. 料金プランセクションの改善", level=2)
    doc.add_paragraph("現状: 月額5万円〜、含まれる内容リスト")
    improvements3 = [
        "競合との比較表を追加: 「一般的な広告代理店: 月額15〜30万円 → 整体ブースト: 月額5万円〜」の比較表",
        "「他社でかかる費用の内訳」を見せる: HP制作費30万円+広告運用費月10万円+コンサル費月10万円=年間350万円 → 整体ブースト:年間60万円",
        "料金の「〜」の上限を明示: 「月額5万〜10万円」等、上限を示すことで安心感を",
        "広告費は別途であることの明示: 月額5万円に広告費が含まれるかどうかを明確にする（Q&Aにはあるがセクション内で明示すべき）",
    ]
    for imp in improvements3:
        doc.add_paragraph(imp, style="List Bullet")

    # 6-4 お客様の声
    add_heading_with_style(doc, "6-4. お客様の声セクションの改善", level=2)
    doc.add_paragraph("現状: 推薦者1名 + お客様の声3名")
    improvements4 = [
        "動画テスティモニアルの追加: テキストだけでなく、顧客の動画インタビューがあると信頼性が大幅アップ",
        "具体的な数字を含める: 「売上が○%アップした」「新規が○件増えた」等の定量的な声",
        "院の規模バリエーション: 1人院〜多店舗まで様々な規模の事例",
        "星評価やNPS等の定量的な満足度指標: 「お客様満足度95%」等",
    ]
    for imp in improvements4:
        doc.add_paragraph(imp, style="List Bullet")

    # 6-5 CTA
    add_heading_with_style(doc, "6-5. CTA（行動喚起）の改善", level=2)
    doc.add_paragraph("現状: FVと最終セクションにCTAあり")
    improvements5 = [
        "中間CTAの追加: 実績セクション後、料金セクション後にもCTAを配置（現状はFVと最後のみ）",
        "CTAの多様化: 「無料診断」以外にも「事例集ダウンロード」「LINE相談」等の軽いCTAを用意",
        "緊急性の強化: 「今月3社限定」を全CTAに連動させる",
        "電話番号の追加: フォーム以外にも「今すぐ電話」のオプションがあると即決型の顧客を逃さない",
    ]
    for imp in improvements5:
        doc.add_paragraph(imp, style="List Bullet")

    # 6-6 不足セクション
    add_heading_with_style(doc, "6-6. 追加すべきセクション", level=2)
    missing_sections = [
        ("導入事例の詳細ページ（ケーススタディ）",
         "現在は簡易的な実績紹介のみ。1社ずつの詳細な導入ストーリー（課題→施策→結果→感想）があると説得力が大幅に向上する。"),
        ("サービスの流れの可視化（タイムライン）",
         "Step01〜04はあるが、「開始1ヶ月目: ○○、2ヶ月目: ○○、3ヶ月目: ○○」のように時系列での成果イメージを示す。"),
        ("よくある失敗パターン",
         "「自分で広告を出して失敗した」「安い代理店に頼んで失敗した」等、ターゲットが共感する失敗事例を入れ、そこからの転換ストーリーにする。"),
        ("メディア掲載・受賞実績",
         "もしあれば、メディア掲載や業界内での受賞実績を掲載すると第三者評価として効果的。"),
        ("保証・リスクリバーサル",
         "「成果が出なければ返金」等の保証があると、申し込みハードルが大幅に下がる。最低でも「初月解約OK」等のリスクリバーサルを検討。"),
        ("比較表セクション",
         "「整体ブースト vs 一般広告代理店 vs 自分でやる場合」の3択比較表。費用・時間・成果を一覧で比較し、整体ブーストの優位性を視覚的に伝える。"),
    ]
    for title, desc in missing_sections:
        p = doc.add_paragraph()
        run = p.add_run(f"■ {title}")
        run.bold = True
        doc.add_paragraph(desc)

    # 6-7 デザイン・UX
    add_heading_with_style(doc, "6-7. デザイン・UX改善", level=2)
    ux_improvements = [
        "スマホファーストの最適化: 現状もスマホ対応だが、ボタンサイズやタップ領域の最適化を",
        "ページ読み込み速度: 画像の最適化（WebP形式等）でページ速度を改善",
        "スクロール進捗バーの追加: ページが長いので、ユーザーが現在位置を把握できるように",
        "固定CTAバー: 画面下部に常時表示されるCTAボタン（「無料診断を受ける」）",
        "チャットウィジェットの追加: リアルタイムで質問できるチャット機能があると離脱を防げる",
    ]
    for imp in ux_improvements:
        doc.add_paragraph(imp, style="List Bullet")

    doc.add_page_break()

    # ============================================================
    # 第7章 アクション優先度TOP10
    # ============================================================
    add_heading_with_style(doc, "第7章 アクション優先度TOP10", level=1)

    doc.add_paragraph(
        "以下は、LP改善のために実施すべきアクションを優先度順に並べたものです。"
        "影響度（売上インパクト）と実装難易度を考慮してランク付けしています。"
    )

    action_rows = [
        ["1", "FVに「100店舗以上の支援実績」を追加",
         "高", "低", "1日",
         "社会的証明をFVに入れるだけで信頼性が大幅アップ"],
        ["2", "中間CTAを2〜3箇所追加",
         "高", "低", "1日",
         "実績セクション後・料金後にCTAを追加し、離脱を防ぐ"],
        ["3", "競合との比較表セクションを新設",
         "高", "中", "3日",
         "「整体ブースト vs 代理店 vs 自分で」の比較表で優位性を視覚化"],
        ["4", "実績をBefore/After形式に変更",
         "高", "中", "3日",
         "「導入前→導入後」の変化を数字で見せ、インパクトを強化"],
        ["5", "料金セクションに「他社費用比較」追加",
         "高", "中", "2日",
         "「年間350万円→年間60万円」のようなコスト比較でお得感を訴求"],
        ["6", "固定CTAバーの実装",
         "中", "低", "1日",
         "画面下部に常時表示のCTAボタンでいつでもアクション可能に"],
        ["7", "導入事例の詳細ページを3社分作成",
         "高", "高", "2週間",
         "課題→施策→結果→感想の詳細ストーリーで説得力向上"],
        ["8", "実績数を5社以上に増加",
         "中", "中", "1週間",
         "事例の母数を増やし「たまたま」ではない印象を強化"],
        ["9", "動画テスティモニアルの追加",
         "中", "高", "2週間",
         "顧客の動画インタビューで信頼性を大幅強化"],
        ["10", "保証・リスクリバーサルの導入",
         "高", "中", "3日",
         "「成果保証」や「初月解約OK」で申し込みハードルを下げる"],
    ]

    add_table(
        doc,
        ["優先度", "アクション", "影響度", "難易度", "想定期間", "理由"],
        action_rows,
    )

    doc.add_paragraph("")
    doc.add_paragraph("")

    # 締めの一文
    p = doc.add_paragraph()
    run = p.add_run("以上、整体ブーストLP分析レポートです。")
    run.bold = True
    doc.add_paragraph(
        "本レポートの内容を基に、優先度の高いアクションから順に実施することで、"
        "LP全体のCVR改善が期待できます。ご不明点があればお気軽にご相談ください。"
    )

    # ============================================================
    # 保存
    # ============================================================
    doc.save(OUTPUT_FILE)
    print(f"レポート出力完了: {OUTPUT_FILE}")


if __name__ == "__main__":
    build_document()
