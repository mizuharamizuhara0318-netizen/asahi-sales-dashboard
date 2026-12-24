# -*- coding: utf-8 -*-
"""
📖 AI営業アシスタント：図解付き操作ヘルプ＆検索ガイドモジュール
- Streamlit 非依存の純粋ロジック（detect_help_guide_topic / build_help_guide_result）
- 図解カード＆ワンクリック直通 UI 描画（render_help_guide_panel）
"""
import html as _html
import re
import unicodedata

import pandas as pd
import streamlit as st


# トピック定義順（タブ／ピル切替バーの表示順）
HELP_TOPIC_ORDER = [
    ("chat_search_guide", "🤖 チャットで検索できること"),
    ("quote_overview", "🧮 簡易見積 全体マップ"),
    ("quote_new", "📝 新規見積作成"),
    ("lot_csv", "🏷️ 加盟店価格登録CSV"),
    ("lot_chat", "💬 言葉・コピペ価格変更CSV"),
    ("saved_smaregi", "📋 保存済み見積・スマレジCSV"),
    ("stock_chat", "🏭 在庫チャットの見方"),
]

HELP_TOPIC_LABEL_MAP = dict(HELP_TOPIC_ORDER)


# ヘルプ質問の意図シグナル（「やり方・使い方・操作方法・何が検索できる」等）
_HELP_INTENT_SIGNALS = (
    "使い方", "つかいかた", "操作方法", "操作手順", "操作ガイド", "操作説明",
    "やり方", "やりかた", "手順", "マニュアル", "ヘルプ", "ガイド", "図解",
    "どうやって", "どうやる", "どうやっ", "どう使", "どうすれば", "どうしたら",
    "作り方", "つくりかた", "出し方", "だしかた", "作成方法", "入力方法", "登録方法", "出力方法", "する方法", "方法",
    "何が検索", "なにが検索", "何を検索", "なにを検索", "検索できる", "検索のコツ", "検索方法", "聞き方",
    "何ができる", "なにができる", "できること", "機能一覧", "できる事",
    "見方", "みかた", "意味", "とは", "ってなに", "って何", "どういう", "詳しい説明", "詳しい操作", "説明して",
)

# 実データ照会クエリを絶対に奪わないための除外ガード
_DATA_QUERY_GUARD_WORDS = (
    "売上が落ち", "売上下が", "売れ数が落ち", "減った理由", "落ちてる理由", "下がった理由",
    "売上を上げ", "粗利を上げ", "利益を上げ",
    "提案メールを作", "メールを作って", "メール作成", "文面を作",
    "なにを売れ", "何を売れ", "単価いくら", "いくら？", "何円",
    "在庫ある", "在庫数", "いける？", "いける?", "足りる？", "足りる?", "出せる？", "出せる?",
)


def detect_help_guide_topic(query):
    """
    ユーザーの自然文クエリが「操作ヘルプ・検索ガイド」の質問かを判定し、
    該当トピックID（または None）を返す純粋関数。
    ※通常の売上・在庫・原因診断・提案メール作成クエリには絶対に誤爆させない。
    """
    q_raw = unicodedata.normalize("NFKC", str(query or "")).strip()
    if not q_raw:
        return None
    q = q_raw.lower()

    # 実データ照会（原因診断・提案メール作成・在庫数量照会など）は通常エンジンへ譲る
    if any(g in q for g in _DATA_QUERY_GUARD_WORDS):
        # ただし「見積の作り方」「操作方法」等を明示している場合はヘルプ優先
        if not any(k in q for k in ("操作方法", "操作手順", "使い方", "やり方", "手順", "マニュアル", "ヘルプ", "図解")):
            return None

    has_help_signal = any(sig in q for sig in _HELP_INTENT_SIGNALS)
    if not has_help_signal:
        # シグナルなしでも「ヘルプ」「マニュアル」「99999」単体質問など明確な単語のみ救済
        if q in ("ヘルプ", "help", "マニュアル", "使い方", "ガイド", "検索例", "できること"):
            return "chat_search_guide"
        return None

    # --- 個別トピックの優先マッチング ---
    # 1) 言葉入力＆コピペで価格変更CSV一括作成
    has_price_csv = any(k in q for k in ("価格変更", "価格登録", "加盟店価格", "ロット価格", "lotmember", "単価変更"))
    has_natural_copy = any(k in q for k in ("言葉入力", "コピペ", "丸ごと", "一括作成", "貼り付け", "貼付", "チャットで価格"))
    if has_price_csv and has_natural_copy:
        return "lot_chat"

    # 2) 保存済み見積一覧・スマレジ注文CSV出力
    if any(k in q for k in ("保存済み見積", "保存済見積", "スマレジ注文", "注文csv", "上書きアラート", "別会社上書き", "過去見積の呼")):
        return "saved_smaregi"

    # 3) 加盟店価格登録用CSV作成
    if has_price_csv or any(k in q for k in ("n/u", "新規(n)", "更新(u)", "桁ミス", "±30%")):
        return "lot_csv"

    # 4) 新規見積作成・シミュレーター（99999・カラー選択・万能Excel取込含む）
    if any(k in q for k in ("新規見積", "見積作成", "見積もり", "見積り", "見積", "シミュレーター", "99999", "カラー選択", "親品番", "万能excel", "excel取込", "エクセル取込")):
        # 「見積全般」「簡易見積の全体」など広く聞いた場合は全体マップ
        if any(k in q for k in ("全体", "全般", "一覧", "メニュー", "タブ", "構成")) and not any(k in q for k in ("新規", "99999", "カラー", "万能excel", "コピペ")):
            return "quote_overview"
        return "quote_new"

    # 5) 在庫チャット＆4つの箱の見方
    if any(k in q for k in ("在庫チャット", "4つの箱", "４つの箱", "未検品", "安全在庫", "確信度", "フリー在庫", "弥生確保", "在庫の見方", "在庫画面")):
        return "stock_chat"

    # 6) チャットで何が検索できるか・全体の使い方・ヘルプ
    if any(k in q for k in (
        "チャット", "検索", "何ができる", "なにができる", "できること", "できる事",
        "使い方", "つかいかた", "ヘルプ", "マニュアル", "ガイド", "聞き方", "コツ",
        "操作方法", "操作手順", "機能一覧", "ダッシュボード",
    )):
        return "chat_search_guide"

    return None


def _build_flow_html(steps):
    """横並びステップ図解（STEP 1 → STEP 2 → ...）のHTMLを生成"""
    parts = []
    for i, stp in enumerate(steps):
        bg = stp.get("bg", "#eff6ff")
        bd = stp.get("bd", "#3b82f6")
        tc = stp.get("tc", "#1e3a8a")
        badge = _html.escape(str(stp.get("step", f"STEP {i + 1}")))
        title = _html.escape(str(stp.get("title", "")))
        desc = _html.escape(str(stp.get("desc", "")))
        parts.append(
            f"<div style='flex:1; min-width:220px; background:{bg}; border:2px solid {bd}; "
            f"border-radius:12px; padding:16px 18px; box-sizing:border-box;'>"
            f"<div style='display:inline-block; background:{bd}; color:#ffffff; font-size:14.5px; "
            f"font-weight:800; padding:4px 12px; border-radius:999px; margin-bottom:8px;'>{badge}</div>"
            f"<div style='font-size:18.5px; font-weight:800; color:{tc}; margin-bottom:7px; line-height:1.4;'>{title}</div>"
            f"<div style='font-size:16px; color:#0f172a; line-height:1.65; font-weight:500;'>{desc}</div>"
            f"</div>"
        )
        if i < len(steps) - 1:
            parts.append(
                "<div style='display:flex; align-items:center; justify-content:center; "
                "font-size:24px; font-weight:900; color:#64748b; padding:0 4px;'>➜</div>"
            )
    return (
        "<div style='display:flex; flex-wrap:wrap; align-items:stretch; gap:10px; margin:12px 0 16px 0;'>"
        + "".join(parts)
        + "</div>"
    )


def _get_topic_spec(topic_id):
    """各操作ガイドの図解・詳細手順・Q&A・例文データを返す純粋関数"""
    if topic_id == "quote_overview":
        return {
            "title": "簡易見積＆利益シミュレーター 全体マップ",
            "badge": "🧮 簡易見積・全体構成ガイド",
            "lead": "見積書Excel作成・加盟店価格登録CSV・スマレジ注文CSV出力・特価/バイヤー提案の4業務を1画面で完結できます。",
            "steps": [
                {"step": "タブ①", "title": "📝 新規見積作成", "desc": "言葉・メール貼付・Excel取込で見積作成＆角印Excel保存", "bg": "#eff6ff", "bd": "#2563eb", "tc": "#1e3a8a"},
                {"step": "タブ②", "title": "🏷️ 加盟店価格登録CSV", "desc": "単価変更＆言葉コピペで一括CSV作成（n/u自動判定）", "bg": "#f0fdf4", "bd": "#16a34a", "tc": "#166534"},
                {"step": "タブ③", "title": "📋 保存済み・スマレジCSV", "desc": "過去見積の呼出・複製・スマレジ注文CSV出力", "bg": "#fff7ed", "bd": "#ea580c", "tc": "#9a3412"},
                {"step": "タブ④", "title": "🔥 特価・バイヤー提案", "desc": "処分品/不動在庫の特価表＆原価カット済提案Excel", "bg": "#faf5ff", "bd": "#9333ea", "tc": "#581c87"},
            ],
            "mockup_html": """
            <div style="background:#f8fafc; border:1.5px solid #cbd5e1; border-radius:12px; padding:16px 18px; margin:8px 0 14px 0;">
              <div style="font-size:18.5px; font-weight:800; color:#0f172a; margin-bottom:8px;">🖥️ 画面構成ミニ図解（🧮 簡易見積＆利益シミュレーター）</div>
              <div style="display:flex; flex-wrap:wrap; gap:6px; margin-bottom:8px;">
                <span style="background:#1e3a8a; color:#fff; padding:6px 13px; border-radius:7px; font-size:14px; font-weight:700;">① 新規見積作成・シミュレーター</span>
                <span style="background:#15803d; color:#fff; padding:6px 13px; border-radius:7px; font-size:14px; font-weight:700;">② 加盟店価格登録用CSV作成</span>
                <span style="background:#c2410c; color:#fff; padding:6px 13px; border-radius:7px; font-size:14px; font-weight:700;">③ 保存済み見積一覧・スマレジ注文CSV出力</span>
                <span style="background:#7e22ce; color:#fff; padding:6px 13px; border-radius:7px; font-size:14px; font-weight:700;">④ 特価＆バイヤー提案スタジオ</span>
              </div>
              <div style="display:grid; grid-template-columns:repeat(auto-fit, minmax(360px, 1fr)); gap:10px; font-size:16.5px; line-height:1.85;">
                <div style="background:#fff; border:1px solid #bfdbfe; border-radius:9px; padding:12px 14px;">
                  <b style="color:#1d4ed8;">📌 まず迷ったらココ</b><br>
                  ・お客様に見積書を出す → <b>タブ①</b><br>
                  ・メール/Excelをそのまま見積化 → <b>タブ①上部バー</b>
                </div>
                <div style="background:#fff; border:1px solid #bbf7d0; border-radius:9px; padding:12px 14px;">
                  <b style="color:#15803d;">📌 単価マスタを変えるなら</b><br>
                  ・特定社の下代を新規/変更登録 → <b>タブ②</b><br>
                  ・文章/コピペで一気に価格変更 → <b>タブ②上部の言葉入力バー</b>
                </div>
                <div style="background:#fff; border:1px solid #fed7aa; border-radius:9px; padding:12px 14px;">
                  <b style="color:#c2410c;">📌 受注確定・過去見積なら</b><br>
                  ・保存した見積の再編集/複製 → <b>タブ③</b><br>
                  ・スマレジへ取り込む注文CSV出力 → <b>タブ③</b>
                </div>
              </div>
            </div>
            """,
            "sections": [
                {
                    "title": "🎯 目的別：どのタブを使えばいい？",
                    "items": [
                        "**見積書（角印Excel）を作りたい** → **「📝 新規見積作成・シミュレーター」**",
                        "**スマレジの加盟店別価格（`item_class_lotmember.csv`）を新規登録・価格変更したい** → **「🏷️ 加盟店価格登録用CSV作成」**",
                        "**過去に作った見積を呼び出したい／受注になった見積からスマレジ注文CSVを出したい** → **「📋 保存済み見積一覧・スマレジ注文CSV出力」**",
                        "**処分品や3ヶ月不動在庫の特価リスト・バイヤー向け提案書Excel（原価カット済）を作りたい** → **「🔥 特価リスト＆バイヤー提案スタジオ」**",
                    ],
                },
            ],
            "examples_code": "",
            "qa": [
                ("Q. 作った見積は他の社員とも共有されますか？", "はい。保存ボタンを押すと Google ドライブへ即時共有されるため、別PCや他の担当者からも「保存済み見積一覧」で確認・複製できます。"),
                ("Q. AIチャットで調べた商品をそのまま見積画面へ送れますか？", "はい。売上や在庫を調べた結果の下にある「📝 この条件で見積作成」「🏷️ 価格登録CSVへ送る」を押すと、会社名・品番が入った状態で自動遷移します。"),
            ],
            "jump_action": {"label": "🧮 簡易見積＆利益シミュレーターを開く", "view_mode": "🧮 簡易見積＆利益シミュレーター", "quote_tab": None},
            "related_topics": ["quote_new", "lot_csv", "lot_chat", "saved_smaregi"],
            "quick_examples": [
                {"label": "📝 新規見積の詳しい手順を見る", "prompt": "新規見積作成の操作方法を詳しく教えて"},
                {"label": "🏷️ 価格変更CSVの作り方を見る", "prompt": "言葉入力とコピペで価格変更CSVを一括作成する方法を教えて"},
                {"label": "📋 スマレジ注文CSVの出し方を見る", "prompt": "保存済み見積一覧とスマレジ注文CSV出力のやり方を教えて"},
            ],
        }

    if topic_id == "quote_new":
        return {
            "title": "新規見積作成・利益シミュレーター 操作ガイド",
            "badge": "📝 新規見積作成・完全マニュアル",
            "lead": "メール/LINEの丸ごとコピペやExcel取込で手打ちゼロ！カラー選択・未登録¥99,999修正・粗利確認・角印Excel出力まで迷わず作れます。",
            "steps": [
                {"step": "STEP 1", "title": "会社＆担当者を選ぶ", "desc": "宛先会社名を選択（登録単価・ランクが自動反映）", "bg": "#eff6ff", "bd": "#2563eb", "tc": "#1e3a8a"},
                {"step": "STEP 2", "title": "明細を一括セット", "desc": "言葉・メール貼付 / 万能Excel取込 / 表へ手入力", "bg": "#ecfeff", "bd": "#0891b2", "tc": "#155e75"},
                {"step": "STEP 3", "title": "色選択 ＆ ¥99,999確認", "desc": "親品番はカラーPOPで選択。¥99,999は過去単価ガイド採用", "bg": "#fefce8", "bd": "#ca8a04", "tc": "#854d0e"},
                {"step": "STEP 4", "title": "利益確認 → 保存＆Excel", "desc": "粗利率を確認し「保存」＆「見積書Excel出力」", "bg": "#f0fdf4", "bd": "#16a34a", "tc": "#166534"},
            ],
            "mockup_html": """
            <div style="background:#f8fafc; border:1.5px solid #93c5fd; border-radius:12px; padding:16px 18px; margin:8px 0 14px 0;">
              <div style="font-size:18.5px; font-weight:800; color:#1e3a8a; margin-bottom:8px;">🖥️ 新規見積タブの画面レイアウト図解（上から順に操作するだけ）</div>
              <div style="background:#eff6ff; border:1px dashed #3b82f6; border-radius:8px; padding:12px 15px; margin-bottom:9px; font-size:16.5px; line-height:1.8;">
                <b>① 💬 言葉入力 ＆ メール/LINE丸ごとコピペバー</b>（最上部）<br>
                <span style="color:#475569;">取引先からのメール本文をそのまま貼り付け → <b>「📝 見積にセット」</b> または <b>「📦 一括在庫チェック」</b></span>
              </div>
              <div style="background:#ecfeff; border:1px dashed #06b6d4; border-radius:8px; padding:12px 15px; margin-bottom:9px; font-size:16.5px; line-height:1.8;">
                <b>② 📥 万能Excel / CSV 自動取込</b>（折り畳みバー）<br>
                <span style="color:#475569;">先方フォーマットの注文書/見積依頼Excelをドロップ → 列を自動判定（ズレていれば1クリック補正＆会社別プリセット保存）</span>
              </div>
              <div style="background:#fffbeb; border:1px solid #f59e0b; border-radius:8px; padding:12px 15px; margin-bottom:9px; font-size:16.5px; line-height:1.8;">
                <b>③ 🎨 カラー選択POP ＆ ⚠️ ¥99,999 過去単価ガイド</b>（該当行がある時だけ自動表示）<br>
                <span style="color:#92400e;">・<code>ABO-08</code> 等の親品番 → ポップアップで色と数量をチェック<br>
                ・ロット/ランク未登録の <code>¥99,999</code> → 過去見積・過去売上単価を1クリック採用</span>
              </div>
              <div style="background:#f0fdf4; border:1px solid #22c55e; border-radius:8px; padding:12px 15px; font-size:16.5px; line-height:1.8;">
                <b>④ 📊 見積明細エディタ ＆ 粗利サマリー → 💾 保存 ／ 📥 見積書Excel（角印付）</b><br>
                <span style="color:#166534;">単価・数量・掛率を微調整して粗利率を確認 → 保存しておくと「タブ③」からいつでも再編集＆スマレジ注文CSV出力可能！</span>
              </div>
            </div>
            """,
            "sections": [
                {
                    "title": "📋 詳しい操作手順",
                    "items": [
                        "**1. 宛先会社・担当者を選択**：画面上部の会社セレクトから得意先を選ぶと、その会社の「ロット単価 ＞ ランク価格」が自動適用されます（拠点違いも `会社名｜拠点名` で確認可能）。",
                        "**2. 商品明細の入力（3つの方法から選べます）**：\n  - **メール/LINE丸ごとコピペ**：上部バーに貼り付けて「📝 見積にセット（入替／追記）」を押すだけ。\n  - **万能Excel/CSV取込**：取引先の依頼Excelをそのままアップロードして自動読込。\n  - **明細表へ直接入力**：品番プルダウン（JAN・商品名検索対応）と数量を直接入力。",
                        "**3. 親品番（色違いあり）の処理**：`ABO-08 100個` や `ADS-001 50個` のように色指定のない親品番を入れると **🎨 カラー選択ポップアップ** が開きます。各色の即納在庫目安を見ながら数量を入れて確定してください（間違えて閉じても再表示バーから開けます）。",
                        "**4. 未登録 `¥99,999` の修正**：価格未登録の品番は分かりやすく `¥99,999` と表示されます。すぐ下に出る **「過去見積＆過去売上単価ガイド」** から1クリック採用するか、単価列を手入力で修正してください。",
                        "**5. 保存 ＆ Excel出力**：粗利額・粗利率を確認し、**「💾 この見積を保存」** を押してから **「📥 見積書Excelをダウンロード」** します（社外提出用Excelには原価・粗利は一切出ません）。",
                    ],
                },
            ],
            "examples_code": "# 言葉入力・メール丸ごとコピペの入力例（そのまま貼り付けOK）\n和気産業\nABO-2830A 100個\nABO-08 50個\nADS-001BK 200個 350円",
            "qa": [
                ("Q. ¥99,999 のまま見積Excelを出すとどうなりますか？", "誤った金額で見積を出さないための目印です。必ず過去単価ガイドから採用するか、正しい単価を入力してから出力してください。"),
                ("Q. 「入替」と「追記」の違いは？", "「入替」は今の明細表を消して新しくセットします。「追記」は今入っている商品の下に追加します。"),
                ("Q. 見積と合わせて在庫も確認したいときは？", "言葉入力バーの「📦 一括在庫チェック」ボタンを押すと、貼った全品番の即納在庫・未検品・次回入荷予定を一気に確認できます。"),
            ],
            "jump_action": {"label": "📝 新規見積作成タブを今すぐ開く", "view_mode": "🧮 簡易見積＆利益シミュレーター", "quote_tab": "quote"},
            "related_topics": ["quote_overview", "lot_csv", "lot_chat", "saved_smaregi"],
            "quick_examples": [
                {"label": "💬 言葉・コピペで価格変更CSVを作る手順", "prompt": "言葉入力とコピペで価格変更CSV一括作成のやり方を教えて"},
                {"label": "📋 保存済み見積からスマレジ注文CSVを出す手順", "prompt": "保存済み見積一覧からスマレジ注文CSVを出力する方法を教えて"},
                {"label": "🤖 チャットで検索できること一覧", "prompt": "このチャットで何が検索できるか教えて"},
            ],
        }

    if topic_id == "lot_csv":
        return {
            "title": "加盟店価格登録用CSV作成（item_class_lotmember.csv）ガイド",
            "badge": "🏷️ 加盟店価格登録CSV マニュアル",
            "lead": "スマレジの加盟店別ロット価格を新規登録・価格変更するためのCSVを、新規(n)/更新(u)自動判定＆桁ミス防止付きで安全に作成できます。",
            "steps": [
                {"step": "STEP 1", "title": "対象会社を選択", "desc": "加盟店を選ぶと現在の登録単価を自動照合", "bg": "#eff6ff", "bd": "#2563eb", "tc": "#1e3a8a"},
                {"step": "STEP 2", "title": "変更したい商品を追加", "desc": "言葉コピペ / Excel取込 / 一覧から追加", "bg": "#ecfeff", "bd": "#0891b2", "tc": "#155e75"},
                {"step": "STEP 3", "title": "n/u ＆ 警告チェック", "desc": "新規(n)/更新(u)・原価割れ・±30%桁ミスを自動検査", "bg": "#fefce8", "bd": "#ca8a04", "tc": "#854d0e"},
                {"step": "STEP 4", "title": "CSV出力 → スマレジ取込", "desc": "item_class_lotmember.csv をDLしてアップロード", "bg": "#f0fdf4", "bd": "#16a34a", "tc": "#166534"},
            ],
            "mockup_html": """
            <div style="background:#f8fafc; border:1.5px solid #86efac; border-radius:12px; padding:16px 18px; margin:8px 0 14px 0;">
              <div style="font-size:18.5px; font-weight:800; color:#166534; margin-bottom:8px;">🖥️ 現行単価の自動判定ルール ＆ 安全チェック図解</div>
              <div style="display:flex; flex-wrap:wrap; align-items:center; gap:6px; margin-bottom:10px; font-size:16.5px; line-height:1.8;">
                <span style="background:#dbeafe; border:1px solid #3b82f6; color:#1e3a8a; padding:4px 9px; border-radius:6px; font-weight:700;">① ロット単価（最優先）→ <b>u（更新）</b></span>
                <span style="font-weight:800; color:#64748b;">＞</span>
                <span style="background:#fef3c7; border:1px solid #f59e0b; color:#92400e; padding:4px 9px; border-radius:6px; font-weight:700;">② ランク価格（ロット未登録）→ <b>n（新規）</b></span>
                <span style="font-weight:800; color:#64748b;">＞</span>
                <span style="background:#fee2e2; border:1px solid #ef4444; color:#991b1b; padding:4px 9px; border-radius:6px; font-weight:700;">③ 99999（どこにも登録無し）→ <b>n（新規）</b></span>
              </div>
              <div style="display:grid; grid-template-columns:repeat(auto-fit, minmax(340px, 1fr)); gap:10px; font-size:16.5px; line-height:1.85;">
                <div style="background:#fef2f2; border:1px solid #fca5a5; border-radius:8px; padding:7px 9px; color:#991b1b;">
                  <b>🚨 原価割れアラート</b><br>新単価 ＜ 仕入原価 の行を赤く警告（赤字登録を防止）
                </div>
                <div style="background:#fffbeb; border:1px solid #fcd34d; border-radius:8px; padding:7px 9px; color:#92400e;">
                  <b>⚠️ ±30% 桁ミス警告</b><br>現行単価と30%以上ズレる行を自動検知（300円→3000円等の打ち間違い防止）
                </div>
                <div style="background:#f0fdf4; border:1px solid #86efac; border-radius:8px; padding:7px 9px; color:#166534;">
                  <b>🔄 会社切替で自動再判定</b><br>別の会社へ切り替えると全行の n/u と現行単価を自動で再計算
                </div>
              </div>
            </div>
            """,
            "sections": [
                {
                    "title": "📋 詳しい操作手順",
                    "items": [
                        "**1. タブ②「🏷️ 加盟店価格登録用CSV作成」を開く**：対象となる加盟店（得意先）を選択します。",
                        "**2. 登録・変更したい商品と新単価をセット**：\n  - 上部の **「💬 言葉入力 ＆ コピペで価格変更CSV一括作成」** に文章を貼る（一番ラク！）\n  - **「📥 Excel/CSV取込」** から一覧を取り込む\n  - 下のテーブルで品番・新単価・適用開始日などを直接編集する",
                        "**3. 新旧ビフォーアフターと `n / u` を確認**：\n  - すでにその会社のロット価格マスタに登録がある品番は自動で **`u`（更新）**、未登録の品番は自動で **`n`（新規）** になります。\n  - 現行単価は `ロット単価 ＞ ランク価格 ＞ 99999（登録無し）` で表示されます。",
                        "**4. 赤・黄色の安全警告を確認**：原価割れ・±30%以上の急変・単価未指定がないか確認します（問題なければそのまま続行可能）。",
                        "**5. CSVダウンロード**：**「📥 加盟店価格登録CSV（item_class_lotmember.csv）をダウンロード」** を押し、スマレジB2B管理画面へアップロードします。",
                    ],
                },
            ],
            "examples_code": "",
            "qa": [
                ("Q. ランク価格しか登録がない商品を初めてロット価格登録するときは n と u どっち？", "ロット価格マスタ上は新規登録になるため、自動で `n`（新規）がセットされます。すでにロット単価がある商品だけ `u`（更新）になります。"),
                ("Q. 現行単価が 99999 のときに ±30% 警告が出て邪魔になりませんか？", "なりません。`99999` は未登録扱いとして ±30% 警告の対象から自動で除外しています。"),
            ],
            "jump_action": {"label": "🏷️ 加盟店価格登録用CSVタブを今すぐ開く", "view_mode": "🧮 簡易見積＆利益シミュレーター", "quote_tab": "lot"},
            "related_topics": ["lot_chat", "quote_new", "saved_smaregi", "quote_overview"],
            "quick_examples": [
                {"label": "💬 言葉・コピペで価格変更CSV一括作成のコツ", "prompt": "言葉入力とコピペで価格変更CSVを一括作成する方法を教えて"},
                {"label": "📝 新規見積作成の手順を見る", "prompt": "新規見積作成のやり方を教えて"},
                {"label": "💰 単価バラつき・安売りチェックを試す", "prompt": "単価バラつき・安売りチェック"},
            ],
        }

    if topic_id == "lot_chat":
        return {
            "title": "言葉入力＆コピペで価格変更CSV一括作成 ガイド",
            "badge": "💬 言葉・コピペ価格変更CSV マニュアル",
            "lead": "「〇〇会社 ABO-2830Aを320円に変更」のように話し言葉やメールを貼るだけで、n/u自動判定＆桁ミスチェック済みの価格変更CSVを一瞬で作成します。",
            "steps": [
                {"step": "STEP 1", "title": "言葉 or メールを貼る", "desc": "会社名・品番・新単価をそのまま入力/コピペ", "bg": "#eff6ff", "bd": "#2563eb", "tc": "#1e3a8a"},
                {"step": "STEP 2", "title": "自動解析 ＆ 色選択", "desc": "親品番（ABO-08等）はカラーPOPで色ごとに確定", "bg": "#fefce8", "bd": "#ca8a04", "tc": "#854d0e"},
                {"step": "STEP 3", "title": "ビフォーアフター確認", "desc": "現行単価→新単価・n/u・原価割れ/±30%を一括確認", "bg": "#ecfeff", "bd": "#0891b2", "tc": "#155e75"},
                {"step": "STEP 4", "title": "CSVへセット＆DL", "desc": "1クリックで下の表へ反映 → CSVダウンロード", "bg": "#f0fdf4", "bd": "#16a34a", "tc": "#166534"},
            ],
            "mockup_html": """
            <div style="background:#f8fafc; border:1.5px solid #60a5fa; border-radius:12px; padding:16px 18px; margin:8px 0 14px 0;">
              <div style="font-size:18.5px; font-weight:800; color:#1e3a8a; margin-bottom:8px;">🖥️ 変換イメージ図解（貼り付けた文章 → 自動でCSV行へ変換）</div>
              <div style="display:grid; grid-template-columns:1fr auto 1.35fr; gap:8px; align-items:center; font-size:16.5px; line-height:1.85;">
                <div style="background:#fff; border:1px solid #cbd5e1; border-radius:9px; padding:12px 14px; font-family:monospace; color:#334155;">
                  和気産業<br>
                  ABO-2830A 320円<br>
                  ABO-08 450円<br>
                  ADS-001BK 280円
                </div>
                <div style="font-size:20px; font-weight:900; color:#2563eb; text-align:center;">➜</div>
                <div style="background:#f0fdf4; border:1px solid #86efac; border-radius:9px; padding:12px 14px; color:#166534;">
                  <b>✅ 自動生成プレビュー（会社：和気産業）</b><br>
                  ・<code>ABO-2830A</code>：現行 ¥300 → <b>¥320</b>［<b>u 更新</b>］<br>
                  ・<code>ABO-08</code>：🎨 カラー選択POP起動（全色一括可）<br>
                  ・<code>ADS-001BK</code>：現行 99999 → <b>¥280</b>［<b>n 新規</b>］
                </div>
              </div>
            </div>
            """,
            "sections": [
                {
                    "title": "📋 詳しい操作手順",
                    "items": [
                        "**1. タブ②「🏷️ 加盟店価格登録用CSV作成」の上部にある「💬 言葉入力＆コピペ」バーを開く**。",
                        "**2. 話し言葉やメールの箇条書きをそのまま入力・貼り付け**：\n  - 1行で書く例：`和気産業 ABO-2830Aを320円に変更`\n  - まとめて貼る例：1行目に会社名、2行目以降に `品番 新単価` を何行でも並べてOK（`円` や `¥`、カンマ付きでも自動認識）。",
                        "**3. 解析ボタンを押すと確認パネルが表示**：\n  - 色違いのある親品番（例：`ABO-08`）が含まれると **🎨 カラー選択ポップアップ** が開きます。「✅ 全色を選択」で全カラー同じ新単価に一括セットも可能です。",
                        "**4. アラート行をチェック**：\n  - **単価未指定**（金額の書き忘れ）・**原価割れ**・**±30%の桁ミス** があれば赤/黄バッジで知らせます。",
                        "**5. 「CSV作成テーブルへ反映」→「📥 CSVダウンロード」**：反映後に会社セレクトを切り替えた場合も、全行の `n / u` が新しい会社に合わせて自動再判定されます。",
                    ],
                },
            ],
            "examples_code": "# ① 1商品だけサクッと変更する例\n和気産業 ABO-2830Aを320円に変更\n\n# ② メールやExcelから複数行まとめてコピペする例\nモノタロウ\nABO-2830A 320円\nADS-001BK 280円\nABO-08 450円",
            "qa": [
                ("Q. 商品コードのハイフン抜け（ABO2830A）や全角数字でも大丈夫？", "はい、全角半角やハイフン有無を自動で正規化してマスタ照合します。"),
                ("Q. 単価を書き忘れた行が混ざっていたら？", "「単価未指定」アラートが出て安全に止まります。下の表で直接数字を入れればそのままCSV出力できます。"),
            ],
            "jump_action": {"label": "💬 価格変更CSV（言葉入力バー）を今すぐ開く", "view_mode": "🧮 簡易見積＆利益シミュレーター", "quote_tab": "lot"},
            "related_topics": ["lot_csv", "quote_new", "saved_smaregi", "quote_overview"],
            "quick_examples": [
                {"label": "🏷️ 加盟店価格登録CSVの全体ルールを見る", "prompt": "加盟店価格登録用CSV作成のやり方を教えて"},
                {"label": "📋 保存済み見積・スマレジ注文CSV出力を見る", "prompt": "保存済み見積一覧とスマレジ注文CSV出力のやり方を教えて"},
            ],
        }

    if topic_id == "saved_smaregi":
        return {
            "title": "保存済み見積一覧・スマレジ注文CSV出力 ガイド",
            "badge": "📋 保存済み見積 ＆ スマレジ注文CSV マニュアル",
            "lead": "Googleドライブ共有の保存済み見積をいつでも検索・再編集・複製でき、受注確定後はボタン1つでスマレジ注文CSV（原本order_r1完全一致）を出力できます。",
            "steps": [
                {"step": "STEP 1", "title": "保存済み見積を検索", "desc": "会社名・担当者・見積番号で対象見積を絞り込み", "bg": "#eff6ff", "bd": "#2563eb", "tc": "#1e3a8a"},
                {"step": "STEP 2", "title": "呼出・複製 or 選択", "desc": "再編集・別案件への複製・不要見積の削除が可能", "bg": "#ecfeff", "bd": "#0891b2", "tc": "#155e75"},
                {"step": "STEP 3", "title": "スマレジ注文CSV出力", "desc": "倉庫・お届け先・縦横軸オプションを自動整形してDL", "bg": "#fff7ed", "bd": "#ea580c", "tc": "#9a3412"},
                {"step": "STEP 4", "title": "スマレジ取込（上書き注意）", "desc": "注文番号の重複再利用NG！万一時はB2B画面で自動検知", "bg": "#f0fdf4", "bd": "#16a34a", "tc": "#166534"},
            ],
            "mockup_html": """
            <div style="background:#f8fafc; border:1.5px solid #fdba74; border-radius:12px; padding:16px 18px; margin:8px 0 14px 0;">
              <div style="font-size:18.5px; font-weight:800; color:#9a3412; margin-bottom:8px;">🖥️ タブ③「保存済み見積一覧・スマレジ注文CSV出力」でできること</div>
              <div style="display:grid; grid-template-columns:repeat(auto-fit, minmax(360px, 1fr)); gap:10px; font-size:16.5px; line-height:1.85;">
                <div style="background:#fff; border:1px solid #bfdbfe; border-radius:9px; padding:12px 14px;">
                  <b style="color:#1d4ed8;">📂 保存済み見積の管理</b><br>
                  ・<b>呼び出して再編集</b>：タブ①へ明細を丸ごと復元<br>
                  ・<b>複製して新規作成</b>：定番見積の使い回しに便利<br>
                  ・<b>一覧CSV保存 / 削除</b>：Driveへ自動同期
                </div>
                <div style="background:#fff7ed; border:1px solid #fdba74; border-radius:9px; padding:12px 14px;">
                  <b style="color:#c2410c;">📤 スマレジ注文CSV出力</b><br>
                  ・<code>order_r</code> マスタの縦横軸選択肢を自動出力<br>
                  ・グループ番号／カナ／日本時間(JST)を自動セット<br>
                  ・見積からそのまま注文CSVへ変換
                </div>
                <div style="background:#fef2f2; border:1px solid #fca5a5; border-radius:9px; padding:12px 14px;">
                  <b style="color:#b91c1c;">🚨 注文番号の重複・別会社上書きガード</b><br>
                  ・既存注文番号を誤って再利用して別会社へ上書きした場合、<b>⚡ 楽楽B2B画面</b> に赤枠アラートで元データを自動退避＆表示します
                </div>
              </div>
            </div>
            """,
            "sections": [
                {
                    "title": "📋 詳しい操作手順",
                    "items": [
                        "**1. タブ③「📋 保存済み見積一覧・スマレジ注文CSV出力」を開く**：保存されている見積件数がタブ名に表示されます。",
                        "**2. 対象の見積を探す**：会社名・担当者名・見積番号などで絞り込みます（全員が保存した見積が Google ドライブ経由でリアルタイム共有されます）。",
                        "**3. 見積を再編集・使い回ししたい場合**：対象の見積を選んで **「📝 タブ①へ呼び出す」** を押すと、明細・宛先・単価がすべて新規見積フォームに復元されます。",
                        "**4. 受注確定 → スマレジ注文CSVを出力する場合**：\n  - 対象の見積を選択し、出荷倉庫・お届け先・注文番号（自動採番）を確認します。\n  - **「📥 スマレジ注文CSVをダウンロード」** を押すと、横軸・縦軸オプションや注文者カナ・日本時間（JST）が原本フォーマット完全一致で生成されます。",
                        "**5. ⚠️ スマレジ取込時の重要注意**：\n  - 過去に使った **EC注文番号（AR列）** を別会社の注文で使い回すとスマレジ側が警告なしで上書きしてしまいます。\n  - 万が一発生した場合でも、**「⚡ 楽楽B2B：リアルタイム受注＆見込み速報」** 画面に **別会社上書きアラート（上書き前 vs 上書き後の比較カード）** が自動表示され、元データが退避されます。",
                    ],
                },
            ],
            "examples_code": "",
            "qa": [
                ("Q. 見積を保存したのに一覧に見つかりません", "画面上部の検索フィルタ（会社名・担当者名）がかかっていないか確認し、必要なら「🔄 最新再読込」を押してください。"),
                ("Q. 複数色やオプション付き商品（AKS-101 / AIC-03BE 等）もスマレジCSVでエラーになりませんか？", "はい。`order_r（マスター）.xlsx` の `select` シートから横軸・縦軸選択肢を自動出力する対応済みのため、そのまま取り込めます。"),
                ("Q. B2B画面に「別会社上書きアラート」が出たらどうすればいい？", "赤枠カード内の「上書き前（退避データ）」と「上書き後」を見比べてスマレジ側を修正し、対応が終わったら「✅ 対応済み（アラートを消す）」ボタンを押して消込してください。"),
            ],
            "jump_action": {"label": "📋 保存済み見積・スマレジCSV画面を開く", "view_mode": "🧮 簡易見積＆利益シミュレーター", "quote_tab": None},
            "related_topics": ["quote_new", "lot_csv", "lot_chat", "quote_overview"],
            "quick_examples": [
                {"label": "📝 新規見積作成の手順を見る", "prompt": "新規見積作成の操作方法を教えて"},
                {"label": "🏷️ 価格変更CSVの作り方を見る", "prompt": "加盟店価格登録用CSV作成のやり方を教えて"},
                {"label": "🤖 チャットで検索できること全集を見る", "prompt": "このチャットで何が検索できるか教えて"},
            ],
        }

    if topic_id == "stock_chat":
        return {
            "title": "在庫チャット ＆ 4つの箱の見方ガイド",
            "badge": "🏭 在庫即答カード マニュアル",
            "lead": "品番・商品名の一部・JANコード・希望数量を打つだけで、ロジザード在庫×スマレジ注文×弥生確保×未検品を5秒で即答します。",
            "steps": [
                {"step": "STEP 1", "title": "品番・商品名・数量を入力", "desc": "例：2830 500個いける？ / ダンボールストッカーの在庫", "bg": "#eff6ff", "bd": "#2563eb", "tc": "#1e3a8a"},
                {"step": "STEP 2", "title": "上段4箱で内訳を確認", "desc": "ロジ在庫・スマレジ注文・弥生確保・未検品を独立表示", "bg": "#ecfeff", "bd": "#0891b2", "tc": "#155e75"},
                {"step": "STEP 3", "title": "下段2箱で即納可否を判断", "desc": "フリー在庫・未検品込みフリー・安全在庫・次回入荷日", "bg": "#fefce8", "bd": "#ca8a04", "tc": "#854d0e"},
                {"step": "STEP 4", "title": "返信文コピー or 見積転送", "desc": "社外秘マスク済みの回答文や確保明細POPを1クリック", "bg": "#f0fdf4", "bd": "#16a34a", "tc": "#166534"},
            ],
            "mockup_html": """
            <div style="background:#f8fafc; border:1.5px solid #6ee7b7; border-radius:12px; padding:16px 18px; margin:8px 0 14px 0;">
              <div style="font-size:18.5px; font-weight:800; color:#065f46; margin-bottom:8px;">🖥️ 在庫即答カード「上段4箱 ＋ 下段2箱」の見方図解</div>
              <div style="display:grid; grid-template-columns:repeat(auto-fit, minmax(210px, 1fr)); gap:6px; margin-bottom:10px; font-size:16px; line-height:1.7;">
                <div style="background:#eff6ff; border:1px solid #93c5fd; border-radius:9px; padding:11px 13px;">
                  <b style="color:#1e3a8a;">① 🏭 ロジザード在庫</b><br>朝基準の出荷可能数（青山／名古屋別）
                </div>
                <div style="background:#fff7ed; border:1px solid #fdba74; border-radius:9px; padding:11px 13px;">
                  <b style="color:#c2410c;">② 🛒 スマレジ注文数</b><br>朝以降に動いた当日出荷済＋発送待ち数
                </div>
                <div style="background:#fef2f2; border:1px solid #fca5a5; border-radius:9px; padding:11px 13px;">
                  <b style="color:#b91c1c;">③ 🔒 弥生確保数</b><br>数字クリックで<b>誰の確保かPOP表示！</b>
                </div>
                <div style="background:#faf5ff; border:1px solid #d8b4fe; border-radius:9px; padding:11px 13px;">
                  <b style="color:#7e22ce;">④ 🔍 未検品在庫</b><br>入庫済だが検品待ちの在庫数
                </div>
              </div>
              <div style="display:grid; grid-template-columns:repeat(auto-fit, minmax(420px, 1fr)); gap:10px; font-size:16.5px; line-height:1.85;">
                <div style="background:#f0fdf4; border:1.5px solid #22c55e; border-radius:9px; padding:12px 14px;">
                  <b style="color:#15803d;">✅ フリー在庫数（今すぐ出荷できる目安）</b><br>
                  計算式：<code>ロジ在庫 − スマレジ差引 − 弥生確保</code><br>
                  ※<b>未検品込みフリー</b> vs <b>安全在庫</b> で安全在庫割れを自動警告！
                </div>
                <div style="background:#f0f9ff; border:1.5px solid #38bdf8; border-radius:9px; padding:12px 14px;">
                  <b style="color:#0369a1;">🚢 次回入荷予定</b><br>
                  入荷予定個数・予定日・入荷込み合計を表示。不足時は分納案や即納代替品も自動提案！
                </div>
              </div>
            </div>
            """,
            "sections": [
                {
                    "title": "📋 便利な使い方テクニック",
                    "items": [
                        "**うろ覚え品番・日本語商品名・JANどれでもOK**：`2830 500個いける？`、`08PKある？`、`ダンボールストッカーの在庫数`、`4962644664603` のようにそのまま打てます。",
                        "**「誰の確保か」を1クリック確認**：カード内の **「③ 弥生確保数」** または下の一覧表の赤字リンクをクリックすると、得意先・担当者・倉庫別の確保明細ポップアップが開きます。",
                        "**色違いを1タップ切替**：同じシリーズの別カラーがボタンで並ぶため、欠品時に「白ならあるか？」を1秒で確認できます。",
                        "**社名も一緒に聞くと単価＆JANも即答**：`和気産業 ABO-2830A 300個いける？` と聞くと、在庫に加えて御社確定単価・JANを表示し、1タップで見積画面へ転送できます。",
                        "**外出先スマホ専用モード**：URL末尾に `?view=stock&mobile=1` を付けてブックマークすると、スマホ最適化の5秒即答在庫モードで直接開きます。",
                    ],
                },
            ],
            "examples_code": "2830 500個いける？\nダンボールストッカーの在庫数\n和気産業 ABO-2830A 300個ある？\n4962644664603 の在庫と詳細\n確保一覧を出して",
            "qa": [
                ("Q. 「⚠️ 重複注意」と出たのはどういう意味？", "同じ得意先×品番が「弥生確保」と「スマレジ未出荷」の両方に存在するため、二重引きになっている可能性を知らせています（売り越し防止のため安全側で計算しています）。"),
                ("Q. 鮮度バッジの確信度A/B/Cとは？", "ロジザード・B2B・確保・発注表の更新日時から鮮度を自動判定しています。データが古い（確信度C）ときは誤回答防止のため「🟢即納OK」を自動ロックします。"),
            ],
            "jump_action": {"label": "🏭 在庫・確保数＆発注検討アラート画面を開く", "view_mode": "🏭 在庫・確保数＆発注検討アラート", "quote_tab": None},
            "related_topics": ["chat_search_guide", "quote_new", "saved_smaregi"],
            "quick_examples": [
                {"label": "📦 防災トイレの在庫数を見る", "prompt": "防災トイレの在庫数"},
                {"label": "🔒 現在の確保一覧を見る", "prompt": "確保一覧を出して"},
                {"label": "🚨 確保割れ・要発注アラート一覧", "prompt": "在庫・確保割れしている商品"},
            ],
        }

    # デフォルト：chat_search_guide（🤖 このチャットで検索できること全集）
    return {
        "title": "AIチャットで検索できること全集（図解＆例文ガイド）",
        "badge": "🤖 AIチャット 完全活用ガイド",
        "lead": "売上・在庫・登録単価・原因診断・提案メール作成・操作マニュアルまで、話し言葉でそのまま聞いて1画面で解決できます（完全無料・社外送信ゼロ）。",
        "steps": [
            {"step": "① 在庫・確保", "title": "🏭 在庫・大口・JAN", "desc": "品番/商品名/JAN＋数量で4箱即答＆誰の確保かPOP", "bg": "#ecfdf5", "bd": "#10b981", "tc": "#065f46"},
            {"step": "② 売上・増減", "title": "📊 集計・条件抽出", "desc": "会社別・商品別・前年比・100個以下・粗利率35%以下", "bg": "#eff6ff", "bd": "#2563eb", "tc": "#1e3a8a"},
            {"step": "③ 営業診断", "title": "🔥 原因・商談・安売り", "desc": "売上減少の原因と対策・商談1分ブリーフ・ついで買い", "bg": "#fff7ed", "bd": "#ea580c", "tc": "#9a3412"},
            {"step": "④ 作成・操作", "title": "📝 メール・見積ガイド", "desc": "社外安全メール自動作成＆見積/CSV操作の図解ガイド", "bg": "#faf5ff", "bd": "#9333ea", "tc": "#581c87"},
        ],
        "mockup_html": """
        <div style="background:#f8fafc; border:1.5px solid #93c5fd; border-radius:12px; padding:16px 18px; margin:8px 0 14px 0;">
          <div style="font-size:18.5px; font-weight:800; color:#0f172a; margin-bottom:8px;">🖥️ このチャットで聞ける早見マップ（全4カテゴリ）</div>
          <div style="display:grid; grid-template-columns:repeat(auto-fit, minmax(420px, 1fr)); gap:10px; font-size:16.5px; line-height:1.85;">
            <div style="background:#fff; border:1px solid #a7f3d0; border-radius:9px; padding:12px 14px;">
              <b style="color:#047857;">🏭 ① 在庫・確保・入荷・JAN</b><br>
              ・<code>2830 500個いける？</code>（うろ覚えOK）<br>
              ・<code>ダンボールストッカーの在庫数</code><br>
              ・<code>4962644664603 の在庫と詳細</code><br>
              ・<code>確保一覧を出して</code> ／ <code>在庫・確保割れしている商品</code>
            </div>
            <div style="background:#fff; border:1px solid #bfdbfe; border-radius:9px; padding:12px 14px;">
              <b style="color:#1d4ed8;">📊 ② 売上・ランキング・条件絞り</b><br>
              ・<code>和気産業の今年度の売上と前年比</code><br>
              ・<code>ここ1年で上がった・下がった商品比較</code><br>
              ・<code>今期100個しか売れてない商品</code><br>
              ・<code>粗利率35%以下の商品を出して</code>
            </div>
            <div style="background:#fff; border:1px solid #fed7aa; border-radius:9px; padding:12px 14px;">
              <b style="color:#c2410c;">🔥 ③ 原因診断・商談準備・エース分析</b><br>
              ・<code>和気産業の売上が落ちてる理由と対策</code><br>
              ・<code>和気産業の商談準備</code>（1分ブリーフ）<br>
              ・<code>単価バラつき・安売りチェック</code><br>
              ・<code>一緒に売れる商品（ついで買い）</code> ／ <code>来月売れる商品</code>
            </div>
            <div style="background:#fff; border:1px solid #e9d5ff; border-radius:9px; padding:12px 14px;">
              <b style="color:#7e22ce;">📝 ④ 登録単価・メール・操作ヘルプ</b><br>
              ・<code>和気産業の単価いくら？</code>（登録価格＆値上げ試算）<br>
              ・<code>和気産業におすすめの提案メールを作って</code><br>
              ・<code>見積の操作方法教えて</code> ／ <code>価格変更CSVの作り方</code><br>
              ・<code>スマレジ注文CSVの出し方</code>
            </div>
          </div>
        </div>
        """,
        "sections": [
            {
                "title": "💡 検索がもっと便利になる3つのコツ",
                "items": [
                    "**コツ①：連続で深掘りできる（「🔗 今の結果を深掘り」ON）** — 例：「防災トイレの売上」を調べたあと、続けて **`1位の商品の在庫ある？`** や **`ここ1年で上がったところと下がったところ`** と聞くと、前の条件を自動引き継ぎします。",
                    "**コツ②：結果からそのまま業務画面へ直結** — 調べた結果の下にある **`📝 この条件で見積作成`**・**`🏷️ 価格登録CSVへ送る`**・**`📦 発注検討表`** ボタンで、会社名や品番を引き継いで移動できます。",
                    "**コツ③：表の会社名・品番はクリックできる** — 結果テーブルの会社名をクリックするとその場に「取引先詳細カルテ」、品番をクリックすると「品番詳細・在庫」が展開します。",
                ],
            },
            {
                "title": "📅 指定できる期間ワードの例",
                "items": [
                    "`今月` / `先月` / `2026年11月` / `10月〜12月` / `今期（当期累計）` / `前期` / `ここ1年` / `ここ半年` / `ここ3ヶ月` / `全期間`",
                ],
            },
        ],
        "examples_code": "",
        "qa": [
            ("Q. 会社名や商品名を正確に覚えていないときは？", "略称・ひらがな・カタカナの表記ゆれ（例：`ダンボール`⇔`段ボール`）や、品番の数字だけ（例：`2830`）でもあいまい検索で自動補完します。"),
            ("Q. 検索した内容は社外のAIに送信されますか？", "いいえ。すべて社内データとPythonロジックのみで計算しているため、社外送信ゼロ・API料金完全無料です。"),
        ],
        "jump_action": {"label": "📖 全画面操作マニュアル＆更新履歴を見る", "view_mode": "📖 操作マニュアル・更新履歴", "quote_tab": None},
        "related_topics": ["quote_overview", "quote_new", "lot_csv", "lot_chat", "saved_smaregi", "stock_chat"],
        "quick_examples": [
            {"label": "📝 新規見積の操作方法を見る", "prompt": "新規見積作成の操作方法を詳しく教えて"},
            {"label": "🏷️ 価格変更CSVの作り方を見る", "prompt": "言葉入力とコピペで価格変更CSVを一括作成する方法を教えて"},
            {"label": "📋 スマレジ注文CSVの出し方を見る", "prompt": "保存済み見積一覧とスマレジ注文CSV出力のやり方を教えて"},
            {"label": "🔍 売上減少の原因診断を試す", "prompt": "和気産業の売上が落ちてる理由と対策を教えて"},
            {"label": "📦 防災トイレの在庫数を見る", "prompt": "防災トイレの在庫数"},
            {"label": "💰 単価バラつき・安売りチェック", "prompt": "単価バラつき・安売りチェック"},
        ],
    }


def build_help_guide_result(topic_id, raw_query=""):
    """
    AI営業アシスタントの履歴・描画パイプラインと完全互換のヘルプ結果辞書を返す純粋関数。
    """
    tid = topic_id if topic_id in HELP_TOPIC_LABEL_MAP else "chat_search_guide"
    spec = _get_topic_spec(tid)
    flow_html = _build_flow_html(spec.get("steps") or [])

    summary_lines = [f"### {spec['title']}", spec.get("lead", "")]
    for sec in (spec.get("sections") or []):
        summary_lines.append(f"\n#### {sec['title']}")
        for it in (sec.get("items") or []):
            summary_lines.append(f"- {it}")

    return {
        "is_help_guide": True,
        "help_topic_id": tid,
        "title": spec["title"],
        "help_spec": spec,
        "help_flow_html": flow_html,
        "summary_md": "\n".join(summary_lines),
        "kpis": [],
        "insights": [],
        "df": pd.DataFrame(),
        "tabs": [],
        "draft_text": "",
        "notebook_md": "\n".join(summary_lines),
        "raw_query": str(raw_query or ""),
    }


def _format_mockup_html_readable(raw_html):
    """
    mockup_html 内の <code> タグが Streamlit 標準CSSで極小表示されるのを防ぐため、
    インラインスタイル直接指定の大きめ太字 <span>（17px）へ変換し、行頭インデントも除去する。
    """
    s = str(raw_html or "").strip()
    if not s:
        return ""
    s = re.sub(
        r"<code>(.*?)</code>",
        r"<span style='display:inline-block; font-size:17px; font-weight:800; color:#0f172a; "
        r"background:#e2e8f0; padding:3px 9px; border-radius:6px; margin:2px 2px; line-height:1.45;'>\1</span>",
        s,
        flags=re.DOTALL,
    )
    # 複数行インデントによるCommonMark誤解釈を防止
    s = re.sub(r"\r?\n\s*", "", s)
    return f"<div class='ai-hg-wrap' style='font-size:17px; line-height:1.85; color:#0f172a;'>{s}</div>"


def render_help_guide_panel(res, act_idx=0):
    """📖 図解付き操作ヘルプ＆検索ガイドを1画面で見やすく描画する"""
    tid = str(res.get("help_topic_id") or "chat_search_guide")
    # 常に最新のデザイン定義を使用（古いセッション履歴キャッシュの縮小HTMLを再利用しない）
    spec = _get_topic_spec(tid)
    flow_html = _build_flow_html(spec.get("steps") or [])

    # 1) 上部：全7テーマの1クリック切替バー（知りたい操作へすぐ移動）
    st.caption("📚 知りたい操作ガイドを1クリックで切替：")
    _top_r1 = HELP_TOPIC_ORDER[:4]
    _top_r2 = HELP_TOPIC_ORDER[4:]
    _cols_r1 = st.columns(len(_top_r1))
    for i, (t_key, t_lbl) in enumerate(_top_r1):
        with _cols_r1[i]:
            if st.button(
                t_lbl,
                key=f"ai_help_tab_{act_idx}_{t_key}",
                type="primary" if t_key == tid else "secondary",
                use_container_width=True,
            ):
                if t_key != tid:
                    st.session_state["_ai_pending_prompt"] = f"{t_lbl}の操作方法を教えて"
                    st.session_state["_ai_pending_help_topic"] = t_key
                    st.session_state["_ai_pending_fresh"] = True
                    st.rerun()
    if _top_r2:
        _cols_r2 = st.columns(len(_top_r2) + 1)
        for i, (t_key, t_lbl) in enumerate(_top_r2):
            with _cols_r2[i]:
                if st.button(
                    t_lbl,
                    key=f"ai_help_tab_{act_idx}_{t_key}",
                    type="primary" if t_key == tid else "secondary",
                    use_container_width=True,
                ):
                    if t_key != tid:
                        st.session_state["_ai_pending_prompt"] = f"{t_lbl}の操作方法を教えて"
                        st.session_state["_ai_pending_help_topic"] = t_key
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()

    # 図解カード・早見マップ・コード文字を大きくクッキリ見やすくする専用スタイル（Streamlit標準のcode縮小を完全上書き）
    st.markdown(
        "<style>"
        ".ai-hg-wrap { font-size: 16.5px !important; color: #0f172a !important; }"
        ".ai-hg-wrap b { font-size: 17.5px !important; }"
        ".ai-hg-wrap code { font-size: 16px !important; background: #e2e8f0 !important; color: #0f172a !important; padding: 3px 8px !important; border-radius: 5px !important; font-weight: 700 !important; display: inline-block !important; margin: 2px 0 !important; }"
        "</style>",
        unsafe_allow_html=True,
    )

    # 2) ヘッダーバナー ＋ 対象画面へ直通ボタン
    h_c1, h_c2 = st.columns([3.4, 1.5])
    with h_c1:
        st.markdown(
            f"<div style='background:linear-gradient(90deg,#1e3a8a,#0369a1); color:#fff; "
            f"border-radius:12px; padding:18px 22px; margin:6px 0 12px 0;'>"
            f"<div style='font-size:14.5px; font-weight:700; color:#bae6fd;'>{_html.escape(spec.get('badge', '📖 操作ガイド'))}</div>"
            f"<div style='font-size:23px; font-weight:800; margin-top:4px; line-height:1.35;'>{_html.escape(spec.get('title', ''))}</div>"
            f"<div style='font-size:16.5px; color:#e0f2fe; margin-top:6px; line-height:1.6;'>{_html.escape(spec.get('lead', ''))}</div>"
            f"</div>",
            unsafe_allow_html=True,
        )
    with h_c2:
        jmp = spec.get("jump_action")
        if isinstance(jmp, dict) and jmp.get("view_mode"):
            st.write("")
            if st.button(jmp["label"], type="primary", use_container_width=True, key=f"ai_help_jump_{act_idx}_{tid}"):
                if jmp.get("quote_tab"):
                    st.session_state["_ai_transfer_to_quote"] = {
                        "tab": jmp["quote_tab"],
                        "company": "",
                        "items": [],
                    }
                st.session_state["active_view_mode"] = jmp["view_mode"]
                st.rerun()

    # 3) 色分けステップ図解（STEP 1 ➜ STEP 2 ➜ ...）
    st.markdown(flow_html, unsafe_allow_html=True)

    # 4) 画面イメージ＆仕組みのミニ図解HTML（<code>を17px太字spanへ変換＋インデント除去）
    if spec.get("mockup_html"):
        st.markdown(_format_mockup_html_readable(spec["mockup_html"]), unsafe_allow_html=True)

    # 5) 詳しい手順 ＆ コピペ入力例
    for sec in (spec.get("sections") or []):
        st.markdown(f"##### {sec['title']}")
        st.markdown("\n".join(f"- {it}" for it in (sec.get("items") or [])))

    if spec.get("examples_code"):
        st.markdown("##### 📋 そのままコピペして使える入力例")
        st.code(spec["examples_code"], language="text")

    # 6) よくあるつまずき Q&A
    qa_list = spec.get("qa") or []
    if qa_list:
        with st.expander(f"❓ よくある質問・つまずき対策（{len(qa_list)}件）", expanded=True):
            for q_txt, a_txt in qa_list:
                st.markdown(
                    f"<div style='background:#fffbeb; border-left:4px solid #f59e0b; border-radius:8px; "
                    f"padding:13px 16px; margin-bottom:9px; font-size:16.5px; line-height:1.7;'>"
                    f"<div style='font-weight:800; color:#92400e;'>{_html.escape(q_txt)}</div>"
                    f"<div style='color:#0f172a; margin-top:5px;'>A. {_html.escape(a_txt)}</div>"
                    f"</div>",
                    unsafe_allow_html=True,
                )

    # 7) ワンクリックで試せる例文／関連ガイドボタン
    q_ex = spec.get("quick_examples") or []
    if q_ex:
        st.markdown("##### 🚀 ワンクリックで試す・関連ガイドを見る")
        cols_ex = st.columns(min(len(q_ex), 3))
        for ei, ex_item in enumerate(q_ex):
            with cols_ex[ei % len(cols_ex)]:
                if st.button(ex_item["label"], key=f"ai_help_ex_{act_idx}_{tid}_{ei}", use_container_width=True):
                    st.session_state["_ai_pending_prompt"] = ex_item["prompt"]
                    st.session_state["_ai_pending_fresh"] = True
                    st.rerun()
