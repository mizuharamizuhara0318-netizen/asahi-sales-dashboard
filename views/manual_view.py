# -*- coding: utf-8 -*-
"""操作マニュアル・全画面早見表・バージョン更新履歴モジュール

今後のバージョンアップ時は、以下の3箇所を更新するだけで
ダッシュボード内マニュアル・ダウンロード用ファイル・更新履歴が一括で最新化されます。
  1. 本ファイルの MANUAL_VERSION / MANUAL_UPDATED_AT / CHANGELOG_ENTRIES（先頭に追記）
  2. プロジェクト直下の 営業スタッフ用_操作マニュアル.html（リッチ検索・印刷版）
  3. プロジェクト直下の MANUAL.md（スマホ・テキスト版）
"""

import html as _html
import os
import re

import streamlit as st
import streamlit.components.v1 as components


MANUAL_VIEW_NAME = "📖 操作マニュアル・更新履歴"
MANUAL_VERSION = "v3.2"
MANUAL_UPDATED_AT = "2026-12-22"
MANUAL_HTML_FILENAME = "営業スタッフ用_操作マニュアル.html"
MANUAL_MD_FILENAME = "MANUAL.md"


# ========================================================
# ★ バージョン別 更新履歴（新しいバージョンを先頭に追加）
# ========================================================
CHANGELOG_ENTRIES = [
    {
        "version": "v3.2",
        "date": "2026-12-22",
        "title": "AIチャットモード(β)・万能Excel見積取込・発注検討表統合＆Drive保存保護・高速化・メニュー整理",
        "target_views": [
            "🤖 AI営業アシスタント（チャット抽出）",
            "🧮 簡易見積＆利益シミュレーター",
            "📦 発注検討表",
            "📖 操作マニュアル・更新履歴",
        ],
        "highlights": [
            "AI営業アシスタントに「💬 チャットモード（LINE/ChatGPT風・β）」を追加（従来の分析コックピットと1クリック切替）。売上減少の原因診断（数量要因 vs 単価要因）＆挽回策、社外安全メール自動作成、オープン営業相談、JANコード直接検索、業務画面ワンクリック直結に対応。",
            "簡易見積タブに「📥 万能Excel/CSV自動取込」を追加（表紙・ヘッダーズレ・形式バラバラでも自動列判定＋画面上で1クリック列補正＋会社別プリセットのGoogleドライブ全員共有）。",
            "order_r（マスター）.xlsx の item / select 両シート（JAN 1,363件・12桁JAN対応）を確実読込し、見積表・価格変更CSV・AI検索すべてでJAN照会が可能に。",
            "「📦 発注検討表」をダッシュボードへ統合。表内の「決定事項・発注日・1課/2課発注点・入荷予定日」を直接編集し、Googleドライブへ全員共有保存（保存失敗時の赤警告・未保存データ保護・簡易見積＆会議シートの空上書き防止ガードも完備）。",
            "Rust製 python-calamine 最優先化・Parquet二重読込解消・発注検討表HTMLキャッシュで読み込みを大幅に高速化し、不要となった「次回値上げ・価格改定シミュレーター」を削除してメニューを整理。",
        ],
    },
    {
        "version": "v3.1",
        "date": "2026-12-16",
        "title": "チャットデータ作成・5秒即答在庫チャット・バイヤー提案強化・操作マニュアル導入",
        "target_views": [
            "🤖 AI営業アシスタント（チャット抽出）",
            "🧮 簡易見積＆利益シミュレーター",
            "🏭 在庫・確保数＆発注検討アラート",
            "📖 操作マニュアル・更新履歴",
        ],
        "highlights": [
            "新規見積タブに「メール／LINE丸ごとコピペ一括見積＆一括在庫チェック」を追加（カラー選択ポップアップ・未登録¥99,999の過去単価ガイド付）。",
            "加盟店価格登録CSV（item_class_lotmember.csv）の言葉入力に対応（新規n/更新u自動判定・原価割れ/±30%桁ミス警告）。",
            "特価リスト（処分品＆3ヶ月不動在庫・新商品自動保護）とバイヤー提出用「商品提案リストExcel（原価自動カット・複数カテゴリ一括＆あいまい検索）」を新設。",
            "外出先スマホ直通（?view=stock&mobile=1）の「5秒即答 在庫チャット」＆疑似リアルタイム在庫・4ソース鮮度ガード（確信度A/B/C）を導入。",
            "ダッシュボード内に検索・逆引き・全画面早見表・更新履歴を備えた操作マニュアル画面のベースを導入。",
        ],
    },
    {
        "version": "v3.0",
        "date": "2026-12-11",
        "title": "AI営業アシスタント（完全無料・社外送信ゼロ）＆ 商品提案ダッシュボード刷新",
        "target_views": [
            "🤖 AI営業アシスタント（チャット抽出）",
            "💡 商品提案・進捗管理",
        ],
        "highlights": [
            "話し言葉で売上・増減・在庫・単価を即答する「AI営業アシスタント」を新設（会話の引き継ぎ・クリックで開く得意先/品番360°攻略カルテ対応）。",
            "営業エース4大分析（商談1分ブリーフ／単価バラつき・安売り検知／ついで買いクロスセル／季節先取りヒット予告）と社内・社外PowerPoint/Excel自動出力を搭載。",
            "商品提案・進捗管理ダッシュボードを厳密フィルタ・高速化・1ページ原本プレビュー対応に刷新。",
        ],
    },
    {
        "version": "v2.5",
        "date": "2026-12-10",
        "title": "全画面モジュール分離・高速化 ＆ 楽楽B2B・Amazon過去月カレンダー改善",
        "target_views": [
            "⚡ 楽楽B2B：リアルタイム受注＆見込み速報 (API)",
            "📦 Amazon注文・FBA出荷実績（SP-API）",
            "🏷️ ランク価格マスタ一覧",
        ],
        "highlights": [
            "全20画面を専用モジュール（views/）へ分離し、起動・画面切替の体感速度と保守性を大幅に向上。",
            "楽楽B2Bリアルタイム受注の過去受注→当月出荷遡りスキャンを強化（180日深掘りオプション追加）。",
            "Amazon注文・FBA出荷実績で過去月セラー売上CSVをカレンダーから自動検出できるよう改善。",
        ],
    },
    {
        "version": "v2.4",
        "date": "2026-12-09",
        "title": "商品別売上ランキング「導入社数クリック内訳」＆ 安全運用基盤整備",
        "target_views": [
            "📦 商品別売上ランキング",
            "🏛️ 営業会議ダッシュボード（統合版）",
        ],
        "highlights": [
            "商品別売上ランキング（商品コード別・全取引先合算）の導入社数クリックで、導入会社名・担当者・販売数・売上・構成比ポップアップ＆Excel出力に対応。",
            "自動テスト（ダミーデータ専用）と二重バックアップ運用基盤を整備。",
        ],
    },
]


# ========================================================
# ★ 全画面メニュー早見表（画面追加・変更時はここを更新）
# ========================================================
ALL_SCREEN_GUIDE = [
    {
        "カテゴリ": "🏛️ 営業会議",
        "画面名": "🏛️ 営業会議ダッシュボード（統合版）",
        "主な用途": "全社・担当者別の月次／通期売上、達成率、前年比較、会議用PowerPoint・比較シートExcelの一括作成。",
        "主な利用者": "管理職・営業全員",
        "ポイント": "スマイルキッズ自社拠点除外済み。会議資料はこの1画面で完結。",
    },
    {
        "カテゴリ": "🤖 AIアシスタント",
        "画面名": "🤖 AI営業アシスタント（チャット抽出）",
        "主な用途": "LINE/ChatGPT風チャットモード(β)での原因診断・社外安全メール自動作成・オープン営業相談・JAN直接検索、外出先5秒即答在庫チャット、4大分析＆パワポ/Excel出力。",
        "主な利用者": "営業全員（スマホ対応）",
        "ポイント": "完全無料・社外送信ゼロ。チャット⇔分析コックピット1クリック切替、URL末尾 ?view=stock&mobile=1 でスマホ在庫チャット直通。",
    },
    {
        "カテゴリ": "📊 売上分析",
        "画面名": "🏢 得意先別ランキング",
        "主な用途": "指定期間の得意先別売上・粗利・構成比ランキングを確認（社名クリックで詳細内訳）。",
        "主な利用者": "営業全員",
        "ポイント": "サイドバーで「マイ担当者」を選ぶと自分の担当先で初期絞り込み可能。",
    },
    {
        "カテゴリ": "📊 売上分析",
        "画面名": "📦 商品別売上ランキング",
        "主な用途": "商品コード別の売上・販売数・粗利・導入社数ランキングを確認。",
        "主な利用者": "営業全員・企画",
        "ポイント": "品番クリックで在庫詳細、導入社数クリックで導入会社一覧ポップアップ＆Excel保存。",
    },
    {
        "カテゴリ": "📊 売上分析",
        "画面名": "👤 担当者別 売上＆目標達成分析",
        "主な用途": "担当者別の売上・粗利・月次目標達成率・通期進捗率を一覧確認。",
        "主な利用者": "管理職・営業全員",
        "ポイント": "今期目標.xlsx と連動して達成率を自動算出。",
    },
    {
        "カテゴリ": "📊 売上分析",
        "画面名": "✨ 新商品売上分析（直近1年）",
        "主な用途": "直近1年間に初登場した新商品の立ち上がり売上・導入社数を追跡。",
        "主な利用者": "営業全員・企画",
        "ポイント": "初回売上日から自動で新商品を抽出。",
    },
    {
        "カテゴリ": "📊 売上分析",
        "画面名": "📈 商品別 前年実績比較",
        "主な用途": "商品ごとの今年 vs 昨年の売上・数量・増減率を比較分析。",
        "主な利用者": "営業全員・企画",
        "ポイント": "伸びた品番・落ちた品番の早期発見に活用。",
    },
    {
        "カテゴリ": "📊 売上分析",
        "画面名": "📊 得意先別 前年実績比較",
        "主な用途": "得意先ごとの今年 vs 昨年の売上推移・増減額を比較分析。",
        "主な利用者": "営業全員",
        "ポイント": "離脱予兆のある取引先の洗い出しに便利。",
    },
    {
        "カテゴリ": "⚡ B2B・在庫・Amazon・楽天",
        "画面名": "⚡ 楽楽B2B：リアルタイム受注＆見込み速報 (API)",
        "主な用途": "スマレジEC・B2B APIから当月の出荷済売上・未出荷受注残・見込み売上をリアルタイム確認。",
        "主な利用者": "営業全員・事務",
        "ポイント": "長期予約出荷漏れ確認用の「180日深掘り」チェックに対応。",
    },
    {
        "カテゴリ": "⚡ B2B・在庫・Amazon・楽天",
        "画面名": "🏭 在庫・確保数＆発注検討アラート",
        "主な用途": "ロジザード在庫（青山/名古屋）・未検品・弥生確保・発注検討表の入荷予定を一覧監視。",
        "主な利用者": "営業全員・発注担当",
        "ポイント": "欠品・品薄アラートの確認や、確保明細の確認に利用。",
    },
    {
        "カテゴリ": "⚡ B2B・在庫・Amazon・楽天",
        "画面名": "📦 発注検討表",
        "主な用途": "ロジザード在庫・入荷予定・弥生/スマレジ確保・期別出荷・粗利・ABCランクを1表に統合し、決定事項・発注日・1課/2課発注点を全員共有管理。",
        "主な利用者": "発注担当・営業全員・管理職",
        "ポイント": "表内直接入力→「💾 入力を保存・全員共有」（Ctrl+S）でGoogleドライブへ即時保存＆全員共有。",
    },
    {
        "カテゴリ": "⚡ B2B・在庫・Amazon・楽天",
        "画面名": "🛒 アマゾン日別注文数＆利益計算出力",
        "主な用途": "Amazonセラー日次CSV・SP-API注文・ベンダー売上から日別注文数と利益計算表を出力。",
        "主な利用者": "EC担当",
        "ポイント": "アマゾン利益計算.xlsx / SKU.xlsx と自動連動。",
    },
    {
        "カテゴリ": "⚡ B2B・在庫・Amazon・楽天",
        "画面名": "📦 Amazon注文・FBA出荷実績（SP-API）",
        "主な用途": "Amazonの月次・期間別の注文実績とFBA出荷実績をSKU単位で確認。",
        "主な利用者": "EC担当",
        "ポイント": "過去月セラー売上CSVのカレンダー自動検出に対応。",
    },
    {
        "カテゴリ": "⚡ B2B・在庫・Amazon・楽天",
        "画面名": "📢 Amazon広告ROAS・損益分岐分析",
        "主な用途": "Amazon広告レポートからROAS・ACOS・損益分岐ROAS・実効粗利を診断。",
        "主な利用者": "EC担当",
        "ポイント": "赤字広告キャンペーンの抽出と改善判断に活用。",
    },
    {
        "カテゴリ": "⚡ B2B・在庫・Amazon・楽天",
        "画面名": "🔍 Amazon売れ筋リサーチ",
        "主な用途": "セラースプライト等の市場リサーチExcelを横断検索し、新商品候補を企画提案へ連携。",
        "主な利用者": "企画・EC担当",
        "ポイント": "候補商品をそのまま「商品提案・進捗管理」へ送れる。",
    },
    {
        "カテゴリ": "⚡ B2B・在庫・Amazon・楽天",
        "画面名": "🛍️ 楽天：商品分析＆売れない原因診断 (CSV)",
        "主な用途": "楽天市場のアクセス・転換率・客単価から売れない原因を自動診断（5ビュー＆AI用Markdown出力）。",
        "主な利用者": "EC担当",
        "ポイント": "年別重ねグラフ・4象限マップで改善優先度を可視化。",
    },
    {
        "カテゴリ": "🧮 見積・価格改定",
        "画面名": "🧮 簡易見積＆利益シミュレーター",
        "主な用途": "万能Excel/CSV自動取込（会社別プリセット記憶）・メール/LINEコピペ一括見積・角印付見積Excel/PDF・スマレジ注文CSV・JAN対応価格登録CSV・特価リスト・バイヤー提案Excel作成。",
        "主な利用者": "営業全員・事務",
        "ポイント": "右上の「👤 担当者」選択でバッティング防止。Googleドライブ保存保護＆エラー明示、社外出力は原価・粗利自動カット。",
    },
    {
        "カテゴリ": "🧮 見積・価格改定",
        "画面名": "🏷️ ランク価格マスタ一覧",
        "主な用途": "商品ごとの加盟店ランク別単価・上代・原価・粗利率を一覧検索。",
        "主な利用者": "営業全員",
        "ポイント": "電話口でのランク単価確認やExcel出力に活用。",
    },
    {
        "カテゴリ": "💡 企画・個別会議シート",
        "画面名": "💡 商品提案・進捗管理",
        "主な用途": "Googleドライブの新商品提案資料（Excel/PDF）の進捗・担当者コメント・原本プレビューを一元管理。",
        "主な利用者": "営業全員・企画",
        "ポイント": "提案年月フィルタや進捗ステータス更新・同時編集マージに対応。",
    },
    {
        "カテゴリ": "💡 企画・個別会議シート",
        "画面名": "📊 営業会議用：上位社 売上比較シート",
        "主な用途": "主要得意先の月次推移・昨年比を比較し、担当者コメント付きで会議シートを保存・Excel出力。",
        "主な利用者": "営業全員・管理職",
        "ポイント": "入力内容はDriveへ自動保存され複数名で共有可能。",
    },
    {
        "カテゴリ": "💡 企画・個別会議シート",
        "画面名": "📑 営業会議用：上位客先別売上実績",
        "主な用途": "上位客先ごとの詳細売上・粗利・主要購入商品の会議用レポートを出力。",
        "主な利用者": "営業全員・管理職",
        "ポイント": "会議提出用Excelのワンクリック出力に対応。",
    },
    {
        "カテゴリ": "📖 ヘルプ・マニュアル",
        "画面名": MANUAL_VIEW_NAME,
        "主な用途": "操作マニュアルの検索・例文コピー・全画面早見表・バージョン更新履歴の確認および配布用HTML/MD保存。",
        "主な利用者": "全員",
        "ポイント": "URL末尾 ?view=manual で直接アクセス可能。",
    },
]


# ========================================================
# ★ 純粋ヘルパー関数（テスト可能・Streamlit非依存）
# ========================================================
def build_manual_version_badge_text(version=MANUAL_VERSION, updated_at=MANUAL_UPDATED_AT):
    """サイドバー・ヘッダー用の統一バージョン表記文字列を返す。"""
    ver = str(version or "").strip() or "v1.0"
    upd = str(updated_at or "").strip()
    return f"{ver}（更新: {upd}）" if upd else ver


def load_manual_text_file(base_dir, filename):
    """指定ディレクトリ配下（または相対パス）からUTF-8テキストを安全に読み込む。"""
    candidates = []
    if base_dir:
        candidates.append(os.path.join(str(base_dir), str(filename)))
    candidates.append(os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), str(filename)))
    candidates.append(str(filename))

    seen = set()
    for p in candidates:
        norm_p = os.path.abspath(p)
        if norm_p in seen:
            continue
        seen.add(norm_p)
        if os.path.isfile(norm_p):
            try:
                with open(norm_p, "r", encoding="utf-8") as f:
                    return f.read(), norm_p
            except Exception:
                continue
    return None, ""


def inject_version_into_manual_html(html_text, version=MANUAL_VERSION, updated_at=MANUAL_UPDATED_AT):
    """HTMLマニュアルのヘッダーバッジとフッターに現在のバージョン表記を自動同期する。"""
    if not html_text:
        return ""
    ver = _html.escape(str(version or "").strip())
    upd = _html.escape(str(updated_at or "").strip())
    out = str(html_text)

    if ver and "data-manual-version-badge" not in out:
        badge_html = f'<span class="badge" data-manual-version-badge="1">🏷️ バージョン：{ver}</span>\n      '
        if '<div class="hero-badges">' in out:
            out = out.replace('<div class="hero-badges">\n      ', f'<div class="hero-badges">\n      {badge_html}', 1)
            if 'data-manual-version-badge="1"' not in out:
                out = out.replace('<div class="hero-badges">', f'<div class="hero-badges">{badge_html}', 1)

    if upd:
        # 最終更新日表記（YYYY年MM月DD日 / YYYY-MM-DD）を最新値へ同期
        m = re.match(r"^(\d{4})-(\d{2})-(\d{2})$", upd)
        if m:
            jp_date = f"{int(m.group(1))}年{int(m.group(2))}月{int(m.group(3))}日"
            out = re.sub(r"最終更新：\d{4}年\d{1,2}月\d{1,2}日", f"最終更新：{jp_date}", out)
            out = re.sub(r"最終更新 \d{4}-\d{2}-\d{2}", f"最終更新 {upd}（{ver}）" if ver else f"最終更新 {upd}", out)

    return out


def filter_changelog_entries(entries, keyword=""):
    """更新履歴をキーワード（スペース区切りAND・大文字小文字無視）で絞り込む。"""
    if not entries:
        return []
    raw = str(keyword or "").strip().lower()
    if not raw:
        return list(entries)
    terms = [t for t in re.split(r"[\s\u3000,、/／]+", raw) if t]
    if not terms:
        return list(entries)

    matched = []
    for e in entries:
        blob = " ".join([
            str(e.get("version", "")),
            str(e.get("date", "")),
            str(e.get("title", "")),
            " ".join(str(v) for v in (e.get("target_views") or [])),
            " ".join(str(h) for h in (e.get("highlights") or [])),
        ]).lower()
        if all(t in blob for t in terms):
            matched.append(e)
    return matched


def filter_screen_guide_rows(rows, keyword="", category="（すべて）"):
    """全画面メニュー早見表をカテゴリ・キーワードで絞り込む。"""
    if not rows:
        return []
    cat = str(category or "").strip()
    raw = str(keyword or "").strip().lower()
    terms = [t for t in re.split(r"[\s\u3000,、/／]+", raw) if t] if raw else []

    out = []
    for r in rows:
        if cat and cat != "（すべて）" and str(r.get("カテゴリ", "")) != cat:
            continue
        if terms:
            blob = " ".join(str(v) for v in r.values()).lower()
            if not all(t in blob for t in terms):
                continue
        out.append(r)
    return out


# ========================================================
# ★ 画面レンダリング本体
# ========================================================
def render_manual_view(ctx):
    """操作マニュアル・全画面早見表・更新履歴の画面を描画して終了する。"""
    base_dir = ctx.get("BASE_DIR", "")
    is_mobile_view = bool(ctx.get("is_mobile_view", False))
    is_admin_role = bool(ctx.get("IS_ADMIN_ROLE", False))

    html_raw, _html_path = load_manual_text_file(base_dir, MANUAL_HTML_FILENAME)
    md_raw, _md_path = load_manual_text_file(base_dir, MANUAL_MD_FILENAME)
    html_synced = inject_version_into_manual_html(html_raw, MANUAL_VERSION, MANUAL_UPDATED_AT) if html_raw else ""

    # ヘッダー＆配布用ファイルダウンロードバー
    st.markdown(
        f"""
        <div style="background:linear-gradient(135deg,#0f172a 0%,#1e3a8a 65%,#1d4ed8 100%);
                    color:#fff; border-radius:12px; padding:16px 20px; margin-bottom:12px;
                    box-shadow:0 4px 12px rgba(15,23,42,0.14);">
          <div style="display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:8px;">
            <div>
              <div style="font-size:20px; font-weight:800;">📖 操作マニュアル ＆ バージョン更新履歴</div>
              <div style="font-size:13px; color:#dbeafe; margin-top:2px;">
                売上管理＆営業分析表の操作ガイド・全画面早見表・最新アップデート内容をいつでも確認できます
              </div>
            </div>
            <div style="display:flex; flex-wrap:wrap; gap:6px;">
              <span style="background:rgba(255,255,255,0.16); border:1px solid rgba(255,255,255,0.3);
                           border-radius:999px; padding:4px 12px; font-size:12px; font-weight:700;">
                🏷️ {MANUAL_VERSION}
              </span>
              <span style="background:rgba(255,255,255,0.16); border:1px solid rgba(255,255,255,0.3);
                           border-radius:999px; padding:4px 12px; font-size:12px; font-weight:700;">
                📅 最終更新：{MANUAL_UPDATED_AT}
              </span>
            </div>
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    dl_c1, dl_c2, dl_c3 = st.columns([1.4, 1.2, 2.0])
    with dl_c1:
        if html_synced:
            st.download_button(
                label=f"📥 配布・印刷用HTMLマニュアル保存 ({MANUAL_VERSION})",
                data=html_synced.encode("utf-8"),
                file_name=f"営業スタッフ用_操作マニュアル_{MANUAL_VERSION}_{MANUAL_UPDATED_AT.replace('-', '')}.html",
                mime="text/html",
                use_container_width=True,
                key="manual_dl_html_btn",
            )
    with dl_c2:
        if md_raw:
            st.download_button(
                label="📄 テキスト版 (MANUAL.md) 保存",
                data=md_raw.encode("utf-8"),
                file_name=f"MANUAL_{MANUAL_VERSION}_{MANUAL_UPDATED_AT.replace('-', '')}.md",
                mime="text/markdown",
                use_container_width=True,
                key="manual_dl_md_btn",
            )
    with dl_c3:
        st.caption(
            "💡 **URL共有ヒント**：ダッシュボードURLの末尾に `?view=manual` を付けるとこの画面が直接開きます。"
            "印刷・PDF保存したい場合は左のHTMLファイルを保存してブラウザで開くと綺麗に印刷できます。"
        )

    tab_rich, tab_md, tab_map, tab_log = st.tabs([
        "📘 操作マニュアル（検索・逆引き）",
        "📋 テキスト版（スマホ軽快表示）",
        "🗺️ 全画面メニュー早見表",
        f"🆕 更新履歴（{MANUAL_VERSION}）",
    ])

    # --------------------------------------------------------
    # タブ1：HTML版リッチ操作マニュアル（検索・コピー・FAQ動作）
    # --------------------------------------------------------
    with tab_rich:
        if html_synced:
            st.caption(
                "🔍 下のガイド内の検索ボックスで「99999」「在庫」「LINE」「防災」「カラー」「スマホ」などをそのまま絞り込みできます。"
                "例文の「📋 コピー」ボタンもそのまま使えます。"
            )
            iframe_height = 760 if is_mobile_view else 1020
            components.html(html_synced, height=iframe_height, scrolling=True)
        elif md_raw:
            st.info("HTML版マニュアルが見つからないため、Markdown版を表示しています。")
            st.markdown(md_raw)
        else:
            st.warning("マニュアルファイル（`営業スタッフ用_操作マニュアル.html` / `MANUAL.md`）が見つかりませんでした。")

    # --------------------------------------------------------
    # タブ2：Markdownテキスト版（スマホ軽快表示・全文）
    # --------------------------------------------------------
    with tab_md:
        if md_raw:
            st.caption(f"🏷️ バージョン：{MANUAL_VERSION} ｜ 最終更新：{MANUAL_UPDATED_AT}（テキスト軽量表示）")
            st.markdown(md_raw)
        else:
            st.warning("`MANUAL.md` が見つかりませんでした。")

    # --------------------------------------------------------
    # タブ3：全画面メニュー早見表
    # --------------------------------------------------------
    with tab_map:
        st.markdown("#### 🗺️ ダッシュボード全画面の役割早見表")
        st.caption("左メニューの各画面で何ができるかを一覧で確認できます。新機能追加に合わせて随時アップデートされます。")

        cat_options = ["（すべて）"] + list(dict.fromkeys(r["カテゴリ"] for r in ALL_SCREEN_GUIDE))
        mc1, mc2 = st.columns([1.2, 2.0])
        with mc1:
            sel_cat = st.selectbox("カテゴリで絞り込み", cat_options, key="manual_screen_cat_sel")
        with mc2:
            kw_screen = st.text_input(
                "🔍 キーワード検索（画面名・用途）",
                placeholder="例：見積 / 在庫 / Amazon / 楽天 / パワポ / CSV",
                key="manual_screen_kw_inp",
            )

        filtered_screens = filter_screen_guide_rows(ALL_SCREEN_GUIDE, keyword=kw_screen, category=sel_cat)
        if not filtered_screens:
            st.info("条件に一致する画面が見つかりませんでした。検索語を変えてお試しください。")
        else:
            st.caption(f"表示中：**{len(filtered_screens)} 画面** / 全 {len(ALL_SCREEN_GUIDE)} 画面")
            tr_rows = []
            for i_s, r_s in enumerate(filtered_screens):
                bg_c = "#ffffff" if i_s % 2 == 0 else "#f8fafc"
                tr_rows.append(
                    f"<tr style='background:{bg_c};'>"
                    f"<td style='padding:8px 10px;border:1px solid #cbd5e1;white-space:nowrap;font-weight:700;color:#1e3a8a;'>{_html.escape(str(r_s.get('カテゴリ', '')))}</td>"
                    f"<td style='padding:8px 10px;border:1px solid #cbd5e1;white-space:nowrap;font-weight:800;color:#0f172a;'>{_html.escape(str(r_s.get('画面名', '')))}</td>"
                    f"<td style='padding:8px 10px;border:1px solid #cbd5e1;line-height:1.5;color:#1e293b;'>{_html.escape(str(r_s.get('主な用途', '')))}</td>"
                    f"<td style='padding:8px 10px;border:1px solid #cbd5e1;white-space:nowrap;color:#334155;'>{_html.escape(str(r_s.get('主な利用者', '')))}</td>"
                    f"<td style='padding:8px 10px;border:1px solid #cbd5e1;line-height:1.5;color:#475569;font-size:12.5px;'>{_html.escape(str(r_s.get('ポイント', '')))}</td>"
                    f"</tr>"
                )
            table_html = (
                "<div style='max-height:620px;overflow:auto;border:1px solid #cbd5e1;border-radius:10px;'>"
                "<table style='width:100%;border-collapse:collapse;font-size:13px;text-align:left;'>"
                "<thead><tr style='background:#f1f5f9;position:sticky;top:0;z-index:2;'>"
                "<th style='padding:9px 10px;border:1px solid #cbd5e1;white-space:nowrap;'>カテゴリ</th>"
                "<th style='padding:9px 10px;border:1px solid #cbd5e1;white-space:nowrap;'>画面名</th>"
                "<th style='padding:9px 10px;border:1px solid #cbd5e1;min-width:260px;'>主な用途</th>"
                "<th style='padding:9px 10px;border:1px solid #cbd5e1;white-space:nowrap;'>主な利用者</th>"
                "<th style='padding:9px 10px;border:1px solid #cbd5e1;min-width:220px;'>ポイント</th>"
                "</tr></thead>"
                f"<tbody>{''.join(tr_rows)}</tbody></table></div>"
            )
            st.markdown(table_html, unsafe_allow_html=True)

    # --------------------------------------------------------
    # タブ4：バージョン更新履歴 ＆ 管理者向け更新手順
    # --------------------------------------------------------
    with tab_log:
        st.markdown("#### 🆕 バージョン別 更新履歴")
        kw_log = st.text_input(
            "🔍 更新履歴を検索",
            placeholder="例：在庫 / 見積 / バイヤー / 導入社数 / v3.1",
            key="manual_changelog_kw_inp",
        )
        matched_logs = filter_changelog_entries(CHANGELOG_ENTRIES, keyword=kw_log)
        if not matched_logs:
            st.info("条件に一致する更新履歴はありません。")
        else:
            for idx, entry in enumerate(matched_logs):
                ver_s = _html.escape(str(entry.get("version", "")))
                dt_s = _html.escape(str(entry.get("date", "")))
                title_s = _html.escape(str(entry.get("title", "")))
                badge_latest = (
                    '<span style="background:#dcfce7;color:#166534;border-radius:999px;'
                    'padding:2px 9px;font-size:11px;font-weight:800;margin-left:6px;">最新</span>'
                    if idx == 0 and not kw_log.strip()
                    else ""
                )
                views_html = " ".join(
                    f'<span style="display:inline-block;background:#eff6ff;color:#1e40af;border:1px solid #bfdbfe;'
                    f'border-radius:6px;padding:2px 8px;font-size:11.5px;font-weight:700;margin:2px 4px 2px 0;">'
                    f'{_html.escape(str(v))}</span>'
                    for v in (entry.get("target_views") or [])
                )
                bullets_html = "".join(
                    f'<li style="margin-bottom:4px;">{_html.escape(str(h))}</li>'
                    for h in (entry.get("highlights") or [])
                )
                st.markdown(
                    f"""
                    <div style="background:#ffffff; border:1px solid #e2e8f0; border-left:5px solid #1d4ed8;
                                border-radius:10px; padding:14px 16px; margin-bottom:12px;
                                box-shadow:0 1px 4px rgba(15,23,42,0.05);">
                      <div style="display:flex; flex-wrap:wrap; align-items:center; gap:8px; margin-bottom:6px;">
                        <span style="background:#1e3a8a;color:#fff;border-radius:6px;padding:2px 10px;
                                     font-size:12.5px;font-weight:800;">{ver_s}</span>
                        <span style="color:#64748b;font-size:12.5px;font-weight:700;">📅 {dt_s}</span>
                        <span style="font-size:15px;font-weight:800;color:#0f172a;">{title_s}</span>
                        {badge_latest}
                      </div>
                      <div style="margin-bottom:8px;">{views_html}</div>
                      <ul style="margin:0; padding-left:20px; font-size:13.5px; color:#334155;">
                        {bullets_html}
                      </ul>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

        if is_admin_role:
            with st.expander("🛠️ バージョン更新時のマニュアル更新手順（管理者メモ）", expanded=False):
                st.markdown(
                    """
                    バージョンが変わった際は、以下の3点を更新するだけでアプリ内表示・配布用HTML・Markdownがすべて連動して最新化されます。

                    1. **`views/manual_view.py` を更新**
                       - `MANUAL_VERSION`（例：`"v3.2"`）と `MANUAL_UPDATED_AT`（例：`"2027-01-10"`）を更新
                       - `CHANGELOG_ENTRIES` の先頭に新バージョンの変更内容を1ブロック追記
                       - 新画面を増やした場合は `ALL_SCREEN_GUIDE` に1行追加
                    2. **操作ガイド本体を更新（必要に応じて）**
                       - 検索・印刷用HTML版：`営業スタッフ用_操作マニュアル.html`
                       - スマホ・テキスト版：`MANUAL.md`
                       - ※ バージョン番号と最終更新日は `views/manual_view.py` から自動同期されます。
                    3. **構文チェック → 自動テスト → Gitコミット**
                       - `python -m unittest discover -s tests -p "test_*.py"` で `test_manual_view.py` を含む全テスト合格を確認
                    """
                )

    st.stop()
