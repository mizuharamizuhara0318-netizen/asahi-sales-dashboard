# -*- coding: utf-8 -*-
"""
スマホ版メインダッシュボード（外出営業ポケット 確定版ダミーモック・100%ダミーデータ専用）
- 本番 app.py / oem_puzzle_app.py とは完全独立。実データ・認証情報は一切読み込みません。
- 確定仕様（iPhone 12 mini 幅375px実機テスト反映済）：
  1. 社内モード4タブ短縮ラベル（即答 / 客先 / 売上 / カタログ）で375px横1直線崩れゼロ
  2. 🌿 お客様モード（緑帯）鉄壁ロック：客先・売上タブをタブバーから完全消去し、
     他社チップ・担当者・鮮度時刻・Spotlight会社候補・在庫4箱・原価/粗利を完全遮断
  3. iPhone Spotlight方式ユニバーサル検索（会社候補最大3件／商品候補最大5件 → タップ遷移・誤爆ゼロ）
  4. タブ3「売上」：[自分 / 全社] 1タップ切替（?staff=〇〇連動）＋ 本日の受注速報（スマレジ・Amazon件数）
     1行チップ ＋ 達成率メーター ＋ 得意先TOP5（タップで客先へ）＋ 商品TOP5・新商品（タップで即答へ）
  5. データ鮮度時刻の明記（売上:朝8:00 ／ 在庫・B2B:12:30）＋ スマホ大きめ文字＆Retina拡大PNG見積画像

起動方法:
  python -m streamlit run tests/mobile_sales_pocket_mock.py --server.port 8504
"""
from datetime import datetime, timedelta
import html as _html
import io
import os
import re
import unicodedata

from PIL import Image, ImageDraw, ImageFont
import streamlit as st


# ==========================================================
# 1. 100% ダミーデータ（実データ・認証情報ゼロ）
# ==========================================================
STAFF_LIST = ["水原", "小泉"]

DUMMY_COMPANIES = [
    {
        "id": "COMP-A",
        "short": "ダミー物産",
        "name": "ダミー物産株式会社",
        "rank": "Aランク（90%）",
        "rate": 0.90,
        "staff": "水原",
        "special_prices": {
            "DMY-LT02": 800,
            "DMY-LT02SL": 800,
            "DMY-LT02RD": 800,
            "DMY-HY01": 620,
            "DMY-WM01": 290,
            "DMY-WM02": 1020,
            "DMY-SC01": 490,
            "DMY-SC01BL": 490,
            "DMY-SC01YE": 490,
        },
    },
    {
        "id": "COMP-B",
        "short": "モック商事",
        "name": "モック商事株式会社",
        "rank": "Bランク（95%）",
        "rate": 0.95,
        "staff": "水原",
        "special_prices": {
            "DMY-LT01": 420,
            "DMY-LT01WH": 420,
            "DMY-LT01PK": 420,
            "DMY-HY01": 680,
            "DMY-SC02": 180,
        },
    },
    {
        "id": "COMP-C",
        "short": "サンプル防災",
        "name": "サンプル防災サービス株式会社",
        "rank": "Sランク（82%）",
        "rate": 0.82,
        "staff": "小泉",
        "special_prices": {
            "DMY-LT02": 720,
            "DMY-LT02SL": 720,
            "DMY-HY01": 580,
            "DMY-HY02": 1480,
            "DMY-WM01": 260,
            "DMY-WM05": 1350,
            "DMY-HY05": 540,
        },
    },
    {
        "id": "COMP-D",
        "short": "テスト外商",
        "name": "テスト法人外商株式会社",
        "rank": "外商ランク（105%）",
        "rate": 1.05,
        "staff": "小泉",
        "special_prices": {
            "DMY-LT03": 1820,
            "DMY-SC01": 620,
        },
    },
    {
        "id": "STD",
        "short": "標準卸",
        "name": "標準卸（得意先未指定）",
        "rank": "標準（100%）",
        "rate": 1.00,
        "staff": "共通",
        "special_prices": {},
    },
]
COMPANY_MAP = {c["id"]: c for c in DUMMY_COMPANIES}

CATEGORIES = [
    ("light", "💡 明かり", "#fef3c7", "#92400e"),
    ("hygiene", "🚽 衛生", "#e0f2fe", "#075985"),
    ("warmth", "🛏️ 防寒", "#f3e8ff", "#6b21a8"),
    ("security", "🚨 防犯", "#fee2e2", "#991b1b"),
]
CAT_META = {k: (lbl, bg, tx) for k, lbl, bg, tx in CATEGORIES}

DUMMY_PRODUCTS = [
    # --- シリーズ LT01（スリムLEDペンライト：BK / WH / PK） ---
    {
        "sku": "DMY-LT01",
        "series_id": "LT01",
        "color_code": "BK",
        "color_label": "黒(BK)",
        "jan": "4900000101011",
        "name": "スリムLEDペンライト（電池付・BK）",
        "cat": "light",
        "msrp": 980,
        "std_price": 480,
        "cost": 260,
        "aoyama": 380,
        "nagoya": 240,
        "uninspected": 80,
        "yayoi_res": 50,
        "b2b_deduct": 30,
        "safety_stock": 150,
        "next_eta": "2027/01/18",
        "next_qty": 500,
        "is_clearance": False,
        "clearance_price": None,
        "has_proposal": True,
        "catch": "胸ポケットに収まる防滴アルミボディ。単4電池2本付きですぐ使える定番ライト。",
        "points": ["明るさ120ルーメン・連続点灯約8時間", "IPX4防滴仕様で雨天避難にも安心", "動作確認用アルカリ電池付属で即戦力"],
        "alt_sku": "DMY-LT02",
        "keywords": ["ペンライト", "ライト", "懐中電灯", "led", "黒", "bk"],
        "res_details": [
            {"customer": "モック商事株式会社", "staff": "水原", "source": "弥生確保", "qty": 30, "due": "2027/01/08"},
            {"customer": "テストホームセンター", "staff": "佐藤", "source": "スマレジ(1課)", "qty": 20, "due": "2027/01/12"},
        ],
    },
    {
        "sku": "DMY-LT01WH",
        "series_id": "LT01",
        "color_code": "WH",
        "color_label": "白(WH)",
        "jan": "4900000101110",
        "name": "スリムLEDペンライト（電池付・WH）",
        "cat": "light",
        "msrp": 980,
        "std_price": 480,
        "cost": 260,
        "aoyama": 230,
        "nagoya": 110,
        "uninspected": 40,
        "yayoi_res": 20,
        "b2b_deduct": 0,
        "safety_stock": 100,
        "next_eta": "2027/01/18",
        "next_qty": 300,
        "is_clearance": False,
        "clearance_price": None,
        "has_proposal": True,
        "catch": "清潔感のあるマットホワイト。女性向け防災セット・医療・看護用途に人気。",
        "points": ["明るさ120ルーメン・連続点灯約8時間", "清潔感のあるホワイト塗装・防滴仕様", "動作確認用アルカリ電池付属"],
        "alt_sku": "DMY-LT01",
        "keywords": ["ペンライト", "ライト", "白", "wh", "ホワイト"],
        "res_details": [
            {"customer": "サンプル防災サービス株式会社", "staff": "小泉", "source": "弥生確保", "qty": 20, "due": "2027/01/15"},
        ],
    },
    {
        "sku": "DMY-LT01PK",
        "series_id": "LT01",
        "color_code": "PK",
        "color_label": "桃(PK)",
        "jan": "4900000101127",
        "name": "スリムLEDペンライト（電池付・PK）",
        "cat": "light",
        "msrp": 980,
        "std_price": 480,
        "cost": 260,
        "aoyama": 45,
        "nagoya": 20,
        "uninspected": 0,
        "yayoi_res": 15,
        "b2b_deduct": 5,
        "safety_stock": 80,
        "next_eta": "2027/01/28",
        "next_qty": 200,
        "is_clearance": False,
        "clearance_price": None,
        "has_proposal": False,
        "catch": "バッグの中で見つけやすいパステルピンク。女性向けノベルティの定番カラー。",
        "points": ["明るさ120ルーメン・連続点灯約8時間", "視認性の高いピンクカラー", "動作確認用アルカリ電池付属"],
        "alt_sku": "DMY-LT01WH",
        "keywords": ["ペンライト", "ライト", "ピンク", "pk"],
        "res_details": [
            {"customer": "テスト法人外商株式会社", "staff": "小泉", "source": "弥生確保", "qty": 15, "due": "未定"},
        ],
    },
    # --- シリーズ LT02（高輝度アルミLED懐中電灯：BK / SL / RD） ---
    {
        "sku": "DMY-LT02",
        "series_id": "LT02",
        "color_code": "BK",
        "color_label": "黒(BK)",
        "jan": "4900000101028",
        "name": "高輝度アルミLED懐中電灯 200lm（BK）",
        "cat": "light",
        "msrp": 1800,
        "std_price": 950,
        "cost": 520,
        "aoyama": 420,
        "nagoya": 190,
        "uninspected": 120,
        "yayoi_res": 60,
        "b2b_deduct": 40,
        "safety_stock": 120,
        "next_eta": "2027/01/22",
        "next_qty": 600,
        "is_clearance": False,
        "clearance_price": None,
        "has_proposal": True,
        "catch": "ズーム機能搭載・200ルーメンの主力防災ライト。法人備蓄の採用実績No.1。",
        "points": ["ワイド⇔スポット切替ズーム機能付き", "頑丈なアルミボディ・ストラップ付属", "3段階モード（強・弱・点滅SOS）"],
        "alt_sku": "DMY-LT02SL",
        "keywords": ["懐中電灯", "ライト", "アルミ", "led", "200", "bk", "黒", "防災"],
        "res_details": [
            {"customer": "ダミー物産株式会社", "staff": "水原", "source": "弥生確保", "qty": 40, "due": "2027/01/10"},
            {"customer": "モック商事株式会社", "staff": "水原", "source": "スマレジ(1課)", "qty": 20, "due": "2027/01/06"},
        ],
    },
    {
        "sku": "DMY-LT02SL",
        "series_id": "LT02",
        "color_code": "SL",
        "color_label": "銀(SL)",
        "jan": "4900000101226",
        "name": "高輝度アルミLED懐中電灯 200lm（SL）",
        "cat": "light",
        "msrp": 1800,
        "std_price": 950,
        "cost": 520,
        "aoyama": 140,
        "nagoya": 70,
        "uninspected": 60,
        "yayoi_res": 20,
        "b2b_deduct": 10,
        "safety_stock": 80,
        "next_eta": "2027/01/22",
        "next_qty": 300,
        "is_clearance": False,
        "clearance_price": None,
        "has_proposal": True,
        "catch": "暗所でも本体を見つけやすいメタリックシルバー。BKとの色取り混ぜ提案に最適。",
        "points": ["BKと同仕様（200lm・ズーム機能付）", "暗闇で視認しやすいシルバーアルミボディ", "名入れレーザー刻印が映える人気色"],
        "alt_sku": "DMY-LT02",
        "keywords": ["懐中電灯", "ライト", "アルミ", "銀", "シルバー", "sl"],
        "res_details": [
            {"customer": "テスト法人外商株式会社", "staff": "小泉", "source": "弥生確保", "qty": 20, "due": "2027/01/14"},
        ],
    },
    {
        "sku": "DMY-LT02RD",
        "series_id": "LT02",
        "color_code": "RD",
        "color_label": "赤(RD)",
        "jan": "4900000101233",
        "name": "高輝度アルミLED懐中電灯 200lm（RD）",
        "cat": "light",
        "msrp": 1800,
        "std_price": 950,
        "cost": 520,
        "aoyama": 35,
        "nagoya": 15,
        "uninspected": 20,
        "yayoi_res": 10,
        "b2b_deduct": 5,
        "safety_stock": 60,
        "next_eta": "2027/01/22",
        "next_qty": 200,
        "is_clearance": False,
        "clearance_price": None,
        "has_proposal": False,
        "catch": "非常時・防災売場で一番目立つレスキューレッド。車載・緊急用として注目度◎。",
        "points": ["BKと同仕様（200lm・ズーム機能付）", "緊急時にパッと見つかるレッドボディ", "現在残少・BK/SLとの取り混ぜ提案推奨"],
        "alt_sku": "DMY-LT02",
        "keywords": ["懐中電灯", "ライト", "赤", "レッド", "rd"],
        "res_details": [
            {"customer": "サンプル防災サービス株式会社", "staff": "小泉", "source": "弥生確保", "qty": 10, "due": "2027/01/09"},
        ],
    },
    {
        "sku": "DMY-LT03",
        "series_id": "LT03",
        "color_code": "",
        "color_label": "",
        "jan": "4900000101035",
        "name": "ソーラー＆手回し充電ランタン（スマホ充電対応）",
        "cat": "light",
        "msrp": 3400,
        "std_price": 1750,
        "cost": 980,
        "aoyama": 65,
        "nagoya": 40,
        "uninspected": 90,
        "yayoi_res": 20,
        "b2b_deduct": 15,
        "safety_stock": 80,
        "next_eta": "2027/01/15",
        "next_qty": 300,
        "is_clearance": False,
        "clearance_price": None,
        "has_proposal": True,
        "catch": "停電時の明かり＋スマホ充電の1台2役。USB・ソーラー・手回しの3WAY給電。",
        "points": ["手回し1分でLED約15分点灯の安心設計", "内蔵2000mAhバッテリーで緊急スマホ充電", "吊り下げフック付でテーブル・テント両用"],
        "alt_sku": "DMY-LT02",
        "keywords": ["ランタン", "ソーラー", "手回し", "充電", "ライト", "防災"],
        "res_details": [
            {"customer": "テスト法人外商株式会社", "staff": "小泉", "source": "弥生確保", "qty": 20, "due": "2027/01/11"},
        ],
    },
    {
        "sku": "DMY-HY01",
        "series_id": "HY01",
        "color_code": "",
        "color_label": "",
        "jan": "4900000201018",
        "name": "非常用簡易トイレ（10回分・10年保存）",
        "cat": "hygiene",
        "msrp": 1480,
        "std_price": 750,
        "cost": 420,
        "aoyama": 680,
        "nagoya": 340,
        "uninspected": 200,
        "yayoi_res": 120,
        "b2b_deduct": 80,
        "safety_stock": 250,
        "next_eta": "2027/01/20",
        "next_qty": 1000,
        "is_clearance": False,
        "clearance_price": None,
        "has_proposal": True,
        "catch": "抗菌・消臭試験クリア。A5コンパクト箱でオフィス引き出しにそのまま備蓄可能。",
        "points": ["JIS準拠抗菌試験・消臭試験エビデンス完備", "黒色遮光汚物袋0.04mm厚で中身が透けない", "アルミ包材で10年間長期保存に対応"],
        "alt_sku": "DMY-HY02",
        "keywords": ["トイレ", "簡易トイレ", "非常用トイレ", "10回", "凝固剤", "防災"],
        "res_details": [
            {"customer": "サンプル防災サービス株式会社", "staff": "小泉", "source": "スマレジ(1課)", "qty": 80, "due": "未定(35日経過)"},
            {"customer": "ダミー物産株式会社", "staff": "水原", "source": "弥生確保", "qty": 40, "due": "2027/01/10"},
        ],
    },
    {
        "sku": "DMY-HY02",
        "series_id": "HY02",
        "color_code": "",
        "color_label": "",
        "jan": "4900000201025",
        "name": "非常用簡易トイレ（30回分・家族3日分）",
        "cat": "hygiene",
        "msrp": 3480,
        "std_price": 1850,
        "cost": 1050,
        "aoyama": 190,
        "nagoya": 110,
        "uninspected": 150,
        "yayoi_res": 40,
        "b2b_deduct": 20,
        "safety_stock": 100,
        "next_eta": "2027/01/25",
        "next_qty": 400,
        "is_clearance": False,
        "clearance_price": None,
        "has_proposal": True,
        "catch": "家族・部署単位の3日分備蓄に最適。1回あたり単価を抑えたボリュームパック。",
        "points": ["30回分セット（凝固剤＋汚物袋＋処理袋）", "10年長期保存対応・省スペース外箱", "自治体・マンション管理組合の定番モデル"],
        "alt_sku": "DMY-HY01",
        "keywords": ["トイレ", "簡易トイレ", "30回", "家族", "防災"],
        "res_details": [
            {"customer": "自治体入札ダミー案件", "staff": "佐藤", "source": "弥生確保", "qty": 40, "due": "2027/01/20"},
        ],
    },
    {
        "sku": "DMY-HY05",
        "series_id": "HY05",
        "color_code": "",
        "color_label": "",
        "jan": "4900000201056",
        "name": "高機能防臭処理袋（30枚・7層フィルム）",
        "cat": "hygiene",
        "msrp": 1280,
        "std_price": 680,
        "cost": 360,
        "aoyama": 310,
        "nagoya": 210,
        "uninspected": 0,
        "yayoi_res": 30,
        "b2b_deduct": 10,
        "safety_stock": 100,
        "next_eta": "2027/02/05",
        "next_qty": 600,
        "is_clearance": False,
        "clearance_price": None,
        "has_proposal": True,
        "catch": "臭気透過率0.1%未満（第三者試験済）。簡易トイレ・おむつ・生ごみまで幅広く活躍。",
        "points": ["EVOHバリア層採用の7層共押出フィルム", "幅230×長さ380mmの使いやすいMサイズ", "防災だけでなく日常売場でも回転率◎"],
        "alt_sku": "",
        "keywords": ["防臭袋", "処理袋", "防臭", "袋"],
        "res_details": [
            {"customer": "ドラッグストアダミー", "staff": "水原", "source": "弥生確保", "qty": 30, "due": "2027/01/12"},
        ],
    },
    {
        "sku": "DMY-WM01",
        "series_id": "WM01",
        "color_code": "",
        "color_label": "",
        "jan": "4900000301015",
        "name": "静音アルミ防寒ブランケット（カサカサ音軽減）",
        "cat": "warmth",
        "msrp": 680,
        "std_price": 360,
        "cost": 190,
        "aoyama": 740,
        "nagoya": 320,
        "uninspected": 100,
        "yayoi_res": 100,
        "b2b_deduct": 60,
        "safety_stock": 200,
        "next_eta": "2027/01/30",
        "next_qty": 1200,
        "is_clearance": False,
        "clearance_price": None,
        "has_proposal": True,
        "catch": "避難所で嫌われる「カサカサ音」を大幅軽減。体温を逃さない大判静音アルミシート。",
        "points": ["従来アルミシート比で静音性大幅アップ", "大判140×210cmで成人男性もすっぽり", "名刺サイズに畳めて配布ノベルティにも最適"],
        "alt_sku": "",
        "keywords": ["ブランケット", "アルミ", "防寒", "静音", "毛布", "防災"],
        "res_details": [
            {"customer": "サンプル防災サービス株式会社", "staff": "小泉", "source": "弥生確保", "qty": 60, "due": "2027/01/15"},
            {"customer": "モック商事株式会社", "staff": "水原", "source": "弥生確保", "qty": 40, "due": "2027/01/18"},
        ],
    },
    {
        "sku": "DMY-WM02",
        "series_id": "WM02",
        "color_code": "",
        "color_label": "",
        "jan": "4900000301022",
        "name": "コンパクト防災エアマット（耐荷重120kg）",
        "cat": "warmth",
        "msrp": 2200,
        "std_price": 1200,
        "cost": 680,
        "aoyama": 90,
        "nagoya": 50,
        "uninspected": 40,
        "yayoi_res": 30,
        "b2b_deduct": 20,
        "safety_stock": 100,
        "next_eta": "2027/01/19",
        "next_qty": 300,
        "is_clearance": False,
        "clearance_price": None,
        "has_proposal": True,
        "catch": "避難所の硬い床・底冷えをシャットアウト。逆止弁ストローで90秒簡単膨張。",
        "points": ["膨張サイズ190×58×厚5.0cmの快適設計", "畳めば文庫本サイズでリュック収納も楽々", "静止耐荷重120kg試験クリア"],
        "alt_sku": "DMY-WM05",
        "keywords": ["エアマット", "マット", "エアーマット", "防寒", "防災"],
        "res_details": [
            {"customer": "ダミー物産株式会社", "staff": "水原", "source": "スマレジ(1課)", "qty": 30, "due": "2027/01/05"},
        ],
    },
    {
        "sku": "DMY-WM05",
        "series_id": "WM05",
        "color_code": "",
        "color_label": "",
        "jan": "4900000301053",
        "name": "高耐久エアマット（耐荷重200kg・防炎・足踏ポンプ）",
        "cat": "warmth",
        "msrp": 3200,
        "std_price": 1650,
        "cost": 920,
        "aoyama": 260,
        "nagoya": 180,
        "uninspected": 60,
        "yayoi_res": 20,
        "b2b_deduct": 10,
        "safety_stock": 80,
        "next_eta": "2027/02/10",
        "next_qty": 400,
        "is_clearance": False,
        "clearance_price": None,
        "has_proposal": True,
        "catch": "入札・法人指定案件に対応する上位モデル。足踏みポンプ内蔵で衛生的＆防炎試験合格。",
        "points": ["耐荷重200kg＆防炎性能試験合格モデル", "足踏みポンプ内蔵で約60秒膨張（口不要）", "厚み6.5cm＆低騒音TPU加工で底冷え遮断"],
        "alt_sku": "DMY-WM02",
        "keywords": ["エアマット", "高耐久", "防炎", "マット", "200kg", "防災"],
        "res_details": [
            {"customer": "自治体ダミー商事", "staff": "佐藤", "source": "弥生確保", "qty": 20, "due": "2027/01/22"},
        ],
    },
    # --- シリーズ SC01（90dB防犯ブザー：PK / BL / YE） ---
    {
        "sku": "DMY-SC01",
        "series_id": "SC01",
        "color_code": "PK",
        "color_label": "桃(PK)",
        "jan": "4900000401012",
        "name": "大音量90dB 防犯ブザー LED付（PK）",
        "cat": "security",
        "msrp": 1100,
        "std_price": 580,
        "cost": 310,
        "aoyama": 290,
        "nagoya": 170,
        "uninspected": 50,
        "yayoi_res": 20,
        "b2b_deduct": 10,
        "safety_stock": 100,
        "next_eta": "2027/02/01",
        "next_qty": 500,
        "is_clearance": False,
        "clearance_price": None,
        "has_proposal": True,
        "catch": "新入学・女性防犯・避難時の救助要請に。ピンが抜け切らない安心設計＋LED付。",
        "points": ["90dBの大音量アラーム（生活防水仕様）", "ランドセル・バッグ用ベルト＆カラビナ付属", "夜道に便利なLEDライトボタン搭載"],
        "alt_sku": "DMY-SC01BL",
        "keywords": ["防犯ブザー", "ブザー", "防犯", "90db", "pk", "ピンク"],
        "res_details": [
            {"customer": "ダミー文具卸", "staff": "水原", "source": "弥生確保", "qty": 20, "due": "2027/01/25"},
        ],
    },
    {
        "sku": "DMY-SC01BL",
        "series_id": "SC01",
        "color_code": "BL",
        "color_label": "青(BL)",
        "jan": "4900000401111",
        "name": "大音量90dB 防犯ブザー LED付（BL）",
        "cat": "security",
        "msrp": 1100,
        "std_price": 580,
        "cost": 310,
        "aoyama": 180,
        "nagoya": 100,
        "uninspected": 30,
        "yayoi_res": 10,
        "b2b_deduct": 10,
        "safety_stock": 80,
        "next_eta": "2027/02/01",
        "next_qty": 400,
        "is_clearance": False,
        "clearance_price": None,
        "has_proposal": True,
        "catch": "男の子・通勤ビジネスバッグにも馴染む爽やかなブルー。PKとの取り混ぜ発注が主流。",
        "points": ["90dB大音量＆ピン抜け切り防止", "ランドセル・バッグ両用ベルト付属", "PK/YEとの色取り混ぜ提案も好評"],
        "alt_sku": "DMY-SC01",
        "keywords": ["防犯ブザー", "ブザー", "防犯", "青", "ブルー", "bl"],
        "res_details": [
            {"customer": "ダミー文具卸", "staff": "水原", "source": "弥生確保", "qty": 10, "due": "2027/01/25"},
        ],
    },
    {
        "sku": "DMY-SC01YE",
        "series_id": "SC01",
        "color_code": "YE",
        "color_label": "黄(YE)",
        "jan": "4900000401128",
        "name": "大音量90dB 防犯ブザー LED付（YE）",
        "cat": "security",
        "msrp": 1100,
        "std_price": 580,
        "cost": 310,
        "aoyama": 50,
        "nagoya": 25,
        "uninspected": 0,
        "yayoi_res": 5,
        "b2b_deduct": 0,
        "safety_stock": 60,
        "next_eta": "2027/02/01",
        "next_qty": 300,
        "is_clearance": False,
        "clearance_price": None,
        "has_proposal": False,
        "catch": "通学路の視認性バツグンのセーフティイエロー。学校・PTA一括配布で人気。",
        "points": ["90dB大音量＆生活防水仕様", "遠くから目立つ安全イエローカラー", "現在在庫70個・次回2/1入荷予定"],
        "alt_sku": "DMY-SC01",
        "keywords": ["防犯ブザー", "ブザー", "防犯", "黄", "イエロー", "ye"],
        "res_details": [],
    },
    {
        "sku": "DMY-SC02",
        "series_id": "SC02",
        "color_code": "",
        "color_label": "",
        "jan": "4900000401029",
        "name": "高音アルミ防災ホイッスル（IDカード入）",
        "cat": "security",
        "msrp": 450,
        "std_price": 220,
        "cost": 110,
        "aoyama": 820,
        "nagoya": 480,
        "uninspected": 0,
        "yayoi_res": 60,
        "b2b_deduct": 40,
        "safety_stock": 200,
        "next_eta": "2027/02/15",
        "next_qty": 1000,
        "is_clearance": False,
        "clearance_price": None,
        "has_proposal": False,
        "catch": "軽い息でも遠くへ届く高周波音。内部に緊急連絡先IDカードを収納できる定番品。",
        "points": ["軽量アルミ製・ネックストラップ付属", "緊急時IDカード内蔵（防水パッキン付）", "低単価でセット品の点数アップに最適"],
        "alt_sku": "",
        "keywords": ["ホイッスル", "笛", "防犯", "防災笛", "防災"],
        "res_details": [
            {"customer": "モック商事株式会社", "staff": "水原", "source": "弥生確保", "qty": 60, "due": "2027/01/14"},
        ],
    },
    {
        "sku": "DMY-CL01",
        "series_id": "CL01",
        "color_code": "",
        "color_label": "",
        "jan": "4900000901017",
        "name": "【在庫処分特価】折りたたみLEDデスクライト（旧箱）",
        "cat": "light",
        "msrp": 1980,
        "std_price": 880,
        "cost": 390,
        "aoyama": 210,
        "nagoya": 130,
        "uninspected": 0,
        "yayoi_res": 0,
        "b2b_deduct": 0,
        "safety_stock": 0,
        "next_eta": "",
        "next_qty": 0,
        "is_clearance": True,
        "clearance_price": 460,
        "has_proposal": True,
        "catch": "パッケージ切替のため現品限りの特別卸価格！催事・アウトレット・景品に即戦力。",
        "points": ["旧パッケージ品（中身は現行品と同等品質）", "3段階調光・乾電池/USB両対応で停電時も◎", "340個限定・一括お引取りはさらにご相談可"],
        "alt_sku": "DMY-LT02",
        "keywords": ["処分", "特価", "デスクライト", "ライト", "セール"],
        "res_details": [],
    },
    {
        "sku": "DMY-CL02",
        "series_id": "CL02",
        "color_code": "",
        "color_label": "",
        "jan": "4900000901024",
        "name": "【在庫処分特価】目隠し兼用ポンチョ（旧カラー・BL）",
        "cat": "warmth",
        "msrp": 980,
        "std_price": 450,
        "cost": 210,
        "aoyama": 310,
        "nagoya": 160,
        "uninspected": 0,
        "yayoi_res": 0,
        "b2b_deduct": 0,
        "safety_stock": 0,
        "next_eta": "",
        "next_qty": 0,
        "is_clearance": True,
        "clearance_price": 250,
        "has_proposal": False,
        "catch": "廃番カラーのため在庫一掃プライス！簡易トイレの目隠し・雨具としてセット組に最適。",
        "points": ["透けにくい濃色ブルー・フリーサイズ", "簡易トイレと抱き合わせ提案で高反応", "470個限定・即納出荷OK"],
        "alt_sku": "",
        "keywords": ["処分", "特価", "ポンチョ", "目隠し", "セール"],
        "res_details": [],
    },
]
PRODUCT_MAP = {p["sku"]: p for p in DUMMY_PRODUCTS}

SERIES_VARIANTS = {}
for _p in DUMMY_PRODUCTS:
    if _p.get("color_code"):
        SERIES_VARIANTS.setdefault(_p["series_id"], []).append(_p)

# 朝バッチ事前集計JSON①：得意先ブリーフ
DUMMY_COMPANY_BRIEF = {
    "COMP-A": {
        "month_sales": 2480000,
        "yoy_prev_sales": 2171000,
        "yoy_pct": 114.2,
        "last_order_date": "2026/12/25",
        "last_order_days_ago": 1,
        "avg_margin_pct": 43.2,
        "aliases": ["ダミーブッサン", "だみー", "1001"],
        "trend_6m": [("7月", 185), ("8月", 210), ("9月", 295), ("10月", 220), ("11月", 235), ("12月", 248)],
        "past_estimates": [
            {
                "est_no": "EST-20261118-01",
                "date": "2026/11/18",
                "title": "年末防災フェア定番3品見積",
                "items": [
                    {"sku": "DMY-HY01", "qty": 150, "old_price": 560},
                    {"sku": "DMY-LT02", "qty": 120, "old_price": 800},
                    {"sku": "DMY-WM01", "qty": 200, "old_price": 270},
                ],
            },
            {
                "est_no": "EST-20261029-04",
                "date": "2026/10/29",
                "title": "防犯ブザー色取り混ぜ見積",
                "items": [
                    {"sku": "DMY-SC01", "qty": 100, "old_price": 490},
                    {"sku": "DMY-SC01BL", "qty": 100, "old_price": 490},
                ],
            },
            {
                "est_no": "EST-20260912-02",
                "date": "2026/09/12",
                "title": "防災の日追加補充＆旧箱処分",
                "items": [
                    {"sku": "DMY-WM02", "qty": 80, "old_price": 1020},
                    {"sku": "DMY-CL01", "qty": 60, "old_price": 680},
                ],
            },
        ],
        "stopped_items": [
            {"sku": "DMY-LT01", "days_ago": 58, "avg_qty": 120, "talk": "ペンライト、10月末以来ご注文が空いていますが店頭在庫いかがですか？"},
            {"sku": "DMY-SC02", "days_ago": 74, "avg_qty": 200, "talk": "防災ホイッスル、春の防災コーナー向けにそろそろ補充時期かと思いまして！"},
            {"sku": "DMY-HY05", "days_ago": 49, "avg_qty": 80, "talk": "防臭処理袋、冬場のインフル・衛生売場でも動いていますが切れてませんか？"},
        ],
        "unadopted_items": [
            {"sku": "DMY-WM05", "adopted_cnt": 18, "reason": "耐荷重200kg・防炎モデル。他社ホームセンター系で単価UPヒット中"},
            {"sku": "DMY-LT03", "adopted_cnt": 24, "reason": "停電スマホ充電ニーズで法人・通販ともに導入急増中"},
            {"sku": "DMY-CL01", "adopted_cnt": 6, "reason": "旧箱特価460円（現品340個）。冬の催事ワゴン商材に最適"},
        ],
        "shipments": [
            {
                "order_no": "B2B-2612-8841",
                "status": "delay",
                "step": 2,
                "label": "出荷予定日超過（+2日）",
                "date_info": "出荷予定 12/24 → 確認要",
                "items_summary": "コンパクト防災エアマット × 120個",
                "amount": 122400,
                "source": "スマレジB2B",
                "note": "未検品40個の検品完了待ち（倉庫へ優先確認中）",
            },
            {
                "order_no": "B2B-2612-8910",
                "status": "shipping",
                "step": 2,
                "label": "出荷準備中（本日発送予定）",
                "date_info": "受注 12/25 ／ 出荷予定 12/26",
                "items_summary": "非常用簡易トイレ10回分 × 150個 ほか1品",
                "amount": 133000,
                "source": "スマレジB2B",
                "note": "青山倉庫ピッキング済・14時便出荷予定",
            },
            {
                "order_no": "RES-2612-031",
                "status": "reserved",
                "step": 1,
                "label": "在庫確保中（注文待ち）",
                "date_info": "確保日 12/18 ／ 納入予定 1/10",
                "items_summary": "高輝度アルミLED懐中電灯 × 40個",
                "amount": 32000,
                "source": "弥生確保（水原）",
                "note": "年始セール分として先付け確保中",
            },
            {
                "order_no": "B2B-2612-8602",
                "status": "shipped",
                "step": 3,
                "label": "出荷完了",
                "date_info": "出荷日 12/22（佐川急便）",
                "items_summary": "静音アルミ防寒ブランケット × 200個",
                "amount": 58000,
                "source": "スマレジB2B",
                "note": "納品完了済",
            },
        ],
    },
    "COMP-B": {
        "month_sales": 1120000,
        "yoy_prev_sales": 1265000,
        "yoy_pct": 88.5,
        "last_order_date": "2026/12/19",
        "last_order_days_ago": 7,
        "avg_margin_pct": 44.8,
        "aliases": ["モックショウジ", "もっく", "1002"],
        "trend_6m": [("7月", 125), ("8月", 130), ("9月", 160), ("10月", 128), ("11月", 118), ("12月", 112)],
        "past_estimates": [
            {
                "est_no": "EST-20261105-02",
                "date": "2026/11/05",
                "title": "スリムペンライト2色アソート見積",
                "items": [
                    {"sku": "DMY-LT01", "qty": 80, "old_price": 400},
                    {"sku": "DMY-LT01WH", "qty": 40, "old_price": 420},
                ],
            },
            {
                "est_no": "EST-20261010-01",
                "date": "2026/10/10",
                "title": "簡易トイレ＆ホイッスル定番見積",
                "items": [
                    {"sku": "DMY-HY01", "qty": 100, "old_price": 680},
                    {"sku": "DMY-SC02", "qty": 200, "old_price": 180},
                ],
            },
        ],
        "stopped_items": [
            {"sku": "DMY-HY01", "days_ago": 46, "avg_qty": 100, "talk": "簡易トイレ10回分、先月から発注が空いていますが年末年始分の備蓄いかがですか？"},
            {"sku": "DMY-WM01", "days_ago": 62, "avg_qty": 150, "talk": "静音ブランケット、寒波到来で他社様でも動きが強まっています！"},
        ],
        "unadopted_items": [
            {"sku": "DMY-HY05", "adopted_cnt": 21, "reason": "簡易トイレと併売率64%。セット陳列で客単価アップ"},
            {"sku": "DMY-SC01", "adopted_cnt": 19, "reason": "来春の入学・新生活シーズン向けに今月から商談スタート"},
            {"sku": "DMY-CL02", "adopted_cnt": 4, "reason": "旧カラー処分特価250円。簡易トイレ横のついで買いに◎"},
        ],
        "shipments": [
            {
                "order_no": "B2B-2612-8904",
                "status": "shipping",
                "step": 2,
                "label": "出荷準備中（明日発送予定）",
                "date_info": "受注 12/25 ／ 出荷予定 12/27",
                "items_summary": "スリムLEDペンライト × 80個",
                "amount": 33600,
                "source": "スマレジB2B",
                "note": "名古屋倉庫より出荷手配済",
            },
            {
                "order_no": "B2B-2612-8490",
                "status": "shipped",
                "step": 3,
                "label": "出荷完了",
                "date_info": "出荷日 12/19",
                "items_summary": "高音アルミ防災ホイッスル × 300個",
                "amount": 54000,
                "source": "スマレジB2B",
                "note": "納品完了済",
            },
        ],
    },
    "COMP-C": {
        "month_sales": 4350000,
        "yoy_prev_sales": 3430000,
        "yoy_pct": 126.8,
        "last_order_date": "2026/12/26",
        "last_order_days_ago": 0,
        "avg_margin_pct": 39.5,
        "aliases": ["サンプルボウサイ", "ぼうさい", "1003"],
        "trend_6m": [("7月", 310), ("8月", 340), ("9月", 480), ("10月", 390), ("11月", 410), ("12月", 435)],
        "past_estimates": [
            {
                "est_no": "EST-20261202-07",
                "date": "2026/12/02",
                "title": "法人防災セット用パーツ一式",
                "items": [
                    {"sku": "DMY-HY01", "qty": 200, "old_price": 550},
                    {"sku": "DMY-WM05", "qty": 100, "old_price": 1350},
                    {"sku": "DMY-HY05", "qty": 150, "old_price": 540},
                ],
            },
        ],
        "stopped_items": [
            {"sku": "DMY-SC01", "days_ago": 52, "avg_qty": 180, "talk": "90dB防犯ブザー、年度末の自治体・学校案件向けに在庫押さえましょうか？"},
        ],
        "unadopted_items": [
            {"sku": "DMY-LT03", "adopted_cnt": 24, "reason": "上位防災セットの目玉商材として粗利確保に最適"},
            {"sku": "DMY-CL01", "adopted_cnt": 6, "reason": "現品特価460円。法人ノベルティの予算調整にハマります"},
        ],
        "shipments": [
            {
                "order_no": "B2B-2612-8932",
                "status": "shipping",
                "step": 2,
                "label": "出荷準備中（本日発送予定）",
                "date_info": "受注 12/26 ／ 出荷予定 12/26",
                "items_summary": "高耐久エアマット200kg × 100個 ほか2品",
                "amount": 251000,
                "source": "スマレジB2B",
                "note": "14時便で青山・名古屋分納出荷予定",
            },
            {
                "order_no": "RES-2612-012",
                "status": "reserved",
                "step": 1,
                "label": "在庫確保中（35日経過・要確認）",
                "date_info": "確保日 11/21 ／ 納入予定未定",
                "items_summary": "非常用簡易トイレ10回分 × 80個",
                "amount": 46400,
                "source": "スマレジ確保（1課）",
                "note": "30日超経過中：次回の商談で出荷時期を確認推奨",
            },
        ],
    },
    "COMP-D": {
        "month_sales": 790000,
        "yoy_prev_sales": 763000,
        "yoy_pct": 103.5,
        "last_order_date": "2026/12/23",
        "last_order_days_ago": 3,
        "avg_margin_pct": 47.1,
        "aliases": ["テストガイショウ", "がいしょう", "1004"],
        "trend_6m": [("7月", 65), ("8月", 70), ("9月", 110), ("10月", 82), ("11月", 74), ("12月", 79)],
        "past_estimates": [
            {
                "est_no": "EST-20261120-03",
                "date": "2026/11/20",
                "title": "充電ランタン＆防犯ブザー外商見積",
                "items": [
                    {"sku": "DMY-LT03", "qty": 40, "old_price": 1750},
                    {"sku": "DMY-SC01", "qty": 50, "old_price": 620},
                ],
            },
        ],
        "stopped_items": [
            {"sku": "DMY-WM02", "days_ago": 65, "avg_qty": 40, "talk": "コンパクトエアマット、車載・オフィス向けセットの補充いかがですか？"},
        ],
        "unadopted_items": [
            {"sku": "DMY-HY01", "adopted_cnt": 31, "reason": "オフィス備蓄の必須定番。抗菌・消臭試験書も即日提出可能"},
            {"sku": "DMY-WM05", "adopted_cnt": 18, "reason": "法人総務向けに防炎・200kg高耐久モデルが好評"},
        ],
        "shipments": [
            {
                "order_no": "B2B-2612-8877",
                "status": "shipped",
                "step": 3,
                "label": "出荷完了",
                "date_info": "出荷日 12/23",
                "items_summary": "ソーラー＆手回し充電ランタン × 30個",
                "amount": 54600,
                "source": "スマレジB2B",
                "note": "納品完了済",
            },
        ],
    },
    "STD": {
        "month_sales": 0,
        "yoy_prev_sales": 0,
        "yoy_pct": 0.0,
        "last_order_date": "-",
        "last_order_days_ago": None,
        "avg_margin_pct": 0.0,
        "aliases": [],
        "trend_6m": [],
        "past_estimates": [],
        "stopped_items": [],
        "unadopted_items": [
            {"sku": "DMY-HY01", "adopted_cnt": 31, "reason": "全社売上トップクラス・即納在庫潤沢"},
            {"sku": "DMY-LT02", "adopted_cnt": 28, "reason": "定番200lmライト・提案書1枚PDF完備"},
            {"sku": "DMY-CL01", "adopted_cnt": 6, "reason": "旧箱特価460円（現品限り）"},
        ],
        "shipments": [],
    },
}

# 朝バッチ事前集計JSON②：売上・達成率・TOPランキング ＋ 日中RT本日速報
DUMMY_SALES_SUMMARY = {
    "generated_at": "2026/12/26 08:00",
    "target_month": "2026年12月",
    "sales_max_date": "12/25計上分まで",
    "bizday_progress_pct": 85.0,
    "freshness_sales": "朝8:00(12/25計上迄)",
    "freshness_rt": "12:30",
    "today_pulse": {
        "b2b_orders": 14,
        "b2b_amount": 1285000,
        "amz_orders": 42,
        "amz_amount": 218000,
    },
    "scopes": {
        "all": {
            "label": "全社合計（2026年12月）",
            "sales_confirmed": 26420000,
            "b2b_unshipped": 4180000,
            "target": 32000000,
            "yoy_pct": 108.4,
            "margin_pct": 42.6,
            "fiscal_ytd_sales": 284500000,
            "fiscal_ytd_target": 275000000,
            "down_customers": [
                {"cid": "COMP-B", "sales": 1120000, "prev_sales": 1265000, "yoy": 88.5, "diff": -145000},
            ],
            "top_customers": [
                {"cid": "COMP-C", "sales": 4350000, "yoy": 126.8, "unship": 251000},
                {"cid": "COMP-A", "sales": 2480000, "yoy": 114.2, "unship": 255400},
                {"cid": "COMP-B", "sales": 1120000, "yoy": 88.5, "unship": 33600},
                {"cid": "COMP-D", "sales": 790000, "yoy": 103.5, "unship": 0},
            ],
            "top_products": [
                {"sku": "DMY-HY01", "qty": 3420, "sales": 2120400, "yoy": 131.5},
                {"sku": "DMY-LT02", "qty": 1860, "sales": 1488000, "yoy": 112.0},
                {"sku": "DMY-WM05", "qty": 840, "sales": 1218000, "yoy": 145.2},
                {"sku": "DMY-SC01", "qty": 1950, "sales": 994500, "yoy": 104.8},
                {"sku": "DMY-WM01", "qty": 2980, "sales": 864200, "yoy": 96.4},
            ],
            "new_products": [
                {"sku": "DMY-WM05", "launch": "2026/09", "adopted": 18, "qty": 840},
                {"sku": "DMY-HY05", "launch": "2026/10", "adopted": 21, "qty": 1120},
                {"sku": "DMY-LT03", "launch": "2026/11", "adopted": 24, "qty": 510},
            ],
        },
        "水原": {
            "label": "水原 担当分（2026年12月）",
            "sales_confirmed": 7840000,
            "b2b_unshipped": 1180000,
            "target": 9500000,
            "yoy_pct": 111.2,
            "margin_pct": 43.8,
            "fiscal_ytd_sales": 86200000,
            "fiscal_ytd_target": 82000000,
            "down_customers": [
                {"cid": "COMP-B", "sales": 1120000, "prev_sales": 1265000, "yoy": 88.5, "diff": -145000},
            ],
            "top_customers": [
                {"cid": "COMP-A", "sales": 2480000, "yoy": 114.2, "unship": 255400},
                {"cid": "COMP-B", "sales": 1120000, "yoy": 88.5, "unship": 33600},
            ],
            "top_products": [
                {"sku": "DMY-HY01", "qty": 1280, "sales": 806400, "yoy": 124.0},
                {"sku": "DMY-LT02", "qty": 790, "sales": 632000, "yoy": 118.5},
                {"sku": "DMY-WM01", "qty": 1420, "sales": 411800, "yoy": 102.1},
                {"sku": "DMY-SC01", "qty": 640, "sales": 313600, "yoy": 94.0},
            ],
            "new_products": [
                {"sku": "DMY-HY05", "launch": "2026/10", "adopted": 9, "qty": 420},
                {"sku": "DMY-WM05", "launch": "2026/09", "adopted": 6, "qty": 260},
            ],
        },
        "小泉": {
            "label": "小泉 担当分（2026年12月）",
            "sales_confirmed": 9120000,
            "b2b_unshipped": 1540000,
            "target": 10500000,
            "yoy_pct": 118.6,
            "margin_pct": 41.2,
            "fiscal_ytd_sales": 94800000,
            "fiscal_ytd_target": 91000000,
            "down_customers": [],
            "top_customers": [
                {"cid": "COMP-C", "sales": 4350000, "yoy": 126.8, "unship": 251000},
                {"cid": "COMP-D", "sales": 790000, "yoy": 103.5, "unship": 0},
            ],
            "top_products": [
                {"sku": "DMY-HY01", "qty": 1540, "sales": 893200, "yoy": 138.2},
                {"sku": "DMY-WM05", "qty": 510, "sales": 688500, "yoy": 152.0},
                {"sku": "DMY-LT03", "qty": 320, "sales": 582400, "yoy": 140.0},
            ],
            "new_products": [
                {"sku": "DMY-LT03", "launch": "2026/11", "adopted": 14, "qty": 320},
                {"sku": "DMY-WM05", "launch": "2026/09", "adopted": 12, "qty": 510},
            ],
        },
    },
}


# ==========================================================
# 2. 計算ロジック（会社単価・疑似RT在庫・Spotlight検索・過去見積ガード）
# ==========================================================
def sanitize_client_price(price_val):
    """99999等の未登録異常単価・0円以下がお客様画面や見積PNGへ出ないよう強制ガード"""
    try:
        p = int(price_val or 0)
    except Exception:
        return 0, False
    if p <= 0 or p >= 90000:
        return 0, False
    return p, True


def format_client_price_text(price_val):
    p, ok = sanitize_client_price(price_val)
    return f"¥{p:,}" if ok else "別途お見積"


def get_company_unit_price(prod, company):
    if prod.get("is_clearance") and prod.get("clearance_price"):
        p, ok = sanitize_client_price(prod["clearance_price"])
        return p, ("処分特価" if ok else "要お見積")
    sp = company.get("special_prices", {})
    if prod["sku"] in sp:
        p, ok = sanitize_client_price(sp[prod["sku"]])
        return p, ("御社特値" if ok else "要お見積")
    rate = float(company.get("rate", 1.0))
    raw_p = int(prod["std_price"]) if abs(rate - 1.0) < 1e-6 else int(round(prod["std_price"] * rate / 10.0) * 10)
    p, ok = sanitize_client_price(raw_p)
    lbl = ("標準卸" if abs(rate - 1.0) < 1e-6 else company["rank"].split("（")[0]) if ok else "要お見積"
    return p, lbl


def calc_stock_status(prod, req_qty=100):
    req_qty = max(1, int(req_qty or 1))
    logi_total = int(prod["aoyama"]) + int(prod["nagoya"])
    free_now = max(0, logi_total - int(prod["yayoi_res"]) - int(prod["b2b_deduct"]))
    free_with_uninsp = free_now + int(prod["uninspected"])
    free_with_eta = free_with_uninsp + int(prod["next_qty"])
    safety_stock = int(prod["safety_stock"])
    safety_warn = (safety_stock > 0) and ((free_with_uninsp - req_qty) < safety_stock)

    if free_now >= req_qty:
        level = "ok"
        badge = "🟢 即納OK"
        client_eta = "最短当日〜翌営業日出荷可"
        bg, fg, bd = "#ecfdf5", "#065f46", "#6ee7b7"
    elif free_with_uninsp >= req_qty:
        level = "check"
        badge = "🟡 要検品確認"
        client_eta = "1〜2営業日以内の出荷目安（検品後）"
        bg, fg, bd = "#fffbeb", "#b45309", "#fcd34d"
    elif prod["next_qty"] > 0 and free_with_eta >= req_qty:
        level = "split"
        badge = "🟠 分納・入荷待ち"
        client_eta = f"先出し{free_now:,}個即納／残は{prod['next_eta']}入荷後" if free_now > 0 else f"{prod['next_eta']}入荷後の出荷"
        bg, fg, bd = "#fff7ed", "#c2410c", "#fdba74"
    else:
        level = "short"
        badge = "🔴 在庫不足"
        client_eta = f"一部納期ご相談（現即納 {free_now:,}個）"
        bg, fg, bd = "#fef2f2", "#b91c1c", "#fca5a5"

    return {
        "req_qty": req_qty,
        "logi_total": logi_total,
        "free_now": free_now,
        "free_with_uninsp": free_with_uninsp,
        "free_with_eta": free_with_eta,
        "safety_warn": safety_warn,
        "level": level,
        "badge": badge,
        "client_eta": client_eta,
        "bg": bg,
        "fg": fg,
        "bd": bd,
    }


def search_spotlight(query_text):
    """iPhone Spotlight方式：会社候補（最大3件）と商品候補（最大5件）を誤爆ゼロで同時抽出"""
    q = unicodedata.normalize("NFKC", str(query_text or "")).strip().lower()
    if not q:
        return [], []

    tokens = [t for t in re.split(r"[\s　]+", q) if t]

    comp_hits = []
    for c in DUMMY_COMPANIES:
        if c["id"] == "STD":
            continue
        aliases = " ".join(DUMMY_COMPANY_BRIEF.get(c["id"], {}).get("aliases", []))
        hay = f"{c['name']} {c['short']} {c['staff']} {c['rank']} {aliases}".lower()
        if all(t in hay for t in tokens):
            comp_hits.append(c)
        if len(comp_hits) >= 3:
            break

    prod_scored = []
    for p in DUMMY_PRODUCTS:
        hay = f"{p['sku']} {p['jan']} {p['name']} {' '.join(p['keywords'])} {p['catch']}".lower()
        if all(t in hay for t in tokens):
            sc = 100 if q in p["sku"].lower() else (60 if q in p["name"].lower() else 30)
            prod_scored.append((sc, p))
    prod_scored.sort(key=lambda x: (-x[0], x[1]["sku"]))
    prod_hits = [p for _, p in prod_scored[:5]]
    return comp_hits, prod_hits


def inspect_past_estimate_changes(est_obj, company):
    warnings = []
    latest_items = []
    for it in est_obj.get("items", []):
        p = PRODUCT_MAP.get(it["sku"])
        if not p:
            warnings.append(f"⚠️ 品番 {it['sku']} は現行マスタ未登録（除外）")
            continue
        new_up, p_basis = get_company_unit_price(p, company)
        old_up = int(it["old_price"])
        diff = new_up - old_up
        if diff != 0:
            sign = "+" if diff > 0 else ""
            tag = "処分特価へ変更" if p.get("is_clearance") else "単価改定あり"
            warnings.append(f"⚠️ {p['name']}：{tag}（旧 ¥{old_up:,} → 新 ¥{new_up:,} / {sign}¥{diff:,}）※最新単価を適用")
        latest_items.append({"sku": p["sku"], "qty": int(it["qty"]), "new_price": new_up, "old_price": old_up, "p_basis": p_basis})
    return latest_items, warnings


def parse_query_or_line_text(raw_text):
    txt = unicodedata.normalize("NFKC", str(raw_text or "")).strip()
    if not txt:
        return []

    m_each = re.search(r"各\s*([1-9][0-9,]{0,4})\s*(?:個|本|枚|セット|箱)?", txt)
    default_qty = int(m_each.group(1).replace(",", "")) if m_each else 100

    segments = [s.strip() for s in re.split(r"[\n、,＋+/]+|と(?=\s*[^\s])", txt) if s.strip()]
    results = []
    seen = set()

    for seg in segments:
        seg_l = seg.lower()
        qty = None
        m_q = re.search(r"(?:[×xX*]\s*)?([1-9][0-9,]{0,4})\s*(?:個|本|枚|セット|箱|台|袋)", seg)
        if m_q:
            qty = int(m_q.group(1).replace(",", ""))
        else:
            m_tail = re.search(r"(?:\s|^)([1-9][0-9]{1,4})(?:\s|$)", re.sub(r"DMY-[A-Z]{2}[0-9]{2}[A-Z]{0,2}", "", seg, flags=re.I))
            if m_tail:
                cand_q = int(m_tail.group(1))
                if cand_q not in (10, 30, 90, 120, 200) or "回" not in seg:
                    qty = cand_q
        if qty is None:
            qty = default_qty

        best_prod = None
        best_score = 0
        for p in DUMMY_PRODUCTS:
            if p["sku"] in seen:
                continue
            score = 0
            sku_l = p["sku"].lower()
            if sku_l == seg_l.split()[0] if seg_l.split() else False:
                score += 150
            elif sku_l in seg_l or sku_l.replace("-", "") in seg_l.replace("-", ""):
                score += 100 + len(sku_l)
            if p["jan"] in seg_l:
                score += 120
            name_l = unicodedata.normalize("NFKC", p["name"]).lower()
            for kw in p["keywords"]:
                if kw.lower() in seg_l:
                    score += 20 + len(kw) * 2
            for tok_chk, bonus in [
                ("30回", 35), ("10回", 35), ("200kg", 35), ("高耐久", 35),
                ("ペン", 30), ("懐中電灯", 25), ("ランタン", 35),
                ("シルバー", 40), ("銀", 35), ("レッド", 40), ("赤", 35),
                ("ホワイト", 40), ("白", 35), ("ピンク", 40), ("ブルー", 40), ("青", 35), ("イエロー", 40), ("黄", 35),
            ]:
                if tok_chk in seg_l and tok_chk in name_l:
                    score += bonus
            if p.get("color_code") and p["color_code"].lower() in re.findall(r"[a-z]+", seg_l):
                score += 45
            if score > best_score:
                best_score = score
                best_prod = p

        if best_prod and best_score >= 20:
            results.append({"sku": best_prod["sku"], "qty": max(1, qty)})
            seen.add(best_prod["sku"])

    return results


# ==========================================================
# 3. Pillow 高解像度（幅1000px Retina・拡大文字）見積＆提案書PNG生成エンジン
# ==========================================================
@st.cache_resource
def _resolve_jp_font_paths():
    """Linux（Streamlit Cloud / fonts-noto-cjk .ttc）→ Windows → macOS の順で日本語フォントを安全解決"""
    bold_candidates = [
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
        "/usr/share/fonts/truetype/noto/NotoSansCJK-Bold.ttc",
        "/usr/share/fonts/opentype/noto/NotoSansCJKjp-Bold.otf",
        "/usr/share/fonts/truetype/fonts-japanese-gothic.ttf",
        r"C:\Windows\Fonts\YuGothB.ttc",
        r"C:\Windows\Fonts\meiryob.ttc",
        r"C:\Windows\Fonts\msgothic.ttc",
        "/System/Library/Fonts/Hiragino Sans GB.ttc",
    ]
    reg_candidates = [
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/opentype/noto/NotoSansCJKjp-Regular.otf",
        "/usr/share/fonts/truetype/fonts-japanese-gothic.ttf",
        r"C:\Windows\Fonts\YuGothM.ttc",
        r"C:\Windows\Fonts\meiryo.ttc",
        r"C:\Windows\Fonts\msgothic.ttc",
        "/System/Library/Fonts/Hiragino Sans GB.ttc",
    ]
    b_path = next((p for p in bold_candidates if os.path.exists(p)), None)
    r_path = next((p for p in reg_candidates if os.path.exists(p)), b_path)
    return r_path, b_path


def _load_font(size, bold=False):
    reg_p, bold_p = _resolve_jp_font_paths()
    path = bold_p if bold else reg_p
    if path:
        try:
            return ImageFont.truetype(path, size=size)
        except Exception:
            pass
    return ImageFont.load_default()


def _wrap_text_px(draw, text, font, max_width):
    lines = []
    for para in str(text or "").split("\n"):
        buf = ""
        for ch in para:
            if draw.textlength(buf + ch, font=font) <= max_width:
                buf += ch
            else:
                if buf:
                    lines.append(buf)
                buf = ch
        if buf or not para:
            lines.append(buf)
    return lines or [""]


def _draw_rounded_box(draw, xy, radius=18, fill="#ffffff", outline=None, width=2):
    draw.rounded_rectangle(xy, radius=radius, fill=fill, outline=outline, width=width)


def _strip_emoji_for_pil(text):
    rep = {
        "🟢 ": "● ", "🟡 ": "▲ ", "🟠 ": "◆ ", "🔴 ": "■ ",
        "🟢": "●", "🟡": "▲", "🟠": "◆", "🔴": "■",
        "🏷️ ": "", "💡 ": "", "🚽 ": "", "🛏️ ": "", "🚨 ": "",
    }
    out = str(text or "")
    for k, v in rep.items():
        out = out.replace(k, v)
    return out


def generate_quote_png_bytes(company_name, client_rows):
    W = 1000
    today_str = datetime.now().strftime("%Y/%m/%d")
    valid_str = (datetime.now() + timedelta(days=14)).strftime("%Y/%m/%d")
    is_single = (len(client_rows) == 1)

    f_hdr_sub = _load_font(28, bold=True)
    f_hdr_main = _load_font(46, bold=True)
    f_hdr_co = _load_font(26, bold=False)
    f_sec = _load_font(30, bold=True)
    f_prod = _load_font(40 if is_single else 35, bold=True)
    f_sku = _load_font(27, bold=True)
    f_detail = _load_font(30, bold=True)
    f_detail_reg = _load_font(29, bold=False)
    f_price_xl = _load_font(74, bold=True)
    f_price_lg = _load_font(46, bold=True)
    f_badge = _load_font(28, bold=True)
    f_note = _load_font(25, bold=False)

    dummy_img = Image.new("RGB", (W, 100), "#f8fafc")
    dd = ImageDraw.Draw(dummy_img)

    total_ex = sum(int(r["subtotal"]) for r in client_rows)
    total_inc = int(round(total_ex * 1.10))

    if is_single:
        r = client_rows[0]
        name_lines = _wrap_text_px(dd, r["name"], f_prod, W - 120)
        eta_lines = _wrap_text_px(dd, r["client_eta"], f_detail, 390)
        box_h_calc = 250 + max(1, len(eta_lines)) * 42
        H = 218 + (116 + len(name_lines) * 52) + 24 + box_h_calc + 24 + 225 + 150
    else:
        row_heights = []
        for r in client_rows:
            n_lines = _wrap_text_px(dd, r["name"], f_prod, W - 130)
            eta_l = _wrap_text_px(dd, f"納期目安: {r['client_eta']}", f_detail, W - 130)
            row_heights.append(225 + len(n_lines) * 46 + max(1, len(eta_l)) * 40)
        H = 218 + 195 + sum(row_heights) + len(client_rows) * 20 + 155

    img = Image.new("RGB", (W, H), "#f1f5f9")
    draw = ImageDraw.Draw(img)

    draw.rectangle([0, 0, W, 192], fill="#0f766e")
    draw.rectangle([0, 192, W, 200], fill="#14b8a6")
    title_top = "商品単価・納期のご案内" if is_single else "御見積・納期回答（仮）"
    draw.text((44, 24), f"{title_top}  |  {today_str}", fill="#ccfbf1", font=f_hdr_sub)
    to_label = f"{company_name} 様" if "未指定" not in company_name else "お取引先様 御中"
    draw.text((44, 72), to_label, fill="#ffffff", font=f_hdr_main)
    draw.text((44, 142), "旭電機化成株式会社  営業担当", fill="#99f6e4", font=f_hdr_co)

    y = 224
    status_colors = {
        "ok": ("#ecfdf5", "#047857", "#6ee7b7"),
        "check": ("#fffbeb", "#b45309", "#fcd34d"),
        "split": ("#fff7ed", "#c2410c", "#fdba74"),
        "short": ("#fef2f2", "#b91c1c", "#fca5a5"),
    }

    if is_single:
        r = client_rows[0]
        name_lines = _wrap_text_px(draw, r["name"], f_prod, W - 120)
        card_h = 112 + len(name_lines) * 52
        _draw_rounded_box(draw, [36, y, W - 36, y + card_h], radius=24, fill="#ffffff", outline="#cbd5e1", width=2)
        draw.text((62, y + 24), f"品番: {r['sku']}   /   JAN: {r['jan']}", fill="#475569", font=f_sku)
        ny = y + 72
        for nl in name_lines:
            draw.text((62, ny), nl, fill="#0f172a", font=f_prod)
            ny += 52
        y += card_h + 24

        eta_lines = _wrap_text_px(draw, r["client_eta"], f_detail, 390)
        box_h = 248 + max(1, len(eta_lines)) * 42
        _draw_rounded_box(draw, [36, y, 488, y + box_h], radius=24, fill="#ffffff", outline="#0f766e", width=4)
        draw.text((62, y + 26), "御社ご提供単価（税別）", fill="#0f766e", font=f_sec)
        draw.text((62, y + 82), format_client_price_text(r["unit_price"]), fill="#0f172a", font=f_price_xl)
        draw.text((62, y + 186), f"参考上代 ¥{r['msrp']:,}", fill="#334155", font=f_detail)
        draw.text((62, y + 228), "（税別参考価格）", fill="#64748b", font=f_sku)

        s_bg, s_fg, s_bd = status_colors.get(r["level"], ("#f8fafc", "#334155", "#cbd5e1"))
        _draw_rounded_box(draw, [512, y, W - 36, y + box_h], radius=24, fill=s_bg, outline=s_bd, width=4)
        draw.text((538, y + 26), "在庫・ご納期目安", fill=s_fg, font=f_sec)
        draw.text((538, y + 84), _strip_emoji_for_pil(r["badge"]), fill=s_fg, font=f_price_lg)
        ey = y + 162
        for el in eta_lines:
            draw.text((538, ey), el, fill="#0f172a", font=f_detail)
            ey += 42
        y += box_h + 24

        _draw_rounded_box(draw, [36, y, W - 36, y + 216], radius=24, fill="#0f172a", outline="#0f172a", width=2)
        draw.text((64, y + 24), f"ご依頼数量 {r['qty']:,}個 の合計金額目安（税別）", fill="#cbd5e1", font=f_sec)
        draw.text((64, y + 72), f"¥{total_ex:,}", fill="#ffffff", font=f_price_xl)
        draw.text((64, y + 162), f"単価 ¥{r['unit_price']:,} × {r['qty']:,}個   ／   税込目安 ¥{total_inc:,}", fill="#5eead4", font=f_detail)
        y += 238
    else:
        _draw_rounded_box(draw, [36, y, W - 36, y + 186], radius=24, fill="#0f172a", outline="#0f172a", width=2)
        draw.text((64, y + 22), f"合計金額目安（全{len(client_rows)}品目・税別）", fill="#cbd5e1", font=f_sec)
        draw.text((64, y + 66), f"¥{total_ex:,}", fill="#ffffff", font=f_price_xl)
        draw.text((64, y + 146), f"税込合計目安：¥{total_inc:,}", fill="#5eead4", font=f_detail)
        y += 208

        for idx, r in enumerate(client_rows, 1):
            n_lines = _wrap_text_px(draw, r["name"], f_prod, W - 130)
            eta_l = _wrap_text_px(draw, f"納期目安: {r['client_eta']}", f_detail, W - 130)
            rh = 225 + len(n_lines) * 46 + max(1, len(eta_l)) * 40
            _draw_rounded_box(draw, [36, y, W - 36, y + rh], radius=22, fill="#ffffff", outline="#cbd5e1", width=2)
            draw.text((62, y + 22), f"No.{idx}  {r['sku']}  /  JAN:{r['jan']}", fill="#475569", font=f_sku)

            s_bg, s_fg, s_bd = status_colors.get(r["level"], ("#f8fafc", "#334155", "#cbd5e1"))
            badge_txt = _strip_emoji_for_pil(r["badge"])
            bw = int(draw.textlength(badge_txt, font=f_badge)) + 36
            _draw_rounded_box(draw, [W - 58 - bw, y + 14, W - 58, y + 60], radius=14, fill=s_bg, outline=s_bd, width=2)
            draw.text((W - 58 - bw + 18, y + 22), badge_txt, fill=s_fg, font=f_badge)

            ny = y + 72
            for nl in n_lines:
                draw.text((62, ny), nl, fill="#0f172a", font=f_prod)
                ny += 46

            draw.line([62, ny + 8, W - 62, ny + 8], fill="#e2e8f0", width=2)
            up_disp = format_client_price_text(r["unit_price"])
            sub_disp = f"¥{r['subtotal']:,}" if sanitize_client_price(r["unit_price"])[1] else "別途お見積"
            draw.text(
                (62, ny + 22),
                f"単価 {up_disp} × {r['qty']:,}個 ＝ 小計 {sub_disp}",
                fill="#0f172a",
                font=f_sec,
            )
            draw.text((62, ny + 66), f"参考上代 ¥{r['msrp']:,}（税別）", fill="#475569", font=f_detail_reg)
            ey = ny + 108
            for el in eta_l:
                draw.text((62, ey), el, fill=s_fg, font=f_detail)
                ey += 40
            y += rh + 20

    draw.line([44, y + 6, W - 44, y + 6], fill="#cbd5e1", width=2)
    draw.text((44, y + 22), f"※ 表示価格は税別です。本ご案内の有効目安：{valid_str} まで", fill="#475569", font=f_note)
    draw.text((44, y + 58), "※ 在庫は流動的のため、ご発注確定時に正式確保いたします。", fill="#475569", font=f_note)
    draw.text((44, y + 94), "※ 正式な社印付き御見積書が必要な際はお申し付けください。", fill="#64748b", font=f_note)

    out = io.BytesIO()
    img.save(out, format="PNG", optimize=True)
    return out.getvalue()


def generate_proposal_sheet_png_bytes(prod, company_name, unit_price, stock_info):
    W, H = 960, 860
    img = Image.new("RGB", (W, H), "#ffffff")
    draw = ImageDraw.Draw(img)

    f_tag = _load_font(28, bold=True)
    f_title = _load_font(40, bold=True)
    f_catch = _load_font(28, bold=False)
    f_sec = _load_font(29, bold=True)
    f_body = _load_font(28, bold=False)
    f_price = _load_font(60, bold=True)
    f_small = _load_font(26, bold=True)

    hdr_color = "#dc2626" if prod["is_clearance"] else "#0f766e"
    draw.rectangle([0, 0, W, 142], fill=hdr_color)
    tag_txt = "在庫一掃・特別ご提案シート" if prod["is_clearance"] else "新商品・主力品 ご提案シート（1ページ抜粋）"
    draw.text((42, 24), tag_txt, fill="#ffffff", font=f_tag)
    to_txt = f"{company_name} 様向けご案内" if "未指定" not in company_name else "お取引先様 向けご案内"
    draw.text((42, 76), to_txt, fill="#e2e8f0", font=f_body)

    y = 166
    draw.text((42, y), f"品番: {prod['sku']}  /  JAN: {prod['jan']}", fill="#475569", font=f_small)
    y += 40
    for nl in _wrap_text_px(draw, prod["name"], f_title, W - 84):
        draw.text((42, y), nl, fill="#0f172a", font=f_title)
        y += 52

    y += 10
    c_lines = _wrap_text_px(draw, prod["catch"], f_catch, W - 120)
    ch = 38 + len(c_lines) * 40
    _draw_rounded_box(draw, [42, y, W - 42, y + ch], radius=18, fill="#f8fafc", outline="#cbd5e1", width=2)
    cy = y + 20
    for cl in c_lines:
        draw.text((62, cy), cl, fill="#1e293b", font=f_catch)
        cy += 40
    y += ch + 26

    draw.text((42, y), "おすすめポイント", fill=hdr_color, font=f_sec)
    y += 44
    for idx, pt in enumerate(prod["points"], 1):
        for pl in _wrap_text_px(draw, f"{idx}. {pt}", f_body, W - 104):
            draw.text((52, y), pl, fill="#0f172a", font=f_body)
            y += 42

    y = max(y + 18, 610)
    _draw_rounded_box(draw, [42, y, W - 42, y + 206], radius=20, fill="#f0fdfa", outline="#0f766e", width=4)
    draw.text((68, y + 22), "御社ご提供下代（税別）", fill="#0f766e", font=f_sec)
    draw.text((68, y + 66), f"¥{unit_price:,}", fill="#0f172a", font=f_price)
    draw.text((68, y + 148), f"参考上代 ¥{prod['msrp']:,}（税別）", fill="#334155", font=f_small)
    draw.text((500, y + 32), _strip_emoji_for_pil(stock_info["badge"]), fill="#047857", font=f_title)
    eta_p = _wrap_text_px(draw, stock_info["client_eta"], f_small, 390)
    ey = y + 96
    for el in eta_p:
        draw.text((500, ey), el, fill="#1e293b", font=f_small)
        ey += 36

    out = io.BytesIO()
    img.save(out, format="PNG", optimize=True)
    return out.getvalue()


def build_reply_texts(company, rows_enriched):
    to_hdr = f"{company['name']}\nご担当者様\n\n" if company["id"] != "STD" else ""
    lines_cli = [
        f"{to_hdr}お疲れ様です！お問い合わせありがとうございます。",
        "ご提供単価と現在の在庫・納期目安をご案内いたします。",
        "",
    ]
    lines_int = [
        "【在庫確保依頼】（外出先より・弥生/スマレジ正規登録お願い）",
        f"得意先：{company['name']}（担当：{company['staff']}）",
        "",
    ]
    total_ex = 0
    for r in rows_enriched:
        total_ex += r["subtotal"]
        lines_cli.append(f"■ {r['name']}（{r['sku']}）")
        lines_cli.append(f"  御社単価：¥{r['unit_price']:,}（税別） × {r['qty']:,}個 ＝ ¥{r['subtotal']:,}")
        lines_cli.append(f"  納期目安：{r['client_eta']}")
        lines_cli.append("")
        lines_int.append(
            f"・{r['sku']} {r['name']} × {r['qty']:,}個（単価¥{r['unit_price']:,}）"
            f" / 即納フリー:{r['free_now']:,} 未検品:{r['uninspected']:,}"
        )

    lines_cli.append(f"合計金額目安：¥{total_ex:,}（税別）／ 税込目安 ¥{int(round(total_ex * 1.10)):,}")
    lines_cli.append("※在庫は流動的ですので、ご確定の際はすぐ確保手配いたします。")
    lines_cli.append("よろしくお願いいたします！")

    lines_int.append(f"\n合計：¥{total_ex:,}（税別）")
    lines_int.append("※お手数ですが弥生またはスマレジ在庫確保への登録をお願いします。")
    return "\n".join(lines_cli), "\n".join(lines_int)


def build_client_row(prod, qty, company, override_price=None):
    if override_price is not None:
        up, ok = sanitize_client_price(override_price)
        p_basis = "前回単価維持" if ok else "要お見積"
    else:
        up, p_basis = get_company_unit_price(prod, company)
    stk = calc_stock_status(prod, qty)
    client_row = {
        "sku": prod["sku"],
        "jan": prod["jan"],
        "name": prod["name"],
        "msrp": prod["msrp"],
        "unit_price": up,
        "qty": qty,
        "subtotal": up * qty,
        "badge": stk["badge"],
        "client_eta": stk["client_eta"],
        "level": stk["level"],
    }
    enriched_row = {
        **client_row,
        "p_basis": p_basis,
        "free_now": stk["free_now"],
        "uninspected": prod["uninspected"],
        "stk": stk,
        "prod": prod,
    }
    return client_row, enriched_row


# ==========================================================
# 4. 弥生・スマレジ在庫確保の内訳ポップアップ（読み取り専用）
# ==========================================================
@st.dialog("🔒 在庫確保の内訳（誰の確保か）")
def show_reservation_detail_dialog(sku):
    prod = PRODUCT_MAP.get(sku)
    if not prod:
        st.info("商品が見つかりません。")
        return
    st.markdown(f"**{prod['name']}**（`{prod['sku']}`）")
    st.caption(f"現在の確保合計：**{prod['yayoi_res']:,}個**（閲覧専用）")
    details = prod.get("res_details") or []
    if not details:
        st.info("現在、他社の在庫確保明細はありません。")
        return

    rows_html = ""
    for d in details:
        due_style = "color:#dc2626;font-weight:800;" if ("経過" in d["due"] or "未定" in d["due"]) else "color:#475569;"
        rows_html += (
            f"<div style='border:1px solid #e2e8f0;border-radius:12px;padding:10px 12px;margin-bottom:8px;background:#f8fafc;'>"
            f"  <div style='display:flex;justify-content:space-between;align-items:center;gap:8px;'>"
            f"    <span style='font-size:0.95rem;font-weight:800;color:#0f172a;'>{_html.escape(d['customer'])}</span>"
            f"    <span style='font-size:1.05rem;font-weight:900;color:#dc2626;white-space:nowrap;'>{d['qty']:,}個</span>"
            f"  </div>"
            f"  <div style='display:flex;justify-content:space-between;flex-wrap:wrap;gap:4px;font-size:0.84rem;margin-top:4px;'>"
            f"    <span style='color:#334155;'>担当：<b>{_html.escape(d['staff'])}</b>（{_html.escape(d['source'])}）</span>"
            f"    <span style='{due_style}'>納入予定：{_html.escape(d['due'])}</span>"
            f"  </div>"
            f"</div>"
        )
    st.markdown(rows_html, unsafe_allow_html=True)
    st.caption("※二重管理事故防止のため閲覧専用です。新規確保は下の『確保依頼文』をコピーして事務へご依頼ください。")


def main():
    st.set_page_config(
        page_title="スマホ版営業ダッシュボード（ダミーモック）",
        page_icon="📱",
        layout="centered",
        initial_sidebar_state="collapsed",
    )

    # ==========================================================
    # 5. セッション初期化（?staff=〇〇 マイURL対応）
    # ==========================================================
    def _get_initial_staff():
        try:
            qp = st.query_params.get("staff", "")
            if qp in STAFF_LIST:
                return qp
        except Exception:
            pass
        return STAFF_LIST[0]


    if "pocket_staff" not in st.session_state:
        st.session_state["pocket_staff"] = _get_initial_staff()
    if "pocket_sales_scope" not in st.session_state:
        st.session_state["pocket_sales_scope"] = "self"  # "self" | "all"
    if "pocket_company_id" not in st.session_state:
        st.session_state["pocket_company_id"] = "COMP-A" if st.session_state["pocket_staff"] == "水原" else "COMP-C"
    if "pocket_client_mode" not in st.session_state:
        st.session_state["pocket_client_mode"] = False
    if "pocket_active_tab" not in st.session_state:
        st.session_state["pocket_active_tab"] = "quote"  # "quote" | "brief" | "sales" | "catalog"
    if "pocket_input_mode" not in st.session_state:
        st.session_state["pocket_input_mode"] = "search"
    if "pocket_query_text" not in st.session_state:
        st.session_state["pocket_query_text"] = "高輝度アルミLED懐中電灯 150個"
    if "pocket_spotlight_text" not in st.session_state:
        st.session_state["pocket_spotlight_text"] = ""
    if "pocket_cart" not in st.session_state:
        st.session_state["pocket_cart"] = {}
    if "pocket_cat_filter" not in st.session_state:
        st.session_state["pocket_cat_filter"] = "all"
    if "pocket_open_proposal_sku" not in st.session_state:
        st.session_state["pocket_open_proposal_sku"] = None
    if "pocket_show_cart_png" not in st.session_state:
        st.session_state["pocket_show_cart_png"] = False
    if "pocket_reissue_warnings" not in st.session_state:
        st.session_state["pocket_reissue_warnings"] = []
    if "pocket_reissue_title" not in st.session_state:
        st.session_state["pocket_reissue_title"] = ""
    if "pocket_reissue_old_prices" not in st.session_state:
        st.session_state["pocket_reissue_old_prices"] = {}
    if "pocket_reissue_price_mode" not in st.session_state:
        st.session_state["pocket_reissue_price_mode"] = "latest"  # "latest" | "keep_old"

    # 🌿 お客様モード鉄壁ガード：客先・売上タブにいた場合は即カタログへ強制退避
    is_client_mode = bool(st.session_state["pocket_client_mode"])
    if is_client_mode and st.session_state["pocket_active_tab"] in ("brief", "sales"):
        st.session_state["pocket_active_tab"] = "catalog"

    cur_staff = st.session_state["pocket_staff"]
    company = COMPANY_MAP[st.session_state["pocket_company_id"]]
    accent_color = "#0f766e" if is_client_mode else "#1e3a8a"


    # ==========================================================
    # 6. 0ベース・iPhone実機最適化CSS（大きめ文字 ＋ 横スライド完全防止）
    # ==========================================================
    st.markdown(
        f"""
        <style>
          html, body, [data-testid="stAppViewContainer"], [data-testid="stMain"], section.main {{
            background: #eef2f6 !important;
            overflow-x: hidden !important;
            overflow-x: clip !important;
            max-width: 100vw !important;
            touch-action: pan-y !important;
          }}
          * {{
            box-sizing: border-box !important;
          }}
          [data-testid="stHeader"], [data-testid="stToolbar"], footer {{
            display: none !important;
          }}
          .block-container {{
            max-width: 440px !important;
            width: 100% !important;
            padding: 0.55rem 0.72rem 2.4rem 0.72rem !important;
            background: #ffffff !important;
            min-height: 100vh;
            box-shadow: 0 8px 30px rgba(15, 23, 42, 0.08);
            border-top: 4px solid {accent_color};
            overflow-x: hidden !important;
            overflow-x: clip !important;
          }}
          @media (max-width: 520px) {{
            html, body, [data-testid="stAppViewContainer"], [data-testid="stMain"], section.main {{
              background: #ffffff !important;
            }}
            .block-container {{
              max-width: 100vw !important;
              width: 100vw !important;
              padding: 0.45rem 0.65rem 2.2rem 0.65rem !important;
              box-shadow: none !important;
            }}
          }}

          input, textarea, select {{
            font-size: 16px !important;
          }}
          pre, code {{
            white-space: pre-wrap !important;
            word-break: break-word !important;
            overflow-x: hidden !important;
            font-size: 0.88rem !important;
          }}
          [data-testid="stImage"] img {{
            max-width: 100% !important;
            height: auto !important;
            border-radius: 12px;
          }}

          div[data-testid="stHorizontalBlock"] {{
            flex-direction: row !important;
            flex-wrap: nowrap !important;
            gap: 0.34rem !important;
            align-items: center !important;
            width: 100% !important;
            max-width: 100% !important;
            overflow: hidden !important;
          }}
          div[data-testid="stHorizontalBlock"] > div[data-testid="stColumn"] {{
            min-width: 0 !important;
            width: auto !important;
          }}
          div[data-testid="stHorizontalBlock"] > div[data-testid="stColumn"] > div {{
            gap: 0.25rem !important;
          }}

          /* スマホ親指向け 大きめボタン（14px・高さ42px統一・1行固定） */
          .stButton > button, .stDownloadButton > button {{
            border-radius: 12px !important;
            font-weight: 700 !important;
            font-size: 0.85rem !important;
            padding: 0.30rem 0.32rem !important;
            min-height: 2.65rem !important;
            height: 2.65rem !important;
            line-height: 1.15 !important;
            white-space: nowrap !important;
            overflow: hidden !important;
            text-overflow: ellipsis !important;
          }}
          .stButton > button p, .stDownloadButton > button p {{
            font-size: 0.85rem !important;
            white-space: nowrap !important;
            overflow: hidden !important;
            text-overflow: ellipsis !important;
            margin: 0 !important;
          }}
          .stButton > button[kind="primary"] {{
            background-color: {accent_color} !important;
            border-color: {accent_color} !important;
            color: #ffffff !important;
          }}

          .pk-title {{
            font-size: 1.14rem;
            font-weight: 900;
            color: #0f172a;
            letter-spacing: -0.02em;
            line-height: 1.25;
          }}
          .pk-fresh-bar {{
            display: flex;
            justify-content: space-between;
            align-items: center;
            flex-wrap: wrap;
            gap: 4px;
            background: #f8fafc;
            border: 1px solid #e2e8f0;
            border-radius: 9px;
            padding: 5px 9px;
            margin: 4px 0 7px 0;
            font-size: 0.78rem;
            color: #475569;
            font-weight: 700;
          }}
          .pk-client-banner {{
            background: linear-gradient(135deg, #0f766e 0%, #0d9488 100%);
            color: #ffffff;
            border-radius: 14px;
            padding: 12px 14px;
            margin: 4px 0 8px 0;
            width: 100%;
            max-width: 100%;
            overflow: hidden;
          }}
          .pk-card {{
            background: #ffffff;
            border: 1px solid #cbd5e1;
            border-radius: 16px;
            padding: 13px 13px;
            margin-bottom: 10px;
            box-shadow: 0 2px 6px rgba(15, 23, 42, 0.04);
            width: 100%;
            max-width: 100%;
            overflow: hidden;
          }}
          .pk-card-delay {{
            background: #fef2f2;
            border: 1.5px solid #fca5a5;
            border-radius: 16px;
            padding: 13px 13px;
            margin-bottom: 10px;
            width: 100%;
            max-width: 100%;
            overflow: hidden;
          }}
          .pk-pulse-bar {{
            background: linear-gradient(135deg, #0f172a 0%, #1e3a8a 100%);
            color: #ffffff;
            border-radius: 14px;
            padding: 11px 13px;
            margin-bottom: 10px;
            width: 100%;
            max-width: 100%;
            overflow: hidden;
          }}
          .pk-prog-track {{
            width: 100%;
            height: 12px;
            background: #e2e8f0;
            border-radius: 999px;
            overflow: hidden;
            margin-top: 8px;
          }}
          .pk-prog-fill {{
            height: 100%;
            border-radius: 999px;
            background: linear-gradient(90deg, #1d4ed8 0%, #10b981 100%);
          }}
          .pk-section-title {{
            font-size: 0.92rem;
            font-weight: 800;
            color: #334155;
            margin: 12px 0 6px 2px;
          }}
          .pk-badge {{
            display: inline-block;
            font-size: 0.80rem;
            font-weight: 800;
            padding: 3px 9px;
            border-radius: 999px;
            border: 1px solid transparent;
            white-space: nowrap;
          }}
          .pk-grid-2 {{
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 8px;
            margin-top: 9px;
          }}
          .pk-mini-box {{
            background: #f8fafc;
            border: 1px solid #e2e8f0;
            border-radius: 12px;
            padding: 9px 10px;
            min-width: 0;
          }}
          .pk-mini-lbl {{
            font-size: 0.84rem;
            color: #475569;
            font-weight: 700;
          }}
          .pk-mini-val {{
            font-size: 1.48rem;
            font-weight: 900;
            color: #0f172a;
            margin-top: 2px;
            line-height: 1.2;
          }}
          .pk-inv-hero {{
            display: flex;
            justify-content: space-between;
            align-items: baseline;
            flex-wrap: wrap;
            gap: 6px;
            background: #f0f9ff;
            border: 1.5px solid #7dd3fc;
            border-radius: 12px;
            padding: 10px 12px;
            margin-top: 10px;
          }}
          .pk-inv-grid-2x2 {{
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 6px;
            margin-top: 7px;
          }}
          .pk-inv-cell {{
            background: #f8fafc;
            border: 1px solid #e2e8f0;
            border-radius: 10px;
            padding: 8px 10px;
            display: flex;
            justify-content: space-between;
            align-items: center;
          }}
          .pk-inv-cell-lbl {{
            font-size: 0.80rem;
            color: #475569;
            font-weight: 700;
            line-height: 1.2;
          }}
          .pk-inv-cell-sub {{
            font-size: 0.72rem;
            color: #64748b;
            margin-top: 1px;
          }}
          .pk-inv-cell-val {{
            font-size: 1.12rem;
            font-weight: 900;
            color: #0f172a;
            white-space: nowrap;
          }}
          .pk-inv-strip {{
            display: flex;
            flex-wrap: wrap;
            gap: 8px;
            align-items: center;
            background: #f0f9ff;
            border: 1px solid #bae6fd;
            border-radius: 10px;
            padding: 7px 10px;
            margin-top: 8px;
            font-size: 0.84rem;
            color: #1e293b;
            font-weight: 700;
          }}
          .pk-spot-box {{
            background: #f8fafc;
            border: 1.5px solid #93c5fd;
            border-radius: 14px;
            padding: 10px 11px;
            margin: 6px 0 10px 0;
          }}
          .pk-steps {{
            display: flex;
            align-items: center;
            gap: 5px;
            margin: 10px 0 6px 0;
          }}
          .pk-step-dot {{
            flex: 1;
            height: 7px;
            border-radius: 999px;
            background: #e2e8f0;
          }}
          .pk-step-on-blue {{ background: #2563eb; }}
          .pk-step-on-green {{ background: #10b981; }}
          .pk-step-on-red {{ background: #dc2626; }}
          .pk-step-on-amber {{ background: #f59e0b; }}
          .pk-bars {{
            display: flex;
            align-items: flex-end;
            justify-content: space-between;
            height: 64px;
            gap: 6px;
            margin-top: 12px;
            padding: 0 4px;
          }}
          .pk-bar-col {{
            flex: 1;
            display: flex;
            flex-direction: column;
            align-items: center;
          }}
          .pk-bar-fill {{
            width: 100%;
            max-width: 32px;
            border-radius: 6px 6px 2px 2px;
            background: #bfdbfe;
          }}
          .pk-bar-cur {{ background: #1d4ed8; }}
          .pk-bar-lbl {{
            font-size: 0.76rem;
            color: #475569;
            margin-top: 4px;
            font-weight: 700;
          }}
          .pk-divider {{
            height: 1px;
            background: #e2e8f0;
            margin: 10px 0;
          }}
        </style>
        """,
        unsafe_allow_html=True,
    )


    # ==========================================================
    # 7. 共通コールバック ＆ 全タブ共通「🛍️ 見積カゴ」パネル
    # ==========================================================
    def _set_company(cid):
        st.session_state["pocket_company_id"] = cid
        st.session_state["pocket_show_cart_png"] = False
        st.session_state["pocket_reissue_warnings"] = []
        st.session_state["pocket_reissue_title"] = ""
        st.session_state["pocket_reissue_old_prices"] = {}
        st.session_state["pocket_reissue_price_mode"] = "latest"


    def _go_company_brief(cid):
        _set_company(cid)
        st.session_state["pocket_active_tab"] = "brief"
        st.session_state["pocket_spotlight_text"] = ""


    def _go_product_quote(sku, qty=100):
        st.session_state["pocket_active_tab"] = "quote"
        st.session_state["pocket_input_mode"] = "search"
        st.session_state["pocket_query_text"] = f"{sku} {qty}個"
        st.session_state["pocket_show_cart_png"] = False
        st.session_state["pocket_spotlight_text"] = ""


    def _set_spotlight(txt):
        st.session_state["pocket_spotlight_text"] = txt


    def _toggle_client_mode():
        nxt = not st.session_state["pocket_client_mode"]
        st.session_state["pocket_client_mode"] = nxt
        st.session_state["pocket_spotlight_text"] = ""
        if nxt and st.session_state["pocket_active_tab"] in ("brief", "sales"):
            st.session_state["pocket_active_tab"] = "catalog"


    def _add_to_cart(sku, qty=100):
        cart = st.session_state["pocket_cart"]
        cart[sku] = max(1, int(qty or 100))
        st.session_state["pocket_reissue_warnings"] = []
        st.session_state["pocket_reissue_title"] = ""


    def _toggle_cart(sku, default_qty=100):
        cart = st.session_state["pocket_cart"]
        if cart.get(sku, 0) > 0:
            cart.pop(sku, None)
        else:
            cart[sku] = max(1, int(default_qty or 100))
        st.session_state["pocket_show_cart_png"] = False


    def _adj_cart_qty(sku, delta):
        cart = st.session_state["pocket_cart"]
        nxt = int(cart.get(sku, 0)) + delta
        if nxt <= 0:
            cart.pop(sku, None)
        else:
            cart[sku] = nxt


    def render_shared_cart_panel(key_prefix):
        cart = st.session_state["pocket_cart"]
        active_skus = [s for s, q in cart.items() if q > 0 and s in PRODUCT_MAP]
        if not active_skus:
            return

        old_price_map = st.session_state.get("pocket_reissue_old_prices") or {}
        keep_old = (st.session_state.get("pocket_reissue_price_mode") == "keep_old") and bool(old_price_map)

        def _eff_price(sku_k):
            if keep_old and sku_k in old_price_map:
                return sanitize_client_price(old_price_map[sku_k])[0]
            return get_company_unit_price(PRODUCT_MAP[sku_k], company)[0]

        total_cart = sum(_eff_price(s) * cart[s] for s in active_skus)
        reissue_title = st.session_state.get("pocket_reissue_title", "")
        title_sub = f"（{reissue_title}）" if reissue_title else ""

        st.markdown(
            f"""
            <div style="background:#0f172a;color:#ffffff;border-radius:14px;padding:11px 13px;margin-bottom:7px;width:100%;max-width:100%;overflow:hidden;">
              <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:4px;">
                <div style="font-size:0.92rem;font-weight:800;">🛍️ 見積カゴ：{len(active_skus)}品{_html.escape(title_sub)}</div>
                <div style="font-size:1.05rem;font-weight:900;color:#5eead4;">計 ¥{total_cart:,}</div>
              </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        reissue_warns = st.session_state.get("pocket_reissue_warnings") or []
        if reissue_warns:
            st.warning("\n".join(reissue_warns))
            # 単価変更あり時は「最新単価（既定）／前回単価を維持」を1タップ切替可能に
            if old_price_map:
                pm1, pm2 = st.columns(2)
                with pm1:
                    if st.button(
                        "✅ 最新単価を適用",
                        key=f"{key_prefix}_pm_latest",
                        type="primary" if not keep_old else "secondary",
                        use_container_width=True,
                    ):
                        st.session_state["pocket_reissue_price_mode"] = "latest"
                        st.rerun()
                with pm2:
                    if st.button(
                        "↩️ 前回単価を維持",
                        key=f"{key_prefix}_pm_old",
                        type="primary" if keep_old else "secondary",
                        use_container_width=True,
                    ):
                        st.session_state["pocket_reissue_price_mode"] = "keep_old"
                        st.rerun()

        cb1, cb2 = st.columns([2.2, 1.0])
        with cb1:
            is_open = bool(st.session_state["pocket_show_cart_png"])
            if st.button(
                "▲ 見積PNGを閉じる" if is_open else "🖼️ 見積PNGを作る",
                key=f"{key_prefix}_btn_cart_png",
                type="primary",
                use_container_width=True,
            ):
                st.session_state["pocket_show_cart_png"] = not is_open
                st.rerun()
        with cb2:
            if st.button("🗑️ 空にする", key=f"{key_prefix}_btn_cart_clear", use_container_width=True):
                st.session_state["pocket_cart"] = {}
                st.session_state["pocket_show_cart_png"] = False
                st.session_state["pocket_reissue_warnings"] = []
                st.session_state["pocket_reissue_title"] = ""
                st.session_state["pocket_reissue_old_prices"] = {}
                st.session_state["pocket_reissue_price_mode"] = "latest"
                st.rerun()

        if st.session_state["pocket_show_cart_png"]:
            c_rows = []
            c_enr = []
            for s in active_skus:
                ov = old_price_map.get(s) if keep_old else None
                cr, er = build_client_row(PRODUCT_MAP[s], cart[s], company, override_price=ov)
                c_rows.append(cr)
                c_enr.append(er)

            with st.expander("🔢 カゴ内商品の数量調整（±50個）", expanded=False):
                for s in active_skus:
                    p = PRODUCT_MAP[s]
                    cur_q = cart[s]
                    st.markdown(f"<div style='font-size:0.86rem;font-weight:700;color:#0f172a;margin-top:4px;'>{_html.escape(p['name'])}（現在 {cur_q:,}個）</div>", unsafe_allow_html=True)
                    q2, q3 = st.columns(2)
                    with q2:
                        st.button("－50個", key=f"{key_prefix}_cm_{s}", on_click=_adj_cart_qty, args=(s, -50), use_container_width=True)
                    with q3:
                        st.button("＋50個", key=f"{key_prefix}_cp_{s}", on_click=_adj_cart_qty, args=(s, 50), use_container_width=True)

            cart_png = generate_quote_png_bytes(company["name"], c_rows)
            st.image(cart_png, width="stretch")
            st.caption("📱 iPhoneは画像を **長押し → コピー → LINEへ貼付** が最速です")

            cli_t, int_t = build_reply_texts(company, c_enr)
            with st.expander("💬 お客様LINE・メール返信文（コピー）", expanded=False):
                st.code(cli_t, language=None)
            if not is_client_mode:
                with st.expander("🔒 事務への在庫確保依頼文（コピー）", expanded=False):
                    st.code(int_t, language=None)
            st.markdown('<div class="pk-divider"></div>', unsafe_allow_html=True)


    # ==========================================================
    # 8. 共通ヘッダー ＋ Spotlight検索 ＋ 4タブ（お客様モード時は2タブ完全ロック）
    # ==========================================================
    if is_client_mode:
        # 🌿 お客様モード：他社チップ・担当者・鮮度時刻・Spotlight会社候補・客先/売上タブを完全遮断
        st.markdown(
            f"""
            <div class="pk-client-banner">
              <div style="font-size:0.80rem;opacity:0.92;font-weight:700;">🌿 お客様ご提案モード（御社価格表示中）</div>
              <div style="font-size:1.18rem;font-weight:900;margin-top:3px;line-height:1.3;">{_html.escape(company['name'])} 様 専用</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        st.button("🔒 社内モードへ戻す", key="btn_exit_client", on_click=_toggle_client_mode, use_container_width=True)

        # 2タブのみ表示（客先・売上はタブバー自体から完全消去）
        nav_items = [("quote", "見積"), ("catalog", "カタログ")]
    else:
        # 社内モードヘッダー
        h1, h2 = st.columns([1.65, 1.35])
        with h1:
            st.markdown(f"<div class='pk-title'>📱 営業ダッシュボード</div>", unsafe_allow_html=True)
        with h2:
            st.button("🌿 お客様モード", key="btn_enter_client", on_click=_toggle_client_mode, use_container_width=True)

        # 鮮度時刻 ＆ 担当マイURL表示（1行コンパクト）
        st.markdown(
            f"""
            <div class="pk-fresh-bar">
              <span>👤 担当：{cur_staff}</span>
              <span>🕒 売上:{DUMMY_SALES_SUMMARY['freshness_sales']} ／ 在庫・B2B:{DUMMY_SALES_SUMMARY['freshness_rt']}</span>
            </div>
            """,
            unsafe_allow_html=True,
        )

        # 🔍 iPhone Spotlight方式 ユニバーサル検索（強制ジャンプなし・誤爆ゼロ）
        with st.form("spotlight_form", border=False):
            sp1, sp2 = st.columns([2.5, 0.9])
            with sp1:
                sp_in = st.text_input(
                    "Spotlight検索",
                    value=st.session_state["pocket_spotlight_text"],
                    placeholder="🔍 会社名・商品名・品番を一括検索（例：防災）",
                    label_visibility="collapsed",
                )
            with sp2:
                sp_go = st.form_submit_button("検索", type="primary", use_container_width=True)
            if sp_go:
                st.session_state["pocket_spotlight_text"] = sp_in

        # Spotlightお試しチップ（未入力時だけ1行で表示）
        if not st.session_state["pocket_spotlight_text"].strip():
            sc1, sc2 = st.columns(2)
            with sc1:
                st.button("🔍 例：「防災」で探す", key="sp_ex1", on_click=_set_spotlight, args=("防災",), use_container_width=True)
            with sc2:
                st.button("🔍 例：「ライト」で探す", key="sp_ex2", on_click=_set_spotlight, args=("ライト",), use_container_width=True)
        else:
            comp_hits, prod_hits = search_spotlight(st.session_state["pocket_spotlight_text"])
            st.markdown(
                f"<div class='pk-spot-box'>"
                f"<div style='font-size:0.84rem;font-weight:800;color:#1e3a8a;'>🔍「{_html.escape(st.session_state['pocket_spotlight_text'])}」の検索候補（タップで移動）</div>"
                f"</div>",
                unsafe_allow_html=True,
            )
            if comp_hits:
                st.markdown("<div style='font-size:0.82rem;font-weight:800;color:#475569;margin:2px 0 4px 2px;'>🏢 会社候補（タップで『客先』タブへ）</div>", unsafe_allow_html=True)
                for c_h in comp_hits:
                    st.button(
                        f"🏢 {c_h['name']}（{c_h['staff']}）",
                        key=f"sp_c_{c_h['id']}",
                        on_click=_go_company_brief,
                        args=(c_h["id"],),
                        use_container_width=True,
                    )
            if prod_hits:
                st.markdown("<div style='font-size:0.82rem;font-weight:800;color:#475569;margin:6px 0 4px 2px;'>📦 商品候補（タップで『即答』タブへ）</div>", unsafe_allow_html=True)
                for p_h in prod_hits:
                    p_stk = calc_stock_status(p_h, 100)
                    st.button(
                        f"📦 {p_h['name'][:14]}（在庫{p_stk['free_now']:,}）",
                        key=f"sp_p_{p_h['sku']}",
                        on_click=_go_product_quote,
                        args=(p_h["sku"], 100),
                        use_container_width=True,
                    )
            if not comp_hits and not prod_hits:
                st.caption("一致する会社・商品がありませんでした。")
            st.button("✕ 検索候補を閉じる", key="sp_clear", on_click=_set_spotlight, args=("",), use_container_width=True)

        # 選択中の得意先バー（売上タブ以外で表示し、4タブ全体の文脈をわかりやすく維持）
        if st.session_state["pocket_active_tab"] != "sales":
            all_ids = [c["id"] for c in DUMMY_COMPANIES]
            sel_cid = st.selectbox(
                "選択中の得意先",
                options=all_ids,
                index=all_ids.index(company["id"]),
                format_func=lambda cid: f"🏢 {COMPANY_MAP[cid]['name']} [{COMPANY_MAP[cid]['rank']}]",
                label_visibility="collapsed",
                key="sel_company_box",
            )
            if sel_cid != company["id"]:
                _set_company(sel_cid)
                st.rerun()

        # 4タブ短縮ラベル（375px横1直線で絶対に崩れない2〜4文字）
        nav_items = [("quote", "即答"), ("brief", "客先"), ("sales", "売上"), ("catalog", "カタログ")]

    nav_cols = st.columns(len(nav_items))
    for idx, (tab_key, tab_lbl) in enumerate(nav_items):
        with nav_cols[idx]:
            is_cur = (st.session_state["pocket_active_tab"] == tab_key)
            if st.button(
                tab_lbl,
                key=f"nav_{tab_key}",
                type="primary" if is_cur else "secondary",
                use_container_width=True,
            ):
                st.session_state["pocket_active_tab"] = tab_key
                st.rerun()

    st.markdown('<div class="pk-divider"></div>', unsafe_allow_html=True)


    # ==========================================================
    # 9. タブ1：即答（単価・在庫4箱・色違い・Retina見積PNG）
    # ==========================================================
    def _apply_demo_query(q_text, mode="search"):
        st.session_state["pocket_input_mode"] = mode
        st.session_state["pocket_query_text"] = q_text
        st.session_state["pocket_show_cart_png"] = False


    def render_tab_quote():
        render_shared_cart_panel("tab1")

        m1, m2 = st.columns(2)
        with m1:
            if st.button(
                "🔎 品番・商品名",
                key="mode_search",
                type="primary" if st.session_state["pocket_input_mode"] == "search" else "secondary",
                use_container_width=True,
            ):
                st.session_state["pocket_input_mode"] = "search"
                st.rerun()
        with m2:
            if st.button(
                "📋 LINEコピペ",
                key="mode_paste",
                type="primary" if st.session_state["pocket_input_mode"] == "paste" else "secondary",
                use_container_width=True,
            ):
                st.session_state["pocket_input_mode"] = "paste"
                st.rerun()

        d1, d2, d3 = st.columns(3)
        with d1:
            st.button(
                "🎨 色違い",
                key="demo_q1",
                on_click=_apply_demo_query,
                args=("高輝度アルミLED懐中電灯 150個", "search"),
                use_container_width=True,
            )
        with d2:
            st.button(
                "📋 LINE複数",
                key="demo_q2",
                on_click=_apply_demo_query,
                args=("お疲れ様です！\n非常用簡易トイレ10回分 150個と\n静音ブランケット 100個と\n防犯ブザー 50個\nいくらになりますか？", "paste"),
                use_container_width=True,
            )
        with d3:
            st.button(
                "🟠 不足+代替",
                key="demo_q3",
                on_click=_apply_demo_query,
                args=("コンパクトエアマット 300個", "search"),
                use_container_width=True,
            )

        with st.form("pocket_quote_form", border=False):
            if st.session_state["pocket_input_mode"] == "paste":
                q_val = st.text_area(
                    "取引先からのLINE・メール文面を貼り付け",
                    value=st.session_state["pocket_query_text"],
                    height=105,
                    placeholder="例）非常用トイレ10回分 100個とLED懐中電灯 50個いくらですか？",
                )
            else:
                q_val = st.text_input(
                    "品番・商品名 ＋ 数量",
                    value=st.session_state["pocket_query_text"],
                    placeholder="例）DMY-LT02 150個 / トイレ 200",
                )
            submitted = st.form_submit_button("⚡ 単価・在庫確認 ＆ 見積画像", type="primary", use_container_width=True)
            if submitted:
                st.session_state["pocket_query_text"] = q_val

        parsed = parse_query_or_line_text(st.session_state["pocket_query_text"])
        if not parsed:
            st.warning("該当する商品が見つかりませんでした。商品名（懐中電灯 / トイレ / エアマット等）をお試しください。")
            return

        client_rows = []
        enriched_rows = []
        alt_suggestions = []
        cart = st.session_state["pocket_cart"]

        for idx_r, row in enumerate(parsed):
            prod = PRODUCT_MAP[row["sku"]]
            qty = row["qty"]
            cr, er = build_client_row(prod, qty, company)
            client_rows.append(cr)
            enriched_rows.append(er)
            stk = er["stk"]
            unit_p = er["unit_price"]
            p_basis = er["p_basis"]

            if stk["level"] in ("split", "short") and prod.get("alt_sku"):
                alt_p = PRODUCT_MAP.get(prod["alt_sku"])
                if alt_p:
                    alt_suggestions.append((prod, alt_p, qty))

            margin_html = ""
            warehouse_html = ""
            if not is_client_mode:
                mgn = round((unit_p - prod["cost"]) / unit_p * 100.0, 1) if unit_p > 0 else 0.0
                safety_tag = (
                    f"<div style='background:#fee2e2;color:#dc2626;font-size:0.78rem;font-weight:800;padding:3px 8px;border-radius:8px;margin-top:4px;display:inline-block;'>⚠️ 安全在庫({prod['safety_stock']})割れ注意</div>"
                    if stk["safety_warn"] else ""
                )
                eta_line = (
                    f"🚢 次回入荷：<b>{prod['next_eta']}</b> に <b>+{prod['next_qty']:,}個</b>（入荷込 {stk['free_with_eta']:,}個）"
                    if prod["next_qty"] > 0 else "🚢 次回入荷予定：なし（現品限り）"
                )
                margin_html = f"<div style='font-size:0.78rem;color:#475569;margin-top:3px;font-weight:600;'>原価¥{prod['cost']:,} / 粗利 {mgn:.1f}%</div>"
                warehouse_html = (
                    f"<div class='pk-inv-hero'>"
                    f"  <div>"
                    f"    <div style='font-size:0.80rem;color:#0369a1;font-weight:800;'>✅ 今すぐ出せるフリー在庫</div>"
                    f"    <div style='font-size:1.45rem;font-weight:900;color:#0f172a;line-height:1.15;margin-top:2px;'>{stk['free_now']:,}<span style='font-size:0.88rem;font-weight:700;margin-left:3px;'>個</span></div>"
                    f"    {safety_tag}"
                    f"  </div>"
                    f"  <div style='text-align:right;'>"
                    f"    <div style='font-size:0.78rem;color:#475569;font-weight:700;'>未検品込フリー</div>"
                    f"    <div style='font-size:1.15rem;font-weight:900;color:#0369a1;margin-top:2px;'>{stk['free_with_uninsp']:,}個</div>"
                    f"  </div>"
                    f"</div>"
                    f"<div class='pk-inv-grid-2x2'>"
                    f"  <div class='pk-inv-cell'><div><div class='pk-inv-cell-lbl'>🏭 ロジ在庫</div><div class='pk-inv-cell-sub'>青{prod['aoyama']}/名{prod['nagoya']}</div></div><div class='pk-inv-cell-val'>{stk['logi_total']:,}</div></div>"
                    f"  <div class='pk-inv-cell'><div><div class='pk-inv-cell-lbl'>🛒 スマレジ</div><div class='pk-inv-cell-sub'>当日済+未出荷</div></div><div class='pk-inv-cell-val' style='color:#c2410c;'>-{prod['b2b_deduct']:,}</div></div>"
                    f"  <div class='pk-inv-cell'><div><div class='pk-inv-cell-lbl'>🔒 弥生確保</div><div class='pk-inv-cell-sub'>他社確保分</div></div><div class='pk-inv-cell-val' style='color:#dc2626;'>-{prod['yayoi_res']:,}</div></div>"
                    f"  <div class='pk-inv-cell'><div><div class='pk-inv-cell-lbl'>🔍 未検品</div><div class='pk-inv-cell-sub'>検品待ち</div></div><div class='pk-inv-cell-val' style='color:#0369a1;'>+{prod['uninspected']:,}</div></div>"
                    f"</div>"
                    f"<div style='font-size:0.82rem;color:#334155;margin-top:7px;padding:7px 9px;background:#f8fafc;border-radius:9px;font-weight:600;'>{eta_line}</div>"
                )

            st.markdown(
                f"""
                <div class="pk-card" style="margin-bottom:7px;">
                  <div style="display:flex;justify-content:space-between;align-items:center;gap:6px;flex-wrap:wrap;">
                    <span style="font-size:0.82rem;color:#475569;font-weight:700;">{prod['sku']}</span>
                    <span class="pk-badge" style="background:{stk['bg']};color:{stk['fg']};border-color:{stk['bd']};">{stk['badge']}</span>
                  </div>
                  <div style="font-size:1.05rem;font-weight:800;color:#0f172a;margin-top:5px;line-height:1.35;">
                    {_html.escape(prod['name'])}
                  </div>
                  <div class="pk-grid-2">
                    <div class="pk-mini-box">
                      <div class="pk-mini-lbl">御社単価（{p_basis}）</div>
                      <div class="pk-mini-val" style="color:{accent_color};">¥{unit_p:,}</div>
                      <div style="font-size:0.88rem;color:#334155;font-weight:700;margin-top:3px;">参考上代 ¥{prod['msrp']:,}</div>
                      {margin_html}
                    </div>
                    <div class="pk-mini-box">
                      <div class="pk-mini-lbl">希望 {qty:,}個 小計</div>
                      <div class="pk-mini-val">¥{cr['subtotal']:,}</div>
                      <div style="font-size:0.90rem;color:{stk['fg']};font-weight:800;margin-top:4px;line-height:1.3;">{_html.escape(stk['client_eta'])}</div>
                    </div>
                  </div>
                  {warehouse_html}
                </div>
                """,
                unsafe_allow_html=True,
            )

            # 色違い横並びチップ
            variants = SERIES_VARIANTS.get(prod.get("series_id"), [])
            if len(variants) >= 2:
                st.markdown("<div style='font-size:0.82rem;color:#475569;font-weight:700;margin:2px 0 4px 2px;'>🎨 色違い（タップで切替）</div>", unsafe_allow_html=True)
                v_cols = st.columns(len(variants))
                for v_idx, vp in enumerate(variants):
                    v_stk = calc_stock_status(vp, qty)
                    is_same = (vp["sku"] == prod["sku"])
                    lbl_v = f"{vp['color_code']} {v_stk['free_now']:,}" if not is_client_mode else f"{vp['color_label']}"
                    with v_cols[v_idx]:
                        st.button(
                            lbl_v,
                            key=f"var_{idx_r}_{vp['sku']}",
                            type="primary" if is_same else "secondary",
                            on_click=_apply_demo_query,
                            args=(f"{vp['sku']} {qty}個", "search"),
                            use_container_width=True,
                        )

            # 共通カゴへ追加 ＋ 確保内訳ポップアップ（社内モード限定）
            in_cart = cart.get(prod["sku"], 0) > 0
            show_res_btn = (not is_client_mode) and (prod["yayoi_res"] > 0)
            if show_res_btn:
                ac1, ac2 = st.columns(2)
                with ac1:
                    st.button(
                        f"♥ カゴ済({cart[prod['sku']]})" if in_cart else f"➕ カゴへ({qty})",
                        key=f"qcart_{idx_r}_{prod['sku']}",
                        type="primary" if in_cart else "secondary",
                        on_click=_add_to_cart,
                        args=(prod["sku"], qty),
                        use_container_width=True,
                    )
                with ac2:
                    if st.button(
                        f"🔒 確保内訳({prod['yayoi_res']})",
                        key=f"qres_{idx_r}_{prod['sku']}",
                        use_container_width=True,
                    ):
                        show_reservation_detail_dialog(prod["sku"])
            else:
                st.button(
                    f"♥ カゴ済({cart[prod['sku']]}個)" if in_cart else f"➕ 見積カゴへ追加（{qty}個）",
                    key=f"qcart_only_{idx_r}_{prod['sku']}",
                    type="primary" if in_cart else "secondary",
                    on_click=_add_to_cart,
                    args=(prod["sku"], qty),
                    use_container_width=True,
                )

        for orig_p, alt_p, req_q in alt_suggestions:
            alt_stk = calc_stock_status(alt_p, req_q)
            alt_up, _ = get_company_unit_price(alt_p, company)
            st.info(f"💡 代替提案：{alt_p['name']} なら **{alt_stk['badge']}**（御社単価 ¥{alt_up:,}）")
            st.button(
                f"🔄 {alt_p['name'][:13]}（{req_q}個）へ切替",
                key=f"alt_sw_{orig_p['sku']}_{alt_p['sku']}",
                on_click=_apply_demo_query,
                args=(f"{alt_p['sku']} {req_q}個", "search"),
                use_container_width=True,
            )

        st.markdown('<div class="pk-section-title">🖼️ LINE送信用 見積カード画像</div>', unsafe_allow_html=True)
        png_bytes = generate_quote_png_bytes(company["name"], client_rows)
        st.image(png_bytes, width="stretch")
        st.caption("📱 画像を **長押し → コピー → LINEへ貼付** でそのまま送れます（社外秘カット済）")
        st.download_button(
            "⬇️ この見積画像を保存（PNG）",
            data=png_bytes,
            file_name=f"quote_{company['id']}_{datetime.now().strftime('%Y%m%d_%H%M')}.png",
            mime="image/png",
            use_container_width=True,
        )

        cli_txt, int_txt = build_reply_texts(company, enriched_rows)
        with st.expander("💬 お客様LINE・メール返信文（コピー）", expanded=True):
            st.code(cli_txt, language=None)
        if not is_client_mode:
            with st.expander("🔒 事務への在庫確保依頼文（コピー）", expanded=False):
                st.code(int_txt, language=None)


    # ==========================================================
    # 10. タブ2：客先（荷物トラッカー・前回見積再発行・30秒ブリーフ）※社内専用
    # ==========================================================
    def _reissue_past_estimate(est_obj):
        latest_items, warns = inspect_past_estimate_changes(est_obj, company)
        new_cart = {it["sku"]: it["qty"] for it in latest_items}
        st.session_state["pocket_cart"] = new_cart
        st.session_state["pocket_reissue_warnings"] = warns
        st.session_state["pocket_reissue_title"] = f"{est_obj['date']} 再発行"
        st.session_state["pocket_reissue_old_prices"] = {it["sku"]: it["old_price"] for it in latest_items}
        st.session_state["pocket_reissue_price_mode"] = "latest"
        st.session_state["pocket_show_cart_png"] = True
        st.session_state["pocket_active_tab"] = "quote"


    def render_tab_brief():
        # よく行く会社クイックチップ（2×2で押しやすく配置）
        row_a = st.columns(2)
        for idx, c_item in enumerate(DUMMY_COMPANIES[:2]):
            with row_a[idx]:
                st.button(
                    c_item["short"],
                    key=f"chip_co_{c_item['id']}",
                    type="primary" if c_item["id"] == company["id"] else "secondary",
                    on_click=_set_company,
                    args=(c_item["id"],),
                    use_container_width=True,
                )
        row_b = st.columns(2)
        for idx, c_item in enumerate(DUMMY_COMPANIES[2:4]):
            with row_b[idx]:
                st.button(
                    c_item["short"],
                    key=f"chip_co_{c_item['id']}",
                    type="primary" if c_item["id"] == company["id"] else "secondary",
                    on_click=_set_company,
                    args=(c_item["id"],),
                    use_container_width=True,
                )

        brief = DUMMY_COMPANY_BRIEF.get(company["id"], DUMMY_COMPANY_BRIEF["STD"])

        # --- カード1：いま動いているB2B未出荷・確保 ---
        st.markdown('<div class="pk-section-title">🚚 いま動いている荷物・確保</div>', unsafe_allow_html=True)
        shipments = brief.get("shipments", [])
        if not shipments:
            st.info("現在、進行中の未出荷・在庫確保はありません。")
        else:
            for sh in shipments:
                st_type = sh["status"]
                card_cls = "pk-card-delay" if st_type == "delay" else "pk-card"
                step = int(sh["step"])
                if st_type == "delay":
                    bar_cls, badge_bg, badge_fg = "pk-step-on-red", "#fee2e2", "#b91c1c"
                elif st_type == "shipping":
                    bar_cls, badge_bg, badge_fg = "pk-step-on-blue", "#dbeafe", "#1d4ed8"
                elif st_type == "reserved":
                    bar_cls, badge_bg, badge_fg = "pk-step-on-amber", "#fef3c7", "#b45309"
                else:
                    bar_cls, badge_bg, badge_fg = "pk-step-on-green", "#dcfce7", "#047857"

                s1 = bar_cls if step >= 1 else ""
                s2 = bar_cls if step >= 2 else ""
                s3 = bar_cls if step >= 3 else ""
                st.markdown(
                    f"""
                    <div class="{card_cls}">
                      <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:4px;">
                        <span class="pk-badge" style="background:{badge_bg};color:{badge_fg};">{_html.escape(sh['label'])}</span>
                        <span style="font-size:0.78rem;color:#475569;font-weight:700;">{sh['source']}</span>
                      </div>
                      <div style="font-size:0.98rem;font-weight:800;color:#0f172a;margin-top:6px;line-height:1.35;">
                        {_html.escape(sh['items_summary'])}
                      </div>
                      <div style="font-size:0.84rem;color:#334155;margin-top:4px;font-weight:600;">
                        {_html.escape(sh['date_info'])} ｜ ¥{sh['amount']:,}
                      </div>
                      <div class="pk-steps">
                        <div class="pk-step-dot {s1}"></div>
                        <div class="pk-step-dot {s2}"></div>
                        <div class="pk-step-dot {s3}"></div>
                      </div>
                      <div style="display:flex;justify-content:space-between;font-size:0.75rem;color:#475569;font-weight:700;">
                        <span>🔒 確保・受注</span><span>📦 出荷準備</span><span>✅ 出荷済</span>
                      </div>
                      <div style="font-size:0.82rem;color:#1e293b;margin-top:7px;background:rgba(255,255,255,0.75);padding:6px 8px;border-radius:8px;">
                        📝 {_html.escape(sh['note'])}
                      </div>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

        # --- カード2：前回見積（単価改定ガード付き再発行） ---
        past_ests = brief.get("past_estimates", [])
        if past_ests:
            st.markdown('<div class="pk-section-title">📄 前回見積（最新単価チェック再発行）</div>', unsafe_allow_html=True)
            for est in past_ests:
                latest_items, warns = inspect_past_estimate_changes(est, company)
                old_total = sum(int(i["old_price"]) * int(i["qty"]) for i in est["items"])
                new_total = sum(int(i["new_price"]) * int(i["qty"]) for i in latest_items)
                item_desc = " ／ ".join(
                    f"{PRODUCT_MAP[i['sku']]['name'][:12]}×{i['qty']}"
                    for i in est["items"] if i["sku"] in PRODUCT_MAP
                )
                warn_badge = (
                    f"<span class='pk-badge' style='background:#fef3c7;color:#b45309;border-color:#fcd34d;'>⚠️ 単価変更 {len(warns)}件</span>"
                    if warns else
                    "<span class='pk-badge' style='background:#ecfdf5;color:#065f46;'>単価変更なし</span>"
                )
                diff_line = (
                    f"当時計 ¥{old_total:,} → <b style='color:#b45309;'>最新計 ¥{new_total:,}</b>"
                    if old_total != new_total else f"合計 ¥{new_total:,}（税別）"
                )
                st.markdown(
                    f"""
                    <div class="pk-card" style="margin-bottom:6px;">
                      <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:4px;">
                        <span style="font-size:0.80rem;color:#475569;font-weight:700;">{est['date']}</span>
                        {warn_badge}
                      </div>
                      <div style="font-size:0.98rem;font-weight:800;color:#0f172a;margin-top:4px;">
                        {_html.escape(est['title'])}
                      </div>
                      <div style="font-size:0.82rem;color:#475569;margin-top:3px;line-height:1.35;">{_html.escape(item_desc)}</div>
                      <div style="font-size:0.88rem;color:#0f172a;font-weight:700;margin-top:5px;">{diff_line}</div>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )
                st.button(
                    "🔄 最新単価でカゴへ呼び出し",
                    key=f"reissue_{est['est_no']}",
                    on_click=_reissue_past_estimate,
                    args=(est,),
                    use_container_width=True,
                )

        # --- カード3：今月売上＆前年比（最終受注日・前年同月実額・平均粗利率つき） ---
        if brief["month_sales"] > 0:
            st.markdown('<div class="pk-section-title">📊 今月売上・粗利基準・推移</div>', unsafe_allow_html=True)
            yoy = brief["yoy_pct"]
            yoy_bg = "#ecfdf5" if yoy >= 100 else "#fef2f2"
            yoy_fg = "#047857" if yoy >= 100 else "#b91c1c"
            max_v = max((v for _, v in brief["trend_6m"]), default=1)
            bars_html = ""
            for idx, (mlbl, mval) in enumerate(brief["trend_6m"]):
                h_px = max(10, int(round(mval / max_v * 44)))
                cur_cls = "pk-bar-cur" if idx == len(brief["trend_6m"]) - 1 else ""
                bars_html += (
                    f"<div class='pk-bar-col'>"
                    f"<div class='pk-bar-fill {cur_cls}' style='height:{h_px}px;'></div>"
                    f"<div class='pk-bar-lbl'>{mlbl}</div>"
                    f"</div>"
                )
            prev_amt = int(brief.get("yoy_prev_sales", 0) or 0)
            last_dt = brief.get("last_order_date", "-")
            last_days = brief.get("last_order_days_ago")
            last_txt = f"{last_dt}（{last_days}日前）" if last_days is not None else last_dt
            avg_mgn = float(brief.get("avg_margin_pct", 0.0) or 0.0)
            st.markdown(
                f"""
                <div class="pk-card">
                  <div style="display:flex;justify-content:space-between;align-items:baseline;flex-wrap:wrap;gap:6px;">
                    <div>
                      <div style="font-size:0.80rem;color:#475569;font-weight:700;">今月確定＋見込売上（税別）</div>
                      <div style="font-size:1.48rem;font-weight:900;color:#0f172a;margin-top:2px;">¥{brief['month_sales']:,}</div>
                    </div>
                    <span class="pk-badge" style="background:{yoy_bg};color:{yoy_fg};font-size:0.86rem;">
                      前年比 {yoy:.1f}%
                    </span>
                  </div>
                  <div class="pk-inv-strip">
                    <span>前年同月 ¥{prev_amt:,}</span>
                    <span>最終注文 {last_txt}</span>
                    <span style="color:#047857;">平均粗利 {avg_mgn:.1f}%</span>
                  </div>
                  <div class="pk-bars">{bars_html}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )

        # --- カード4：最近止まってる定番 ---
        stopped = brief.get("stopped_items", [])
        if stopped:
            st.markdown('<div class="pk-section-title">⚠️ 最近止まってる定番</div>', unsafe_allow_html=True)
            for stp in stopped:
                prod = PRODUCT_MAP[stp["sku"]]
                up, _ = get_company_unit_price(prod, company)
                stk_s = calc_stock_status(prod, stp["avg_qty"])
                st.markdown(
                    f"""
                    <div class="pk-card">
                      <div style="display:flex;justify-content:space-between;align-items:center;gap:6px;flex-wrap:wrap;">
                        <span style="font-size:0.96rem;font-weight:800;color:#0f172a;">{_html.escape(prod['name'])}</span>
                        <span class="pk-badge" style="background:#fef3c7;color:#b45309;">{stp['days_ago']}日空き</span>
                      </div>
                      <div class="pk-inv-strip">
                        <span style="color:#0369a1;">📦 フリー在庫 {stk_s['free_now']:,}個</span>
                        <span>御社単価 ¥{up:,}</span>
                      </div>
                      <div style="font-size:0.84rem;color:#1e293b;margin-top:7px;background:#fffbeb;padding:8px 10px;border-radius:9px;border-left:4px solid #f59e0b;line-height:1.45;">
                        💬「{_html.escape(stp['talk'])}」
                      </div>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

        # --- カード5：他社で売れてる未導入 ---
        unadopted = brief.get("unadopted_items", [])
        if unadopted:
            st.markdown('<div class="pk-section-title">✨ 他社で売れてる未導入</div>', unsafe_allow_html=True)
            for un in unadopted:
                prod = PRODUCT_MAP[un["sku"]]
                up, p_basis = get_company_unit_price(prod, company)
                stk = calc_stock_status(prod, 100)
                eta_short = f" ／ 次回 {prod['next_eta']} +{prod['next_qty']:,}" if prod["next_qty"] > 0 else ""
                st.markdown(
                    f"""
                    <div class="pk-card" style="margin-bottom:6px;">
                      <div style="display:flex;justify-content:space-between;align-items:center;gap:6px;flex-wrap:wrap;">
                        <span class="pk-badge" style="background:#eff6ff;color:#1d4ed8;">他社 {un['adopted_cnt']}社導入</span>
                        <span class="pk-badge" style="background:{stk['bg']};color:{stk['fg']};">{stk['badge']}</span>
                      </div>
                      <div style="font-size:0.98rem;font-weight:800;color:#0f172a;margin-top:6px;line-height:1.35;">
                        {_html.escape(prod['name'])}
                      </div>
                      <div style="font-size:0.92rem;color:#0f766e;font-weight:800;margin-top:4px;">
                        御社目安単価 ¥{up:,}（{p_basis}）
                      </div>
                      <div class="pk-inv-strip">
                        <span style="color:#0369a1;">📦 フリー在庫 {stk['free_now']:,}個</span>
                        <span>未検品 +{prod['uninspected']:,}{eta_short}</span>
                      </div>
                      <div style="font-size:0.84rem;color:#334155;margin-top:6px;line-height:1.4;">
                        {_html.escape(un['reason'])}
                      </div>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )
                st.button(
                    f"💬 見積・即答へ送る（{prod['sku']}）",
                    key=f"jump_q_{prod['sku']}",
                    on_click=_go_product_quote,
                    args=(prod["sku"], 100),
                    use_container_width=True,
                )


    # ==========================================================
    # 11. タブ3：売上（[自分 / 全社]切替・本日速報・達成率・TOPランキング）※社内専用
    # ==========================================================
    def render_tab_sales():
        # [自分 / 全社] 1タップ切替 ＋ 担当者切替（マイURL想定）
        s1, s2 = st.columns(2)
        with s1:
            if st.button(
                f"👤 自分（{cur_staff}）",
                key="scope_self",
                type="primary" if st.session_state["pocket_sales_scope"] == "self" else "secondary",
                use_container_width=True,
            ):
                st.session_state["pocket_sales_scope"] = "self"
                st.rerun()
        with s2:
            if st.button(
                "🏢 全社合計",
                key="scope_all",
                type="primary" if st.session_state["pocket_sales_scope"] == "all" else "secondary",
                use_container_width=True,
            ):
                st.session_state["pocket_sales_scope"] = "all"
                st.rerun()

        # デモ用：担当者切替（本番では ?staff=〇〇 マイURLで自動設定）
        if st.session_state["pocket_sales_scope"] == "self":
            sel_st = st.selectbox(
                "担当者切替（マイURL想定）",
                options=STAFF_LIST,
                index=STAFF_LIST.index(cur_staff),
                format_func=lambda s: f"👤 担当者：{s}（本番は ?staff={s} で自動表示）",
                label_visibility="collapsed",
                key="sel_staff_demo",
            )
            if sel_st != cur_staff:
                st.session_state["pocket_staff"] = sel_st
                st.rerun()

        # ⚡ 本日の受注速報（スマレジ / Amazon 件数＆概算・超軽量1行カード）
        tp = DUMMY_SALES_SUMMARY["today_pulse"]
        st.markdown(
            f"""
            <div class="pk-pulse-bar">
              <div style="font-size:0.80rem;color:#93c5fd;font-weight:800;">⚡ 本日の受注速報（{DUMMY_SALES_SUMMARY['freshness_rt']}時点）</div>
              <div style="display:flex;justify-content:space-between;flex-wrap:wrap;gap:6px;margin-top:5px;font-size:0.95rem;font-weight:800;">
                <span>🛒 スマレジ <b style="color:#5eead4;">{tp['b2b_orders']}件</b>（¥{tp['b2b_amount']//10000:,}万）</span>
                <span>📦 Amazon <b style="color:#fde68a;">{tp['amz_orders']}件</b>（¥{tp['amz_amount']//10000:,}万）</span>
              </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        scope_key = cur_staff if st.session_state["pocket_sales_scope"] == "self" else "all"
        sc = DUMMY_SALES_SUMMARY["scopes"].get(scope_key, DUMMY_SALES_SUMMARY["scopes"]["all"])

        total_est = sc["sales_confirmed"] + sc["b2b_unshipped"]
        ach_pct = round(total_est / max(sc["target"], 1) * 100.0, 1)
        biz_pct = float(DUMMY_SALES_SUMMARY.get("bizday_progress_pct", 0.0))
        pace_diff = round(ach_pct - biz_pct, 1)
        pace_sign = "+" if pace_diff >= 0 else ""
        pace_color = "#047857" if pace_diff >= 0 else "#dc2626"
        bar_w = min(100, int(round(ach_pct)))
        yoy_bg = "#ecfdf5" if sc["yoy_pct"] >= 100 else "#fef2f2"
        yoy_fg = "#047857" if sc["yoy_pct"] >= 100 else "#b91c1c"
        ytd_sales = int(sc.get("fiscal_ytd_sales", 0) or 0)
        ytd_target = int(sc.get("fiscal_ytd_target", 0) or 0)
        ytd_pct = round(ytd_sales / max(ytd_target, 1) * 100.0, 1) if ytd_target > 0 else 0.0

        # 📊 今月売上＆目標達成率・営業日ペース差・今期累計カード
        st.markdown(
            f"""
            <div class="pk-card">
              <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:6px;">
                <span style="font-size:0.84rem;font-weight:800;color:#475569;">{_html.escape(sc['label'])}</span>
                <span class="pk-badge" style="background:{yoy_bg};color:{yoy_fg};">前年比 {sc['yoy_pct']:.1f}%</span>
              </div>
              <div style="font-size:0.76rem;color:#64748b;font-weight:700;margin-top:3px;">
                📅 弥生売上：{DUMMY_SALES_SUMMARY['sales_max_date']}
              </div>
              <div style="display:flex;justify-content:space-between;align-items:baseline;margin-top:6px;">
                <div>
                  <div style="font-size:0.78rem;color:#64748b;font-weight:700;">確定＋B2B未出荷 見込</div>
                  <div style="font-size:1.52rem;font-weight:900;color:#0f172a;line-height:1.15;">¥{total_est:,}</div>
                </div>
                <div style="text-align:right;">
                  <div style="font-size:0.78rem;color:#64748b;font-weight:700;">目標達成率</div>
                  <div style="font-size:1.38rem;font-weight:900;color:#1d4ed8;">{ach_pct:.1f}%</div>
                </div>
              </div>
              <div class="pk-prog-track"><div class="pk-prog-fill" style="width:{bar_w}%;"></div></div>
              <div style="font-size:0.80rem;color:#334155;font-weight:700;margin-top:5px;">
                営業日消化 {biz_pct:.0f}% に対し <span style="color:{pace_color};font-weight:900;">進捗差 {pace_sign}{pace_diff:.1f}pt</span>
              </div>
              <div class="pk-grid-2">
                <div class="pk-mini-box">
                  <div class="pk-mini-lbl">目標 ／ 残り</div>
                  <div style="font-size:0.98rem;font-weight:900;color:#0f172a;margin-top:2px;">¥{sc['target']//10000:,}万</div>
                  <div style="font-size:0.78rem;color:#c2410c;font-weight:700;">あと ¥{max(0, sc['target'] - total_est)//10000:,}万</div>
                </div>
                <div class="pk-mini-box">
                  <div class="pk-mini-lbl">未出荷残 ／ 粗利率</div>
                  <div style="font-size:0.98rem;font-weight:900;color:#c2410c;margin-top:2px;">¥{sc['b2b_unshipped']//10000:,}万</div>
                  <div style="font-size:0.78rem;color:#047857;font-weight:700;">粗利率 {sc['margin_pct']:.1f}%</div>
                </div>
              </div>
              <div class="pk-inv-strip" style="margin-top:8px;">
                <span>📈 今期累計 ¥{ytd_sales//10000:,}万</span>
                <span>目標 ¥{ytd_target//10000:,}万（<b style="color:#1d4ed8;">{ytd_pct:.1f}%</b>）</span>
              </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        # 📉 前年比ダウン（要フォロー得意先）
        down_custs = sc.get("down_customers") or []
        if down_custs:
            st.markdown('<div class="pk-section-title">📉 前年比ダウン（要フォロー得意先）</div>', unsafe_allow_html=True)
            for dc in down_custs:
                co_obj = COMPANY_MAP[dc["cid"]]
                st.markdown(
                    f"""
                    <div class="pk-card-delay" style="margin-bottom:5px;">
                      <div style="display:flex;justify-content:space-between;align-items:center;gap:6px;">
                        <span style="font-size:0.96rem;font-weight:800;color:#0f172a;">{_html.escape(co_obj['name'])}</span>
                        <span class="pk-badge" style="background:#fee2e2;color:#b91c1c;">前年 {dc['yoy']:.1f}%</span>
                      </div>
                      <div style="font-size:0.86rem;color:#334155;font-weight:700;margin-top:4px;">
                        今月 ¥{dc['sales']:,}（前年 ¥{dc['prev_sales']:,} ／ <b style="color:#dc2626;">{dc['diff']:,}円</b>）
                      </div>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )
                st.button(
                    f"🏢 {co_obj['short']} のフォローネタを見る",
                    key=f"sdown_co_{scope_key}_{dc['cid']}",
                    on_click=_go_company_brief,
                    args=(dc["cid"],),
                    use_container_width=True,
                )

        # 🏢 得意先ランキング（タップで『客先』タブへ直行）
        st.markdown('<div class="pk-section-title">🏢 得意先売上ランキング（タップで詳細へ）</div>', unsafe_allow_html=True)
        for rank_i, tc in enumerate(sc["top_customers"], 1):
            co_obj = COMPANY_MAP[tc["cid"]]
            yb = "#ecfdf5" if tc["yoy"] >= 100 else "#fef2f2"
            yf = "#047857" if tc["yoy"] >= 100 else "#b91c1c"
            unship_txt = f" ／ 🟠 未出荷 ¥{tc['unship']:,}" if tc["unship"] > 0 else ""
            st.markdown(
                f"""
                <div class="pk-card" style="margin-bottom:5px;">
                  <div style="display:flex;justify-content:space-between;align-items:center;gap:6px;">
                    <span style="font-size:0.96rem;font-weight:800;color:#0f172a;">{rank_i}位  {_html.escape(co_obj['name'])}</span>
                    <span class="pk-badge" style="background:{yb};color:{yf};">前年 {tc['yoy']:.0f}%</span>
                  </div>
                  <div style="font-size:1.05rem;font-weight:900;color:#1e3a8a;margin-top:4px;">
                    ¥{tc['sales']:,}<span style="font-size:0.80rem;color:#c2410c;font-weight:700;">{unship_txt}</span>
                  </div>
                </div>
                """,
                unsafe_allow_html=True,
            )
            st.button(
                f"🏢 {co_obj['short']} の荷物・前回見積を見る",
                key=f"srank_co_{scope_key}_{tc['cid']}",
                on_click=_go_company_brief,
                args=(tc["cid"],),
                use_container_width=True,
            )

        # 📦 商品売上ランキング（タップで『即答』タブへ直行）
        st.markdown('<div class="pk-section-title">📦 商品売上ランキング（タップで在庫・即答へ）</div>', unsafe_allow_html=True)
        for rank_i, tp_item in enumerate(sc["top_products"], 1):
            prod = PRODUCT_MAP[tp_item["sku"]]
            stk = calc_stock_status(prod, 100)
            yb = "#ecfdf5" if tp_item["yoy"] >= 100 else "#fef2f2"
            yf = "#047857" if tp_item["yoy"] >= 100 else "#b91c1c"
            st.markdown(
                f"""
                <div class="pk-card" style="margin-bottom:5px;">
                  <div style="display:flex;justify-content:space-between;align-items:center;gap:6px;">
                    <span style="font-size:0.82rem;font-weight:800;color:#475569;">{rank_i}位  {prod['sku']}</span>
                    <span class="pk-badge" style="background:{yb};color:{yf};">前年 {tp_item['yoy']:.0f}%</span>
                  </div>
                  <div style="font-size:0.98rem;font-weight:800;color:#0f172a;margin-top:3px;">{_html.escape(prod['name'])}</div>
                  <div class="pk-inv-strip">
                    <span style="color:#1e3a8a;">¥{tp_item['sales']:,}（{tp_item['qty']:,}個）</span>
                    <span style="color:#0369a1;">📦 在庫 {stk['free_now']:,}</span>
                  </div>
                </div>
                """,
                unsafe_allow_html=True,
            )
            st.button(
                f"💬 {prod['sku']} の単価・在庫を確認",
                key=f"srank_pr_{scope_key}_{prod['sku']}",
                on_click=_go_product_quote,
                args=(prod["sku"], 100),
                use_container_width=True,
            )

        # 🆕 新商品の動き
        st.markdown('<div class="pk-section-title">🆕 新商品の導入・動き</div>', unsafe_allow_html=True)
        for np_item in sc["new_products"]:
            prod = PRODUCT_MAP[np_item["sku"]]
            stk = calc_stock_status(prod, 100)
            st.markdown(
                f"""
                <div class="pk-card" style="margin-bottom:5px;">
                  <div style="display:flex;justify-content:space-between;align-items:center;gap:6px;">
                    <span class="pk-badge" style="background:#eff6ff;color:#1d4ed8;">発売 {np_item['launch']}</span>
                    <span class="pk-badge" style="background:{stk['bg']};color:{stk['fg']};">在庫 {stk['free_now']:,}個</span>
                  </div>
                  <div style="font-size:0.96rem;font-weight:800;color:#0f172a;margin-top:5px;">{_html.escape(prod['name'])}</div>
                  <div style="font-size:0.86rem;color:#334155;font-weight:700;margin-top:4px;">
                    導入 <b>{np_item['adopted']}社</b> ／ 累計販売 <b>{np_item['qty']:,}個</b>
                  </div>
                </div>
                """,
                unsafe_allow_html=True,
            )
            st.button(
                f"💬 この新商品の見積を作る（{prod['sku']}）",
                key=f"snew_pr_{scope_key}_{prod['sku']}",
                on_click=_go_product_quote,
                args=(prod["sku"], 100),
                use_container_width=True,
            )

        # PC版（発注画面）への逃げ道直リンク（本番統合時の配置イメージ）
        st.markdown('<div class="pk-divider"></div>', unsafe_allow_html=True)
        if st.button("🖥️ PC版（発注検討・全メニュー）へ切替", key="btn_to_pc_order", use_container_width=True):
            st.info("本番統合後は、ここからPC版の「発注検討／全21画面」へ1タップで切り替わります。")


    # ==========================================================
    # 12. タブ4：カタログ（お客様と見せる電子卸カタログ＋提案書PNG＋♡共通カゴ）
    # ==========================================================
    def render_tab_catalog():
        render_shared_cart_panel("tab3")

        cart = st.session_state["pocket_cart"]
        f_row1 = [("all", "すべて"), ("proposal", "📄 提案書"), ("clearance", "🏷️ 特価")]
        f_row2 = [("light", "💡 明かり"), ("hygiene", "🚽 衛生")]
        f_row3 = [("warmth", "🛏️ 防寒"), ("security", "🚨 防犯")]

        fc1 = st.columns(3)
        for idx, (fk, fl) in enumerate(f_row1):
            with fc1[idx]:
                if st.button(
                    fl,
                    key=f"flt_{fk}",
                    type="primary" if st.session_state["pocket_cat_filter"] == fk else "secondary",
                    use_container_width=True,
                ):
                    st.session_state["pocket_cat_filter"] = fk
                    st.rerun()

        fc2 = st.columns(2)
        for idx, (fk, fl) in enumerate(f_row2):
            with fc2[idx]:
                if st.button(
                    fl,
                    key=f"flt_{fk}",
                    type="primary" if st.session_state["pocket_cat_filter"] == fk else "secondary",
                    use_container_width=True,
                ):
                    st.session_state["pocket_cat_filter"] = fk
                    st.rerun()

        fc3 = st.columns(2)
        for idx, (fk, fl) in enumerate(f_row3):
            with fc3[idx]:
                if st.button(
                    fl,
                    key=f"flt_{fk}",
                    type="primary" if st.session_state["pocket_cat_filter"] == fk else "secondary",
                    use_container_width=True,
                ):
                    st.session_state["pocket_cat_filter"] = fk
                    st.rerun()

        flt = st.session_state["pocket_cat_filter"]
        filtered_prods = []
        for p in DUMMY_PRODUCTS:
            if flt == "proposal" and not p["has_proposal"]:
                continue
            elif flt == "clearance" and not p["is_clearance"]:
                continue
            elif flt in ("light", "hygiene", "warmth", "security") and p["cat"] != flt:
                continue
            filtered_prods.append(p)

        st.markdown(
            f"<div style='font-size:0.84rem;color:#475569;font-weight:700;margin:6px 0 6px 2px;'>表示中：{len(filtered_prods)}品（{_html.escape(company['name'])} 様向け）</div>",
            unsafe_allow_html=True,
        )

        for p in filtered_prods:
            up, _ = get_company_unit_price(p, company)
            stk = calc_stock_status(p, 100)
            c_lbl, c_bg, c_tx = CAT_META[p["cat"]]
            in_cart = cart.get(p["sku"], 0) > 0

            clear_badge = (
                "<span class='pk-badge' style='background:#fee2e2;color:#b91c1c;margin-left:4px;'>🏷️ 特価</span>"
                if p["is_clearance"] else ""
            )
            prop_badge = (
                "<span class='pk-badge' style='background:#f1f5f9;color:#334155;margin-left:4px;'>📄 提案書</span>"
                if p["has_proposal"] else ""
            )
            mgn_sub = ""
            inv_strip_html = ""
            if not is_client_mode:
                mgn = round((up - p["cost"]) / up * 100.0, 1) if up > 0 else 0.0
                mgn_sub = f"<span style='font-size:0.78rem;color:#475569;margin-left:6px;font-weight:600;'>(粗利 {mgn:.1f}%)</span>"
                eta_txt = f"🚢 次回 {p['next_eta']} +{p['next_qty']:,}" if p["next_qty"] > 0 else "🚢 次回入荷なし"
                inv_strip_html = (
                    f"<div class='pk-inv-strip'>"
                    f"  <span style='color:#0369a1;'>📦 フリー在庫 {stk['free_now']:,}個</span>"
                    f"  <span>🔍 未検品 +{p['uninspected']:,}</span>"
                    f"  <span>{eta_txt}</span>"
                    f"</div>"
                )

            st.markdown(
                f"""
                <div class="pk-card" style="margin-bottom:6px;">
                  <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:5px;">
                    <div>
                      <span class="pk-badge" style="background:{c_bg};color:{c_tx};">{c_lbl}</span>
                      {clear_badge}{prop_badge}
                    </div>
                    <span class="pk-badge" style="background:{stk['bg']};color:{stk['fg']};">{stk['badge']}</span>
                  </div>
                  <div style="font-size:1.02rem;font-weight:800;color:#0f172a;margin-top:6px;line-height:1.35;">
                    {_html.escape(p['name'])}
                  </div>
                  <div style="font-size:0.84rem;color:#334155;margin-top:4px;line-height:1.45;">
                    {_html.escape(p['catch'])}
                  </div>
                  <div style="display:flex;justify-content:space-between;align-items:baseline;flex-wrap:wrap;gap:6px;margin-top:9px;">
                    <div>
                      <span style="font-size:0.86rem;color:#475569;font-weight:700;">御社下代</span>
                      <span style="font-size:1.48rem;font-weight:900;color:{accent_color};margin-left:5px;">¥{up:,}</span>
                      {mgn_sub}
                    </div>
                    <span style="font-size:0.94rem;color:#334155;font-weight:700;">参考上代 ¥{p['msrp']:,}</span>
                  </div>
                  {inv_strip_html}
                </div>
                """,
                unsafe_allow_html=True,
            )

            b1, b2 = st.columns(2)
            with b1:
                is_open_prop = (st.session_state["pocket_open_proposal_sku"] == p["sku"])
                if p["has_proposal"]:
                    if st.button(
                        "📄 閉じる" if is_open_prop else "📄 提案書",
                        key=f"prop_{p['sku']}",
                        use_container_width=True,
                    ):
                        st.session_state["pocket_open_proposal_sku"] = None if is_open_prop else p["sku"]
                        st.rerun()
                else:
                    st.button("📄 提案書なし", key=f"noprop_{p['sku']}", disabled=True, use_container_width=True)
            with b2:
                st.button(
                    f"♥ カゴ済({cart[p['sku']]})" if in_cart else "♡ カゴへ",
                    key=f"cart_{p['sku']}",
                    type="primary" if in_cart else "secondary",
                    on_click=_toggle_cart,
                    args=(p["sku"], 100),
                    use_container_width=True,
                )

            if st.session_state["pocket_open_proposal_sku"] == p["sku"]:
                prop_png = generate_proposal_sheet_png_bytes(p, company["name"], up, stk)
                st.image(prop_png, width="stretch")
                st.caption("📄 提案書1ページ画像（長押しコピー可）")


    # ==========================================================
    # 13. タブルーティング
    # ==========================================================
    cur_tab = st.session_state["pocket_active_tab"]
    if cur_tab == "quote":
        render_tab_quote()
    elif cur_tab == "brief" and not is_client_mode:
        render_tab_brief()
    elif cur_tab == "sales" and not is_client_mode:
        render_tab_sales()
    else:
        render_tab_catalog()


if __name__ == "__main__":
    main()
