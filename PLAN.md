# 作業計画メモ（会社PC引き継ぎ用）

最終更新: 2026-12-08

## 1. 運用方針・前提ルール（決定事項）

### PCごとの役割分担
- **自宅PC（相談・設計専用）**
  - コードの閲覧・現状把握・仕様相談・設計検討のみを行う。
  - `app.py` をはじめとするソースコードの編集やコマンド実行は行わない。
  - 相談内容と決定事項は本ファイル（`PLAN.md`）に整理して保存する。
- **会社PC（実装・検証担当）**
  - `PLAN.md` の内容をもとに、実際のコード修正・動作確認・テストを行う。

### 遵守ルール（`GEMINI.md` より）
- 回答・計画書・エラー解説はすべて日本語で行う。
- 認証情報（`secrets.toml`、`*_config.json`、トークン）や売上実データCSV/Parquetは読み取らない。
- 既存の動作を壊さない最小差分で変更し、コマンド実行前に必ず内容と影響範囲を説明する。

---

## 2. 相談・確認済みの現行構成

### 対象機能：`app.py`「📦 商品別売上ランキング」の導入社数内訳機能
※自宅PCでは読み取り専用で確認済み（`app.py` は未変更）。

| ブロック | 該当行（`app.py`） | 役割・主な処理内容 |
| --- | --- | --- |
| 1. ランキング集計・イベント分岐本体 | L11727–L11805 | ・集計単位が「📦 商品コード別（全取引先合算）」（`is_sku_total_mode == True`）のときのみ有効。<br>・絞り込み済み `filtered` を `商品コード` で集計し、`導入社数=("得意先名", "nunique")` を算出（PC/モバイル両対応）。<br>・`render_clickable_product_table(..., clickable_cust_count=is_sku_total_mode)` を呼び出し。<br>・`st.session_state["_last_prod_click_ts"]` で重複発火を防ぎ、`action == "customers"` で `show_product_customers_dialog`、それ以外で `show_product_inventory_dialog` を呼出。 |
| 2. クリック対応カスタムコンポーネント | L8355–L8414 | ・`_prod_table_comp_v2/index.html` として `clickable_prod_table_v2`（`_clickable_prod_table_func`）を宣言。<br>・`.cust-cnt-link` のボタン風スタイルを定義。<br>・JSクリックイベントで `.sku-link` → `{sku, action: "inventory", ts}`、`.cust-cnt-link` → `{sku, action: "customers", ts}` を返却。 |
| 3. テーブルHTML生成ヘルパー | L8416–L8462 | ・`render_clickable_product_table(..., clickable_cust_count=False)`。<br>・`clickable_cust_count=True` かつ `導入社数 >= 1`（`商品コード` あり）のセルを `<span class='cust-cnt-link' data-sku="...">🏢 ○○社</span>` にリンク化。<br>・デフォルト `False` のため、他画面（営業会議ダッシュボード等）の既存表示には影響しない。 |
| 4. 導入会社一覧ポップアップ | L8561–L8615 | ・`@st.dialog` 付き `show_product_customers_dialog(sku_code, prod_name, sub_df, period_str)`。<br>・画面上部フィルタ適用後の `filtered` から対象品番を抽出した `sub_df` を受け取る。<br>・`得意先名` ごとに `販売数`・`売上合計金額`・`担当者`（末尾から最初の有効値）を集計し、`売上合計金額` → `販売数` 降順で `順位`・`構成比`（小数第1位%）を算出。<br>・ヘッダー、サマリーカード（導入社数・販売数合計・売上合計金額）、Excel保存ボタン（`商品別導入会社一覧_{品番}_{YYYYMMDD}.xlsx`）、`render_universal_table`（`順位 / 得意先名 / 担当者 / 販売数 / 売上合計金額 / 構成比`）を表示。 |

---

## 3. 決定事項・今後の会社PC作業タスク

- 現時点で確定している変更タスク：**なし**（今後の自宅PCでの相談内容・仕様決定をここに追記する）

### 会社PCで作業する際の確認事項
- [ ] 作業開始前に `PLAN.md` の最新決定事項を確認する。
- [ ] `app.py` への変更は既存画面（特に `render_clickable_product_table` 共有先）を壊さない最小差分で行う。
- [ ] コマンド実行前には内容と影響範囲を明確にしてから実行する。
