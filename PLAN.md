# 作業計画メモ（会社PC引き継ぎ用）

最終更新: 2026-12-14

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

---

## 4. 会話メモ履歴

### 2026-12-08〜12-09：導入社数クリック機能実装・保守性向上計画・引き継ぎ運用ルール整備
- **質問・相談内容**
  1. `GEMINI.md` のルール確認、プロジェクト構成と `app.py` 主要機能の要約。
  2. `📦 商品別売上ランキング（商品コード別・全取引先合算）` に「導入社数クリックで導入会社名・販売数・売上合計金額を確認できる機能」を追加する設計相談および実装。
  3. 今後の保守性向上・バグ防止に向けた「① 重要計算の自動テスト（`pytest`）導入計画」「② `app.py`（約2.2万行）の安全な段階的ファイル分割計画」の策定。
  4. 会社PC・自宅PCの引き継ぎ運用ルール（`PLAN.md` 読込・更新と git 同期手順）の `GEMINI.md` への追記。
- **結論・実施済み事項**
  - **導入社数クリック機能を実装・構文チェック完了**（`app.py` 3箇所の最小差分）：
    - `clickable_prod_table_v2` / `render_clickable_product_table(..., clickable_cust_count=False)`（L8355–L8462）
    - `show_product_customers_dialog`（L8561–L8615：導入社数・販売数合計・売上合計金額・構成比・Excel保存）
    - 商品別売上ランキングのクリック分岐接続（L11785–L11805：既存の商品コード→在庫詳細POPや他モード・集計値・Excel出力は無変更）
    - `ast.parse` による構文チェック `SYNTAX_OK` を確認済み。
  - **自動テスト × 段階的ファイル分割の連携方針を整理**：
    - `app.py` はトップレベルで認証ゲート（`st.stop()`）やGoogleドライブ同期が走るため直接 `import` 不可。まずは Streamlit 非依存の純粋関数を切り出し、`app.py` 側で同名再インポート（完全互換）した上でダミーデータのみの `pytest`（実データ・認証情報ゼロ、`requirements-dev.txt` 分離）を導入する方針。
    - 分割ステップ案：**Step 1** `core/`（定数・正規化・`finalize_sales_df`・`_dedupe_amazon_seller_monthly`・`_parse_raw_df_to_standard`・在庫アラート集計）＋最優先 `pytest` → **Step 2** `exports/`（Excel/PPTX/AI用`.md`出力）→ **Step 3** `views/`（共通 `filtered` 非依存の楽天分析・Amazon売れ筋リサーチ等を1画面ずつ）。認証・Drive同期/キャッシュ・共通フィルタ周辺は高リスクのため Step 4 以降へ後回し。
  - `GEMINI.md` に `PLAN.md` 読込・更新ルールを追記済み。
- **次のアクション**
  - [x] 会社PCで `📦 商品別売上ランキング`（商品コード別・全取引先合算）を起動し、画面動作を確認する。
  - [x] 保守性向上 **Step 1（`core/` 純粋関数の切り出し＋自動テスト導入）** を実施する。
  - [x] `PLAN.md` および `GEMINI.md` の更新を git でプッシュしてPC間同期する。

### 2026-12-09：安全網整備・ログフォルダ整理・Step 1分割＋バグ2件修正（会社PC実装＆確認完了）
- **実施・完了事項**
  1. **二重バックアップ＆安全運用ルール整備**
     - `_backups/app_20261209_before_step1.py` へ物理退避＋復元用タグ `backup/before-step1-20261209`・作業ブランチ `refactor/split-step1-core` を作成。
     - `GEMINI.md` に大規模改修時の二重バックアップ、`git add .` 禁止（ファイル名明示）、コミット接頭辞統一、本番統合前3段階検証（構文→自動テスト→ローカル画面確認）、ロールバック手順を追記。
  2. **Googleドライブ側のログテキスト整理**
     - `G:\マイドライブ\売上ダッシュボード\テキスト\` を作成し、6本の `sync_*_log.txt` を移動。
     - 出力元の定期同期スクリプト6本（`run_morning_sync.bat`, `run_b2b_daytime_sync.bat`, `sync_amazon_all.bat`, `sync_b2b_local.py`, `sync_amazon_sp_local.py`, `sync_amazon_ads_local.py`）のログ出力先を `テキスト\` へ統一。
  3. **段階的分割 Step 1（`core/` 切り出し）＋自動テスト導入**
     - `core/normalizers.py`・`core/sales_calc.py` を新設し、`app.py` からは同名再インポートで完全互換維持（約340行削減）。
     - 実データ・認証情報を一切使わないダミーデータ専用テスト `tests/test_normalizers.py`・`tests/test_sales_calc.py`（全16ケース、`unittest` / `pytest` 両対応）および `requirements-dev.txt` を追加。
  4. **ローカル画面確認で見つかった重大バグ2件を修正・確認OK**
     - 営業会議ダッシュボードの `ValueError: too many values to unpack (expected 4, got 7)`（`_build_sales_lookup_cache` 呼び出し4箇所）を解消。
     - `_parse_ym_from_filename_or_override` の正規表現誤マッチ（`2025年/2025年12月.csv` の親フォルダ年＋ファイル名年が誤結合し、`2027年1〜6月` 誤混入および `2025年12月` の `2026年12月` 上書きが発生していた不具合）を修正し、既存キャッシュの誤登録・未来月アマゾンセラー行を自動除去＋再取込する保護と回帰テストを追加。
     - 構文チェック（全7ファイルOK）・自動テスト（16/16 OK）・ローカル `streamlit run app.py` 画面確認OK。
- **次のアクション**
  - [x] 本番（Streamlit Cloud）の反映後、クラウド側でも当月（2026年12月）と営業会議ダッシュボード表示が正常であることを確認する。
  - [x] 次回の保守改修として **Step 2（`exports/`：Excel・会議比較シート・PPTX 生成の切り出し）** に着手する（作業前に再度二重バックアップを作成）。
  - [x] 希望に応じて、平日17:15の `PLAN.md` 自動更新オートメーションを設定する。

### 2026-12-09（午後）：平日17:15自動メモ更新設定・Step 2（`exports/`）分割・ローカル `st.secrets` 安全化（会社PC実装＆確認完了）
- **実施・完了事項**
  1. **平日 17:15 `PLAN.md` 自動引き継ぎ更新（方法A）を作成**
     - オートメーション名：`平日17:15 PLAN.md 自動引き継ぎ更新`（毎週 月〜金 17:15 JST、当日の Git 変更履歴から `PLAN.md` のみを自動更新・プッシュ）。
     - 自宅PCは引き続き相談・閲覧専用（コード編集なし）の運用で確定。
  2. **Step 2 前の二重バックアップ作成**
     - 物理退避：`_backups/app_20261209_before_step2.py`
     - Git 安全ポイント：復元用タグ `backup/before-step2-20261209` ／ 作業ブランチ `refactor/split-step2-exports`
  3. **段階的分割 Step 2（`exports/` 帳票出力モジュールの切り出し）＋ダミーテスト追加**
     - `exports/__init__.py`、`exports/excel_export.py`（`generate_excel_bytes`, `build_meeting_comparison_card_data`, `render_meeting_card_html`, `generate_meeting_comparison_excel`, `generate_meeting_top_cust_excel`）、`exports/pptx_meeting.py`（`generate_sales_meeting_pptx`）を新設。
     - `app.py` からは同名インポートに差し替え（約700行削減、既存関数名・引数・戻り値・`st.session_state` キー変更なし）。
     - ダミーデータ専用テスト `tests/test_exports.py`（5ケース：Excel・比較シートHTML・PPTX 6スライド生成）を追加。
  4. **ローカル確認で見つかった `StreamlitSecretNotFoundError` を修正**
     - ローカル PC に `.streamlit/secrets.toml` が無い場合に `app.py` 12104行目付近（`B2B_CLIENT_ID` / `B2B_CLIENT_SECRET` / `load_b2b_token_info`）で例外が発生し、`商品提案・進捗管理`・`Amazon売れ筋リサーチ` 等が開けなかった不具合を `_safe_st_secret_get()` で安全化（Streamlit Cloud 本番の動作は不変）。
  5. **3段階検証すべて合格 → `main` 統合**
     - ① 構文チェック：全 11 ファイル OK（`SYNTAX_ALL_OK: 11`）
     - ② 自動テスト：全 21 件 OK（`Ran 21 tests — OK`）
     - ③ ローカル `streamlit run app.py` 画面確認：全 Excel / PowerPoint 出力、`商品提案・進捗管理`、`Amazon売れ筋リサーチ` すべて正常動作確認 OK。
- **次のアクション**
  - [ ] Automations ダッシュボードで `平日17:15 PLAN.md 自動引き継ぎ更新` を ON にする（未有効化の場合）。
  - [x] 本番（Streamlit Cloud）反映後、クラウド側でも営業会議ダッシュボードの比較シート・Excel/PPTX 出力が正常に動作するか確認する。
  - [ ] 次回の保守改修として **Step 3（独立性の高い1画面単位の `views/` 分割、例：楽天分析・Amazon売れ筋リサーチなど）** を検討・実施する（着手前に二重バックアップを作成）。

### 2026-12-09（午後2）：本番確認完了・2026年11月アマゾンセラー12円バグ原因特定＆再発防止修正
- **確認結果・発生事象**
  - 本番（Streamlit Cloud）で当月データ・営業会議ダッシュボード・比較シート・Excel/PPTX出力・導入社数クリック等すべて正常確認OK。
  - 一点のみ、「担当者別 売上＆目標達成分析（2026年11月）」の水原の販売金額にアマゾンセラー売上が反映されず、内訳が `商品コード: 20261102 / 数量: 1 / 販売金額: 12円` の1行になっていた。
- **原因と復旧**
  - 原因：ヘッダ無し弥生CSV（売上日 `20261102`）が `_read_amazon_seller_csv` へ誤読され（4列目＝売上日→商品コード、19列目÷1.1→12円、重複圧縮で1行化）、さらにクラウド通常同期が `アマゾン売上\2026年\` サブフォルダをスキップしていたため、ゴミ1行がキャッシュを上書きしたまま残っていた。
  - 復旧：管理人メニュー「売上CSV追加」から2026年11月のアマゾンセラー売上CSVを再投入して本番データを復旧済み。
- **再発防止のコード修正（検証完了）**
  1. `core/sales_calc.py`：`_parse_amazon_seller_dataframe`（弥生CSV・日付SKU誤読拒否）、`_is_amazon_monthly_csv_candidate`（`月`単体での誤判定廃止）、`_should_replace_amazon_monthly_cache`（健全キャッシュへの異常激減・ゴミ行上書きガード）を追加。
  2. `app.py`：`_run_gdrive_sync_core` の `アマゾン売上\20XX年\` 年別サブフォルダ同期対応、`_read_amazon_seller_csv` の厳密デコード優先化、Parquetマージ前パージ化、管理人メニュー誤アップ時の警告表示を追加。
  3. `tests/test_sales_calc.py`：ダミーデータのみの回帰テスト3件を追加。
  4. 構文チェック（`SYNTAX_OK`）・自動テスト（全24件 `OK`）合格。
- **次のアクション**
  - [x] 本番（Streamlit Cloud）反映後、2026年11月の水原・アマゾンセラー売上が正常に維持されていることを確認する（確認OK・Reboot app で即時反映確認済み）。
  - [x] 次回の保守改修として **Step 3-1（`views/rakuten_view.py`：楽天分析画面の分離）** を実施する。

### 2026-12-09（午後3）：Step 3-1 楽天分析画面の分離（`views/rakuten_view.py`）・2万行切り達成（会社PC実装＆確認完了）
- **実施・完了事項**
  1. **Step 3-1 前の二重バックアップ作成**
     - 物理退避：`_backups/app_20261209_before_step3_rakuten.py`
     - Git 安全ポイント：復元用タグ `backup/before-step3-rakuten-20261209` ／ 作業ブランチ `refactor/split-step3-rakuten`
  2. **段階的分割 Step 3-1（`views/rakuten_view.py` 切り出し）＋ダミーテスト追加**
     - `views/__init__.py`、`views/rakuten_view.py` を新設し、`🛍️ 楽天：商品分析＆売れない原因診断 (CSV)` の同期・CSV解析・原因診断・過去比較・AI用Markdown出力・5ビューUIを分離。
     - `app.py` からは同名インポート＋`render_rakuten_analysis_view(...)` 呼び出しに差し替え（**21,349行 → 19,821行：1,528行削減、2万行切り達成**／既存関数名・`st.session_state` キー変更なし）。
     - ダミーデータ専用テスト `tests/test_rakuten_view.py`（5ケース）を追加。
  3. **ローカル画面確認で見つかった `matplotlib` 未記載を解消**
     - 楽天画面の②年別重ねグラフ・④4象限マップで使用している `matplotlib` が `requirements.txt` に未記載だったため追記。
  4. **3段階検証すべて合格 → `main` 統合**
     - ① 構文チェック：全 14 ファイル OK（`SYNTAX_ALL_OK: 14`）
     - ② 自動テスト：全 29 件 OK（`Ran 29 tests — OK`）
     - ③ ローカル `streamlit run app.py` 画面確認：楽天5ビュー・Excel保存・Markdown出力・他画面すべて正常確認 OK。
- **運用メモ（Streamlit Cloud 反映時の注意）**
  - `core/`・`exports/`・`views/` などサブモジュールに新規ファイル・新規関数を追加した直後、Streamlit Cloud のホットリロードで `ImportError` が出た場合は、画面右下「**Manage app**」→ 右上「**⋮**」→「**Reboot app**」で Python プロセスを再起動すれば解消する。
- **次のアクション（Step 3 続き）**
  - [x] 本番（Streamlit Cloud）反映後、必要に応じて「Reboot app」を行い、楽天画面（5ビュー・グラフ2種・Excel/Markdown出力）が正常動作することを確認する（問題なし確認済み）。
  - [x] **Step 3-2**：`🔍 Amazon売れ筋リサーチ` を `views/amazon_research_view.py` へ分離する。

### 2026-12-09（午後4）：Step 3-2 Amazon売れ筋リサーチ分離（`views/amazon_research_view.py`）完了
- **実施・完了事項**
  1. **Step 3-2 前の二重バックアップ作成**
     - 物理退避：`_backups/app_20261209_before_step3_amz_research.py`
     - Git 安全ポイント：復元用タグ `backup/before-step3-amz-research-20261209` ／ 作業ブランチ `refactor/split-step3-amz-research`
  2. **段階的分割 Step 3-2（`views/amazon_research_view.py` 切り出し）＋ダミーテスト追加**
     - `views/amazon_research_view.py` を新設し、セラースプライト同期・Parquetキャッシュ・Excel高速読込・重複除去・Notebook用Markdown出力・3ビューUI一式を分離（暗黙グローバル `res_df` 参照・`globals()` 依存も安全に解消）。
     - `app.py` は **19,821行 → 18,904行（917行削減）**。868行目のキャッシュクリア参照も含め既存関数名・`st.session_state` キー完全互換維持。
     - ダミーデータ専用テスト `tests/test_amazon_research_view.py`（5ケース）を追加。
  3. **3段階検証すべて合格 → `main` 統合**
     - ① 構文チェック：全 16 ファイル OK（`SYNTAX_ALL_OK: 16`）
     - ② 自動テスト：全 34 件 OK（`Ran 34 tests — OK`）
     - ③ ローカル `streamlit run app.py` 画面確認：ページ・Amazonリンク・企画提案へ送る・Excel出力・Markdown出力すべて正常確認 OK。
- **次のアクション**
  - [x] 機能追加：「💡 商品提案・進捗管理」で登録済み（誤クリック・不要分含む）の提案商品を安全に削除できる機能を追加する（詳細パネル上部バー `🗑️ 削除` ＋一覧直下の一括削除パネル実装・ローカル動作確認OK）。
  - [ ] 本番（Streamlit Cloud）反映後、「Amazon売れ筋リサーチ」および「商品提案・進捗管理」の削除UIが正常に動作するか確認する（新規モジュール追加を含むため、必要に応じて `Manage app → ⋮ → Reboot app` を実施）。
  - [ ] 以降の保守改修 **Step 3-3** 候補：`📢 Amazon広告ROAS・損益分岐分析`（約1,925行削減）→ `📦 Amazon注文・FBA出荷実績（SP-API）`（約2,166行削減）。

### 2026-12-09（夕方）：Step 3-3 作業ブランチ待機＆「社内スタッフ向け AI資料共有・NotebookLM活用」相談メモ（自宅PC引き継ぎ用）
- **Step 3-3（Amazon広告ROAS分離）の現在状況**
  - 二重バックアップ済み：`_backups/app_20261209_before_step3_amz_ads.py` ／ タグ `backup/before-step3-amz-ads-20261209`。
  - 作業ブランチ `refactor/split-step3-amz-ads` 上で `views/amazon_ads_view.py` 切り出し（`app.py` 18,953行 → 17,065行：1,888行削減）＋ `tests/test_amazon_ads_view.py` 追加済み。
  - 構文チェック全 18 ファイル `SYNTAX_ALL_OK`・自動テスト全 39 件 `OK`・AST未定義シンボルゼロ確認済み。会社PCでのローカル画面確認後に `main` 統合予定（`main` 未マージ）。
- **質問・相談内容（自宅で続きを相談するテーマ）**
  - 社内の営業スタッフが NotebookLM にある資料を見たい場合、水原以外の別アカウントの Antigravity から依頼しても資料は見られるか？
  - 依頼するだけで求める資料を用意できれば営業しやすくなるため、現実的な仕組みを検討したい。
- **ここまでの結論・整理した3案**
  - 別アカウントの Antigravity から水原の非公開 NotebookLM を直接読むことは不可（セキュリティ上の権限境界＋NotebookLM直接連携プラグインなし）。
  - ただし以下3案で「依頼するだけで営業資料を用意できる仕組み」を実現可能：
    1. **案① NotebookLM の共有機能（最速・設定ゼロ）**：社内スタッフの Google アカウントへ「チャットのみ（質問専用）」で共有。Antigravity 不要で PC/スマホから質問・たたき台作成可。
    2. **案② Googleドライブ共有フォルダ × 公式プラグイン（Antigravity で提案書・スライド生成まで行う場合）**：NotebookLM 用の `.md` / 商品資料をドライブの共有フォルダ（例：`営業共有_AI資料/`）へ置き、スタッフ側の Antigravity に Google Drive / Docs / Slides 公式プラグインを各自のアカウントで紐づけて資料作成を依頼。
    3. **案③ 現行の売上ダッシュボードに統合（将来案）**：既存のスタッフログイン画面に共有 NotebookLM への直通リンクや、将来的な Gemini API 資料生成機能を組み込む。
  - **運用上の重要ポイント**：営業へ公開してよい資料（商品強み・市場分析・提案書）と非公開資料（原価・全社粗利・個人情報等）で Notebook／共有フォルダを分離すること。
- **次のアクション（自宅PCでの相談ポイント）**
  - [ ] 社内営業スタッフの IT スキル・運用負荷・見せたい資料範囲を踏まえ、案①・②・③のどれ（または組み合わせ）で始めるか設計を詰める。
  - [ ] 共有してよい資料と非公開資料の仕分けルール・フォルダ構成・Notebook の分け方を決める。
  - [x] 会社PC側では `refactor/split-step3-amz-ads` のローカル画面確認が完了次第、`main` へ統合する。

### 2026-12-10（午前）：Step 3-3統合・Step 3-4 Amazon注文/FBA出荷分離（`views/amazon_orders_view.py`）・過去月カレンダー対応完了
- **実施・完了事項**
  1. **Step 3-3（`📢 Amazon広告ROAS・損益分岐分析` → `views/amazon_ads_view.py`）のローカル確認OK → `main` 統合（`d7f5a91`）**
     - `app.py` 18,953行 → 17,065行（1,888行削減）。
  2. **Step 3-4（`📦 Amazon注文・FBA出荷実績（SP-API）` → `views/amazon_orders_view.py`）実施＆ `main` 統合（`8005ce8`）**
     - 二重バックアップ：`_backups/app_20261210_before_step3_amz_orders.py` ／ タグ `backup/before-step3-amz-orders-20261210` ／ ブランチ `refactor/split-step3-amz-orders`。
     - `views/amazon_orders_view.py`・`tests/test_amazon_orders_view.py` を新設。キャッシュクリア対象の6関数を `app.py` 冒頭で同名再インポートして完全互換維持。
     - `app.py` は **17,065行 → 14,933行（2,132行削減・ついに1万4千行台達成！）**。
  3. **機能改善：Amazon注文・FBA出荷実績で過去月セラー売上CSVをカレンダー自動検出（方法A）**
     - `discover_amz_order_files` を拡張し、`アマゾン売上\20XX年\` の年別サブフォルダおよびクラウド同期キャッシュ（`amz_...csv`）をフォールバック対象に追加（`日別`・広告・弥生・楽天CSVは除外）。
     - 構文チェック全 20 ファイル `SYNTAX_ALL_OK`・自動テスト全 **45件 OK**・ローカル画面確認 OK。
- **次のアクション**
  - [ ] 本番（Streamlit Cloud）反映後、必要に応じて「Manage app → ⋮ → Reboot app」を実施し、Amazon広告ROAS・Amazon注文/FBA出荷（過去月カレンダー含む）・商品提案/進捗管理が正常動作することを確認する。
  - [x] **Step 3-5**：`💡 商品提案・進捗管理` を `views/proposals_view.py` へ分離する。

### 2026-12-10（午前2）：Step 3-5 商品提案・進捗管理分離（`views/proposals_view.py`）＆ `fitz` ローカル安全化完了
- **実施・完了事項**
  1. **Step 3-5 前の二重バックアップ作成**
     - 物理退避：`_backups/app_20261210_before_step3_proposals.py`
     - Git 安全ポイント：復元用タグ `backup/before-step3-proposals-20261210` ／ 作業ブランチ `refactor/split-step3-proposals`
  2. **段階的分割 Step 3-5（`views/proposals_view.py` 切り出し）＋ダミーテスト追加**
     - `views/proposals_view.py` を新設し、Drive抽出キャッシュ・同時編集マージ/削除ロジック（純粋関数 `apply_proposals_mutations`）・Excel 1ページPNG変換・ツリーテーブル・詳細パネル・Notebook用Markdown出力・画面UI一式を分離。
     - `app.py` は **14,933行 → 13,446行（1,487行削減）**。Amazon売れ筋リサーチ連携用の互換ラッパー（`load_saved_proposals` / `merge_and_save_proposals`）を維持。
     - ローカルPCで `pymupdf`（`fitz`）未導入時にクラッシュしないよう `render_excel_sheet_as_1page_png` に `try/except ModuleNotFoundError` ガードを追加（本番動作不変）。
     - ダミーデータ専用テスト `tests/test_proposals_view.py`（4ケース）を追加。
  3. **3段階検証すべて合格 → `main` 統合**
     - ① 構文チェック：全 22 ファイル OK（`SYNTAX_ALL_OK: 22`）
     - ② 自動テスト：全 **49件 OK**（`Ran 49 tests — OK`）
     - ③ ローカル `streamlit run app.py` 画面確認：商品提案・詳細パネル・削除UI・Amazon売れ筋リサーチすべて正常確認 OK。
- **次のアクション（Step 3 後半候補）**
  - [x] 本番（Streamlit Cloud）で新規5画面（楽天・Amazon売れ筋リサーチ・Amazon広告ROAS・Amazon注文/FBA出荷・商品提案）の反映確認（問題なし）。
  - [x] 次回分割候補：
    1. **Step 3-6**：`🚀 次回値上げ・価格改定シミュレーター` → `views/price_revision_view.py` 完了
    2. **Step 3-7**：`🏛️ 営業会議ダッシュボード（統合版）` → `views/meeting_dashboard_view.py` 完了
    3. **Step 3-8**：`🧮 簡易見積＆利益シミュレーター` → `views/quotation_view.py` 完了

### 2026-12-10（午前3）：Step 3-6〜3-8（価格改定・営業会議・簡易見積）3画面一括分離 ＆ `ABA-507` 除外対応完了
- **実施・完了事項**
  1. **Step 3-6〜3-8 前の二重バックアップ作成**
     - 物理退避：`_backups/app_20261210_before_step3_6to8.py`
     - Git 安全ポイント：復元用タグ `backup/before-step3-6to8-20261210` ／ 作業ブランチ `refactor/split-step3-6to8`
  2. **段階的分割 Step 3-6〜3-8（3ビュー＋ダミーテスト12件追加）**
     - **Step 3-6** `views/price_revision_view.py`＋`tests/test_price_revision_view.py`（4件）：原紙Excel同期・読込（`with pd.ExcelFile(...)` でWindowsファイルロック解消）・ランク倍率計算・横一列テーブル指標算出・UI一式を分離。
     - **Step 3-7** `views/meeting_dashboard_view.py`＋`tests/test_meeting_dashboard_view.py`（4件）：会議Notebook用Markdown・5キャッシュ集計関数（純粋集計関数分離＆暗黙グローバル依存解消）・遅延読込マスタ戻り値反映・5タブUI一式を分離。
     - **Step 3-8** `views/quotation_view.py`＋`tests/test_quotation_view.py`（4件）：候補SKUマスタ構築・ロット/ランク優先単価解決・角印付きExcel生成・3タブUI一式を分離。
     - **追加修正**：簡易見積シミュレーターの候補SKUリストおよび明細エディタから誤登録品番 `ABA-507` を除外（`EST_EXCLUDED_SKUS = {"ABA-40", "ABA-507"}`、正規品番 `ABA-507WH` は維持）。
     - `app.py` は **13,445行 → 11,104行（2,341行削減）**。
  3. **3段階検証すべて合格 → `main` 統合・プッシュ**
     - ① 構文チェック：全 28 ファイル OK（`SYNTAX_ALL_OK: 28`）
     - ② 自動テスト：全 **61件 OK**（`Ran 61 tests — OK`）
     - ③ ローカル `streamlit run app.py` 画面確認：3画面ともサクサク動作・問題なし（`ABA-507` のみ指摘を受け除外対応済）。
- **次のアクション（Step 3 残り候補）**
  - [x] 本番（Streamlit Cloud）反映後、価格改定・営業会議・簡易見積（`ABA-507` 除外含む）の動作確認（問題なし）。
  - [x] 次回分割候補：
    1. **Step 3-9**：`⚡ 楽楽B2B：リアルタイム受注＆見込み速報 (API)` → `views/b2b_realtime_view.py` 完了
    2. **Step 3-10**：`🛒 アマゾン日別注文数＆利益計算出力` → `views/amazon_daily_view.py` 完了
    3. **Step 3-11**：`🏭 在庫・確保数＆発注検討アラート` → `views/inventory_alert_view.py` 完了

### 2026-12-10（昼）：Step 3-9〜3-11（楽楽B2B・アマゾン日別・在庫アラート）3画面一括分離完了
- **実施・完了事項**
  1. **Step 3-9〜3-11 前の二重バックアップ作成**
     - 物理退避：`_backups/app_20261210_before_step3_9to11.py`
     - Git 安全ポイント：復元用タグ `backup/before-step3-9to11-20261210` ／ 作業ブランチ `refactor/split-step3-9to11`
  2. **段階的分割 Step 3-9〜3-11（3ビュー＋ダミーテスト11件追加）**
     - **Step 3-9** `views/b2b_realtime_view.py`＋`tests/test_b2b_realtime_view.py`（3件）：B2B API・トークン・ディスクキャッシュ・受注/明細テーブル構築（純粋関数分離）・4大サマリー＆アラート・商品ランキング・UI一式を分離（キャッシュクリア連携・`get_valid_b2b_access_token` 互換ラッパー・`b2b_drill_staff` 維持）。
     - **Step 3-10** `views/amazon_daily_view.py`＋`tests/test_amazon_daily_view.py`（5件）：日別CSVパス解析・ビジネスレポート読込・SP-APIリアルタイム注文取得＆TSVパーサー・月次統合キャッシュ・3種Excel出力・UI一式を分離（3画面共用の `load_amazon_sku_and_profit_masters` は `app.py` 残置、SP-API取得後のキャッシュクリアを直接参照へ安全化）。
     - **Step 3-11** `views/inventory_alert_view.py`＋`tests/test_inventory_alert_view.py`（3件）：5段階在庫ステータス集計・絞り込み/ソート・モバイル列抽出・弥生確保明細抽出・UI一式を分離（直後の共有ポップアップ群は `app.py` 残置、0件時17列空DFガード追加）。
     - `app.py` は **11,104行 → 8,496行（2,608行削減）**。
  3. **3段階検証すべて合格 → `main` 統合・プッシュ**
     - ① 構文チェック：全 34 ファイル OK（`SYNTAX_ALL_OK: 34`）
     - ② 自動テスト：全 **72件 OK**（`Ran 72 tests — OK`）
     - ③ ローカル `streamlit run app.py` 画面確認：3画面とも問題なし。
- **次のアクション（Step 3 仕上げ候補）**
  - [x] 本番（Streamlit Cloud）反映後、楽楽B2B・アマゾン日別・在庫アラートの動作確認（問題なし）。
  - [x] 残りの画面分割：
    1. **Step 3-12**：`🏷️ ランク価格マスタ一覧` ＋ 売上分析系8画面 → `views/rank_price_view.py` / `views/sales_analysis_view.py` 完了

### 2026-12-10（午後）：Step 3-12（全画面分離フェーズ完全完了！）＆ 2件の実機不具合修正
- **実施・完了事項**
  1. **Step 3-12 前の二重バックアップ作成**
     - 物理退避：`_backups/app_20261210_before_step3_12.py`
     - Git 安全ポイント：復元用タグ `backup/before-step3-12-20261210` ／ 作業ブランチ `refactor/split-step3-12`
  2. **段階的分割 Step 3-12（残り9画面すべて分離・全20画面モジュール化達成！）**
     - **Step 3-12a** `views/rank_price_view.py`＋`tests/test_rank_price_view.py`（3件）：ランク価格マスタ一覧の純粋加工・絞り込み・UI一式を分離。
     - **Step 3-12b** `views/sales_analysis_view.py`＋`tests/test_sales_analysis_view.py`（5件）：売上分析系8画面（得意先別・商品別・担当者別・新商品・上位社比較・上位客先・商品別前年比・得意先別前年比）および `build_sales_analysis_notebook_markdown`・`_calc_b2b_unship_raw_all_cached` を分離。
     - `app.py` は **8,496行 → 7,342行（1,154行削減）**。全20画面が `views/` 配下13モジュールへ完全分離され、体感速度も大幅に向上。
  3. **ローカル実機確認で見つかった2件の不具合を即座に修正**
     - **ランク価格マスタ一覧の商品名空白バグ**：列探索がD列（`商品管理番号`）に先にヒットしていたのを、候補名優先（E列 `商品番号` 最優先・`商品管理番号` は最後）へ修正。
     - **楽楽B2B リアルタイム受注の出荷済売上ズレ（12/04 1件・¥124,100漏れ）＆ Windows SSLエラー**：
       - `urllib.request.urlopen` 全箇所へ `certifi.where()` の正規 `ssl.SSLContext` を適用し、Windows Python 3.14 での `CERTIFICATE_VERIFY_FAILED` を解消。
       - 過去受注→当月出荷分の遡りスキャンを細かい窓（上限40ページ/窓＋リトライ）へ強化し、通常は高速な75日スキャン、長期予約出荷漏れ対策として `180日深掘り` チェックボックス（ON時180日遡り）を追加。ローカル実機で 698件 / ¥30,115,313 の1円単位完全一致を確認。
  4. **3段階検証すべて合格 → `main` 統合・プッシュ**
     - ① 構文チェック：全 38 ファイル OK（`SYNTAX_ALL_OK: 38`）
     - ② 自動テスト：全 **81件 OK**（`Ran 81 tests — OK`）
     - ③ ローカル `streamlit run app.py` 画面確認：全画面＆修正2件とも完全解消を確認。
- **次のアクション**
  - [x] 本番（Streamlit Cloud）反映後、必要に応じて「Manage app → ⋮ → Reboot app」を実施し、ランク価格マスタ一覧・売上分析系・楽楽B2Bの最終確認を行う（完了）。
  - [ ] Step 3（画面モジュール分離）完全完了！今後は新機能追加・運用改善・必要に応じたデータ読込層（`data_loader`）整理を余裕のあるタイミングで検討。

### 2026-12-11：AI営業アシスタント v3.0（🏆 エース完全体）新設 ＆ 商品提案・進捗管理ダッシュボード改修（本番反映）
- **実施・完了事項**
  1. **完全無料・社外送信ゼロ「🤖 AI営業アシスタント（チャット抽出）」v3.0 新設**
     - 新規モジュール：`views/ai_assistant_view.py` / `views/ai_ace_engines.py` / `views/ai_deepdive_panel.py` / `exports/assistant_pptx_export.py` ＋ ダミー自動テスト `tests/test_ai_assistant_view.py`（12件）。
     - **会話の自然な拡張＆文脈引き継ぎ**：例「電池チェッカー」→「ここ1年で売上が上がったところと下がったところを確認したい」で対象を引き継ぎ、上がった／下がった得意先・品番を4タブで同時比較。「ここ1年・ここ半年・ここ3ヶ月」の正確なカレンダー月計算および結果下の「💬 会話を広げる（次の2手目）」ナビを搭載。
     - **クリック対応テーブル → AI独自360°カルテ**：結果表の「🏢 得意先名」クリックでその場に『得意先360°攻略カルテ』（通常購入内訳＋リピート切れ＋提案済未稼働＋未提案おすすめTOP20＋低粗利値上げ候補＋12ヶ月推移＋提案PPTX/Excel）を展開。「📦 商品コード」クリックで『品番360°カルテ』（伸びた社 vs 落ちた社・平均比単価・関連提案資料）へ即切替。
     - **営業エースの4大新エンジン**：①🔥商談前「1分ブリーフ」、②💰単価バラつき・安売りチェック（-10%以上検知＆粗利改善試算）、③🔗ついで買い・クロスセル（併売率＆未導入先リスト）、④📅来月・再来月の季節先取りヒット予告（フリー在庫・欠品リスク付）。
     - **資料自動作成**：社内会議用 PowerPoint（`.pptx`）・社外提出用商談提案書 PowerPoint（粗利/原価/他社名を自動非表示）・グラフ付多シート Excel・AI/Notebook用 `.md`・会議報告/トーク台本/営業メール文面を1画面で完備。
     - **数値条件＆診断系エンジン**：売れ数100個以下・粗利率35%以下・売れ数ダウン/アップ原因特定・複数口座自動合算・ロット単価＝提案済み厳密判定・提案済未稼働診断・朝のブリーフィング・商品提案ダッシュボード連携に対応。
  2. **💡 商品提案・進捗管理ダッシュボードの厳密フィルタ・高速化・表示改善**
     - 抽出条件をユーザー指定の厳密2条件（ファイル名に「商品提案」またはフォルダパスに「新商品の提案資料は」を含む `.xlsx/.xls/.pdf`、没フォルダ除外）へ統一し、`saved_proposals.json` 側の残存ノイズ・削除済・重複も完全除外（約4,293件 → 約380件へ整理・全件初期展開でシート名を即一覧表示）。
     - 6桁フォルダ `YYYYMM` 優先の提案年月判定（12月反映対応）・最新スキャン＆再読込・`📅 提案年月` フィルタ・高速化（シート読込キャッシュ・遅延描画）を実施。
     - ローカルWindows環境でも本番（LibreOffice+PyMuPDF）と同等に原本画像・レイアウトを保持する Microsoft Excel COM 1ページPDFキャッシュ出力を追加（Linux本番環境では自動スキップし従来のLibreOffice経路を使用）。
  3. **3段階検証すべて合格 → `main` 統合・本番プッシュ**
     - ① 構文チェック：全 54 ファイル OK（`SYNTAX_ALL_OK: 54`）
     - ② 自動テスト：全 **95件 OK**（`Ran 95 tests — OK`）
     - ③ ローカル `streamlit run app.py` 画面確認：AI営業アシスタント v3.0・商品コードクリック修正・商品提案ダッシュボードすべて確認済み。
- **次のアクション**
  - [ ] 本番（Streamlit Cloud）反映後、新規モジュール追加（`views/ai_assistant_view.py`, `views/ai_ace_engines.py`, `views/ai_deepdive_panel.py`, `exports/assistant_pptx_export.py`）の読み込みのため **「Manage app → ⋮ → Reboot app」** を1回実施し、本番画面で AI営業アシスタントと商品提案ダッシュボードを確認する。
  - [ ] 本番確認後、実運用で見つかった改善要望・追加したい切り口があれば随時ブラッシュアップ。

### 2026-12-14（自宅PC相談）：外出先5秒即答 在庫チャット・疑似RT在庫・リアルタイム確保（`ec_order_id`自動消込）・見積/価格変更の言葉入力設計
- **質問・相談内容**
  1. オーケストレーション／スワーム等の複数エージェント活用イメージの確認と、読み取り専用での並列アイデア探索テスト。
  2. 外出先（スマホ）や電話応対中にロジザード画面を見ず・会社へ電話せず、チャットで「在庫数・未検品在庫・確保数・次回入荷日＆個数・大口可否」を確実に即答できる仕組みの設計。
  3. 朝8:30自動DLのロジザード在庫CSV × 楽楽B2B（スマレジEC・B2B）APIによる「疑似リアルタイム在庫」、ダッシュボード完結の「確保管理（出荷時の自動消込含む）」、および見積書・価格変更CSVの言葉入力の設計。
- **決定事項・前提ルール（取捨選択）**
  - **利用除外**：`🚀 次回値上げ・価格改定シミュレーター`（`views/price_revision_view.py`）は使用しないため、今後の連携・検討対象から除外。
  - **不採用（見送り）**：注文登録CSVのチャット文章入力（品目数が多く文章入力はかえって大変なため対象外）。
  - **業務リズム前提**：8:30始業 → 午前中に注文データをロジザード投入 → 14:00までに出荷完了 → 17:30終業（14時以降の追加投入は少なめ）。ロジザード在庫CSVの自動DLは **朝 8:30（始業時）** を基準とする（発注検討用Antigravityで自動DLテスト中）。
  - **設置場所の方針**：見積書作成・価格変更CSVの「言葉入力バー」は、`views/quotation_view.py` の上部に直接配置する（未登録 `99999` になった行を視覚的にすぐ手動修正でき、1画面で完結するため。外出先のAIチャットからも共通パーサー＋1タップ転送で連携）。
- **確定した4本柱の設計（完全無料・社外送信ゼロ・既存資産流用）**
  1. **疑似リアルタイム在庫コア（`core/inventory_calc.py` 新設）＆現行コードの5大落とし穴修正**
     - **計算式**：朝8:30ロジザード基準日 `D` の出荷可能数（`avail_qty`）から、`①出荷日 >= D の当日出荷済B2B ＋ ②未出荷B2B（キャンセル除外）`（8:30既引当超過分）＋有効確保数＋動的バッファを差し引く（14:00出荷完了〜翌朝8:30の間で在庫が戻って見えるズレを構造上ゼロにする）。
     - **先に修正すべき現行コードの課題**：
       - `app.py` L2135 の `incoming_qty` 複数行重複加算バグ修正＆`max(ロジザード入荷, 発注表入荷)` の入庫後二重計上防止（未来日検証）。
       - `avail_qty` 未使用・未検品/入荷予定混入の「有効フリー在庫」と「今すぐ出荷できる在庫（青山/名古屋別）」の厳密分離。
       - クラウドDL時の `os.path.getmtime()` 上書き対策（Google Drive `modifiedTime` 等で青山・名古屋別アンカー化、`min` 判定で片倉庫遅れ検知）。
       - ロジザードCSV読込成功時は未掲載SKUを古い発注検討表へフォールバックせず `0` 扱い。
       - B2Bキャッシュの76日超ゾンビ未出荷隔離・`group_order_type` 親子重複ガード・全マスタの `clean_code_str()` 統一。
     - **4ソース鮮度ガード（確信度A/B/C）**：青山・名古屋ロジザード（`min`）・B2Bキャッシュ・確保データ・発注検討表の更新時刻を表示。確信度C時は「🟢即納OK」を強制ロックし誤回答ゼロ。スタッフモードでも在庫画面起動時のみ軽量4ファイル差分チェック。
     - **翌朝8:30 自動答え合わせログ**：前日夕方の疑似RT予測 vs 翌朝8:30実在庫の差分 `Δ` を記録し、システム外抜け出庫・二重引きを自動検知。
  2. **外出先スマホ「5秒即答 在庫チャット」（`?view=stock&mobile=1`）**
     - `views/ai_assistant_view.py` に希望数量抽出（例：「2830 500個いける？」「08PKある？」のうろ覚え・部分数字対応、`metric_filter`/売上集計への誤ルーティング解消）を追加。
     - スクロールゼロの専用在庫即答カード：大口4段階判定（🟢即納OK / 🟡要検品・確認 / 🟠次回入荷待ち・分納OK / 🔴不足）、青山/名古屋別の即納在庫・未検品在庫・確保数（誰の確保か折りたたみ）・次回入荷日＆個数・計算根拠1行を1画面に集約。
     - 画面をゴチャつかせない4気配り（色違い同シリーズ1タップ切替、不足/処分品時のみ自動分納＆即納代替品表示、社名付き質問時の御社確定単価＆JAN即答＋1タップ見積転送、1タップ返信文［社外秘マスク］＆社内確保依頼メモコピー）。
     - `views/inventory_alert_view.py` の `MOBILE_INV_COLS` に未検品・入荷予定・入荷予定日を追加、`app.py` L6035 除外リストへ `AI_ASSISTANT_VIEW_NAME` 追加、PPTX/Excelのオンデマンド遅延生成化で高速化。
  3. **ダッシュボード完結「リアルタイム在庫確保管理」＆ 注文番号（`ec_order_id`）完全自動消込**
     - 既存の同時編集セーフJSON基盤（3世代バックアップ＋Drive即時同期）で **`saved_reservations.json`** を新設。弥生確保の手動作成・`在庫確保.xlsx` 手動エクスポートを段階廃止し、在庫チャットと発注検討の確保数をリアルタイム化。
     - **注文番号（`ec_order_id`）による自動バトンタッチ＆消し忘れゼロ設計**（`views/quotation_view.py` L987–992 のAR列自動採番 `override_ec_order_id` と `views/b2b_realtime_view.py` L331 の `ec_order_id` を紐づけ）：
       1. `🔒 確保中`（確保側で差引）
       2. `📤 CSV出力済（取込待ち）`（スマレジ注文CSV出力時に `linked_ec_order_id` を自動記録。アップロードまでの空白時間も横取り防止）
       3. `🔄 B2B連携済`（B2B APIに同一 `ec_order_id` 出現で確保側差引を自動0にし、B2B側へバトンタッチ＝二重引きゼロ）
       4. `✅ 出荷完了（自動消込済）`（`commit_date` 付与で確保一覧から自動消去＝消し忘れゼロ）
     - 分納時は残数とCSV出力分を自動分割。顧客の直接B2B注文時は `(得意先名 × 品番)` 一致で「1タップ消込候補」を提示。
     - 移行期は `弥生確保（旧残分）＋ ダッシュボード確保（新規）` を併用表示し、旧残分消化後に弥生手動取込を廃止。
  4. **見積画面（`views/quotation_view.py`）上部の「💬 言葉入力バー」＋未登録 `99999` 時の過去見積ガイド**
     - 見積タブ：言葉で会社名・品番・数量を下のエディタへ一括セット。ロット/ランク未登録で `99999` になった行は目立たせ、**過去の見積単価（`saved_estimates`）＋過去売上単価を自動参考表示＆1クリック採用**（または手動修正）→ 角印付き見積Excel出力。
     - 価格変更CSVタブ（`item_class_lotmember.csv`）：「〇〇会社 商品〇〇を300円に変更」で会社・F/G列・**`新規(n)/更新(u)`自動判定**・新旧単価ビフォーアフター・原価割れ/±30%桁ミス警告付きで下の表へ自動セット → CSVダウンロード。
- **次のアクション（会社PCでの実装・テストステップ）**
  - [ ] 会社PCで2点だけ事前確認：①朝8:30自動DLのロジザードCSV出力先を `G:\マイドライブ\売上ダッシュボード\` へ統一できるか、②弥生確保伝票が事務の他業務（納品書・ピッキング等）で必須かどうか。
  - [ ] **Step A（土台＋バグ修正）**：二重バックアップ後、`core/inventory_calc.py` 新設（入荷重複修正・`avail_qty`・疑似RT在庫・4ソース鮮度ガード・大口4段階判定）＋ダミーテスト追加 → 3段階検証。
  - [ ] **Step B（スマホ5秒即答 在庫チャット）**：`views/ai_assistant_view.py`・`views/inventory_alert_view.py`・`app.py` へ専用在庫カード・大口/うろ覚え検索・`?view=stock&mobile=1`・軽量4ファイル鮮度チェックを実装＆実データで動きをテスト確認。
  - [ ] **Step C（リアルタイム確保＆`ec_order_id`自動消込）**：`saved_reservations.json` による確保登録・スマレジ注文CSV出力紐づけ・B2B API自動バトンタッチ＆出荷時自動消込を実装＆検証。
  - [ ] **Step D（見積画面の言葉入力バー＆過去見積ガイド）**：`views/quotation_view.py` 上部へ言葉一括入力バー（見積＋価格変更CSV `n/u` 自動判定＆桁ミス警告）と `99999` 時の過去見積単価表示を追加。
  - [ ] 発注検討表アプリ（`hattyu-dashboard`）との統合は、Step A〜C の実機テストで疑似RT在庫＆確保の精度を確認した後に判断する。

### 2026-12-14（自宅PC相談・後半追記）：優先順位を「チャットでのデータ作成」へシフト・コピペ一括変換・処分品＆3ヶ月不動の特価リスト確定
- **優先順位のアップデート（決定事項）**
  - ロジザード在庫の自動DLは発注検討側で自力取得できるため、ダッシュボード側の最優先は **「チャット（言葉・コピペ）でのデータ作成」**（Excel・システムが苦手な営業・事務がミスなく書類・CSVを作れる仕組み）へシフトする。
  - **追加で不採用（除外確定）**：条件つき一括％値上げCSV（値上げの仕方が異なるため不要）／商談持ち込み用の取引実績レポートExcel（当社では不要）。
  - **発注検討ダッシュボード統合の方針**：管理・メンテ面から最終的には1つのダッシュボードへ統合する方向が望ましいが、まずは今回決まった機能を一通り作って連動させてから後々検討する（裏の朝8:30自動DLと表のダッシュボードは分離維持）。
- **追加確定した機能（チャットでのデータ作成シリーズ）**
  1. **【最優先・絶対欲しい】📋 メール／LINE「丸ごとコピペ」→ 見積一括セット ＆ 一括在庫チェック**
     - 取引先から来たメールやLINEの箇条書き（会社名・品番・数量）をそのまま貼り付けるだけで自動分解し、10品目以上でも打ち込みゼロで **①見積フォームへ一括セット（`99999` 時は過去見積単価ガイド表示）** または **②一括在庫チェック（即納・未検品・確保・次回入荷日＆数）** を実行。
  2. **【採用】🏷️ 処分品 ＆ 3ヶ月以上不動在庫（新商品除く）「特価リストExcel＆特価CSV」一括作成**
     - 対象：`discontinued == "処分品"` ＋ 直近3ヶ月出荷0個かつ在庫あり（新商品を自動除外）。在庫原価金額が大きい順に一覧化。
     - 特価ルールを1発計算：**利益率指定（例：利益率10% / 15% / 20%）**・**最低下代と同じ**・原価トントン（原価割れ赤警告）＋チェック選定＆個別手動修正。
     - 出力：**①取引先配布用「特価セールご案内Excel（自社原価・粗利は完全自動カット）」**、**②特定得意先向け「特価 `item_class_lotmember.csv`（`n/u` 自動判定）」**。社内確認用に回収キャッシュ総額・粗利総額・過去購入先も表示。
  3. **【試作してテスト判断】📊 バイヤー提出用「商品提案リストExcel（原価自動カット）」**
     - 指定得意先・カテゴリ／品番で、JAN・参考上代・御社確定下代・即納可否だけを入れた提出用Excelを1発生成（まずは試作して使い勝手を検証）。
- **会社PCでの改訂優先ステップ**
  - [ ] **最優先①**：見積画面（`views/quotation_view.py`）上部の **「💬 言葉入力＆メール/LINE丸ごとコピペ」バー**（見積一括セット＋`99999` 過去見積ガイド＋価格変更CSV `n/u` 自動判定＆桁ミス警告）。
  - [ ] **最優先②**：**処分品＆3ヶ月不動在庫（新商品除く）「利益率10%／最低下代同一」特価リストExcel＆特価CSV一括作成**。
  - [ ] **最優先③（試作テスト）**：**バイヤー提出用「商品提案リストExcel（原価自動カット）」**。
  - [ ] **次点④**：上記と連動する **疑似RT在庫コア（`core/inventory_calc.py`＋5バグ修正）→ 外出先スマホ5秒即答在庫チャット（`?view=stock&mobile=1`）→ ダッシュボード完結リアルタイム確保（`saved_reservations.json`＋`ec_order_id`自動消込）**。
  - [ ] **後々検討⑤**：上記が一通り稼働・連動したタイミングで、発注検討ダッシュボードの画面統合を判断する。
