# -*- coding: utf-8 -*-
"""
🤖 AI営業アシスタント：自然文クエリ解析・正規化・意図ルーティング
（Streamlit 非依存の純粋ロジック）
"""
import re
import unicodedata

import pandas as pd

from core.normalizers import _now_jst_safe
from views.ai_help_guide import detect_help_guide_topic


_VOICE_SKU_PREFIX_MAP = (
    ("エービーオー", "ABO"),
    ("えーびーおー", "ABO"),
    ("えいびーおー", "ABO"),
    ("エーディーエス", "ADS"),
    ("えーでぃーえす", "ADS"),
    ("えいでぃーえす", "ADS"),
    ("エーケーエス", "AKS"),
    ("えーけーえす", "AKS"),
    ("エーエイチエル", "AHL"),
    ("えーえいちえる", "AHL"),
    ("エービーエー", "ABA"),
    ("えーびーえー", "ABA"),
    ("エーアイシー", "AIC"),
    ("えーあいしー", "AIC"),
)

_VOICE_SKU_SUFFIX_MAP = (
    ("ピーケー", "PK"),
    ("ぴーけー", "PK"),
    ("ビーケー", "BK"),
    ("びーけー", "BK"),
    ("ダブリューエイチ", "WH"),
    ("だぶりゅーえいち", "WH"),
    ("ビーイー", "BE"),
    ("びーいー", "BE"),
    ("ビーエル", "BL"),
    ("びーえる", "BL"),
    ("ジーワイ", "GY"),
    ("じーわい", "GY"),
    ("エヌビー", "NB"),
    ("えぬびー", "NB"),
)

_KANJI_DIGIT_VAL = {
    "〇": 0, "零": 0, "一": 1, "二": 2, "三": 3, "四": 4,
    "五": 5, "六": 6, "七": 7, "八": 8, "九": 9,
}
_KANJI_UNIT_VAL = {"十": 10, "百": 100, "千": 1000, "万": 10000}


def _kanji_num_to_int(text):
    """「三百」「二百五十」「千二百」などの漢数字を整数へ変換する純粋ヘルパー"""
    s = str(text or "").strip()
    if not s:
        return None
    if all(ch in _KANJI_DIGIT_VAL for ch in s):
        return int("".join(str(_KANJI_DIGIT_VAL[ch]) for ch in s))
    total = 0
    sec = 0
    cur = 0
    for ch in s:
        if ch in _KANJI_DIGIT_VAL:
            cur = _KANJI_DIGIT_VAL[ch]
        elif ch == "万":
            sec = (sec + (cur if cur > 0 else 1)) * 10000
            total += sec
            sec = 0
            cur = 0
        elif ch in _KANJI_UNIT_VAL:
            unit = _KANJI_UNIT_VAL[ch]
            sec += (cur if cur > 0 else 1) * unit
            cur = 0
        else:
            return None
    return total + sec + cur


_VOICE_HIRAGANA_TERM_MAP = (
    ("かくほざいこ", "確保在庫"),
    ("ざいこかくほ", "在庫確保"),
    ("かくほいちらん", "確保一覧"),
    ("かくほめいさい", "確保明細"),
    ("かくほわれ", "確保割れ"),
    ("ざいこすう", "在庫数"),
    ("ようはっちゅう", "要発注"),
    ("はっちゅうじょうきょう", "発注状況"),
    ("はっちゅうけんとう", "発注検討"),
    ("みけんぴん", "未検品"),
    ("あんぜんざいこ", "安全在庫"),
)

# 一般英単語＋数字（「TOP 10」「JAN 496...」「STEP 1」等）を誤って品番化しないための除外セット
_NON_SKU_ALPHA_WORDS = frozenset({
    "TOP", "BEST", "VOL", "NO", "NUM", "JAN", "SKU", "PAGE", "STEP",
    "RANK", "VER", "TEST", "TAB", "DAY", "MONTH", "YEAR", "CSV", "PDF",
    "PPT", "PPTX", "XLS", "XLSX", "HTTP", "HTTPS", "URL", "API", "APP",
})

# 主要得意先の読み別名辞書（ひらがな統一キー -> 正式社名に含まれるキーワード候補）
# ※order_r（マスター）.xlsx のカナ列と併用して正式社名へ解決する
_DEFAULT_CUSTOMER_KANA_ALIASES = {
    "まるきん": ("丸金",),
    "わきさんぎょう": ("和気産業",),
    "わき": ("和気産業",),
    "まるふじ": ("丸藤",),
    "まるとう": ("丸藤",),
    "ものたろう": ("モノタロウ", "MonotaRO"),
    "あまぞんべんだー": ("アマゾンベンダー",),
    "あまぞんせらー": ("アマゾンセラー",),
    "あまぞん": ("アマゾンベンダー", "アマゾン"),
    "あすくる": ("アスクル",),
    "りんべる": ("リンベル",),
    "こうなん": ("コーナン",),
    "かいんず": ("カインズ",),
    "こめり": ("コメリ",),
    "でぃーしーえむ": ("DCM",),
    "よどばし": ("ヨドバシ",),
    "びっくかめら": ("ビックカメラ",),
    "どんきほーて": ("ドン・キホーテ", "ドンキ"),
    "どんき": ("ドン・キホーテ", "ドンキ"),
    "にとり": ("ニトリ",),
    "ろふと": ("ロフト",),
    "とうきゅうはんず": ("ハンズ", "東急ハンズ"),
    "はんず": ("ハンズ",),
    "いおん": ("イオン",),
    "やまぜん": ("山善",),
    "ふじえい": ("藤栄",),
    "なかやま": ("中山",),
    "あらた": ("あらた", "アラタ"),
    "だいそう": ("大創", "ダイソー"),
    "せりあ": ("セリア",),
    "きゃんどぅ": ("キャンドゥ",),
    "しまむら": ("しまむら",),
    "つるは": ("ツルハ",),
    "まつもときよし": ("マツモトキヨシ",),
    "うえるしあ": ("ウエルシア",),
    "あさひでんき": ("旭電機",),
    "すまいるきっず": ("スマイルキッズ",),
}


def _to_hiragana_norm(text):
    """カタカナ・半角カナをすべてひらがなへ統一し、空白・記号を除去する純粋関数"""
    if text is None:
        return ""
    s = unicodedata.normalize("NFKC", str(text)).strip().lower()
    s = re.sub(r'[\s\u3000\xa0・･\-‐ー（）()「」『』【】,.、，]+', '', s)
    chars = []
    for ch in s:
        code = ord(ch)
        if 0x30A1 <= code <= 0x30F6:
            chars.append(chr(code - 0x60))
        else:
            chars.append(ch)
    return "".join(chars)


def _strip_kana_corp_suffix(hira_s):
    s = str(hira_s or "")
    for w in ("かぶしきがいしゃ", "ゆうげんがいしゃ", "ごうどうがいしゃ", "ごうしがいしゃ", "ごうめいがいしゃ", "かぶ", "ゆう"):
        s = s.replace(w, "")
    return s


def build_customer_kana_alias_map(customer_master_df):
    """
    order_r（マスター）.xlsx の顧客シート（customer_master_df）に会社名カナ列があれば
    {ひらがな統一読み: [正式社名, ...]} の辞書を自動構築する純粋関数。
    """
    out = {}
    if customer_master_df is None or not isinstance(customer_master_df, pd.DataFrame) or customer_master_df.empty:
        return out
    cols = [str(c).strip() for c in customer_master_df.columns]
    name_col = next(
        (orig for orig, cs in zip(customer_master_df.columns, cols)
         if cs in ("加盟店名", "注文者会社名", "会社名", "得意先名", "取引先名")),
        customer_master_df.columns[0],
    )
    # 会社名カナ列を自動検出（担当者・責任者・姓・名・お届け先カナは除外）
    kana_cols = []
    for orig, cs in zip(customer_master_df.columns, cols):
        if any(k in cs for k in ("カナ", "フリガナ", "ふりがな", "かな", "ヨミ", "よみ", "読み")):
            if not any(ng in cs for ng in ("責任者", "担当", "姓", "名(", "名（", "お名前", "お届け", "送付", "宛先")):
                kana_cols.append(orig)
    if not kana_cols:
        return out

    def _add_alias(k_hira, comp_name):
        if not k_hira or len(k_hira) < 2 or not comp_name:
            return
        bucket = out.setdefault(k_hira, [])
        if comp_name not in bucket:
            bucket.append(comp_name)

    for _, row in customer_master_df.iterrows():
        comp = str(row.get(name_col, "") or "").strip()
        if not comp or comp.lower() in ("nan", "none"):
            continue
        for kc in kana_cols:
            kv = row.get(kc)
            if kv is None or (isinstance(kv, float) and pd.isna(kv)):
                continue
            k_raw = str(kv).strip()
            if not k_raw or k_raw.lower() in ("nan", "none"):
                continue
            k_hira = _to_hiragana_norm(k_raw)
            _add_alias(k_hira, comp)
            k_core = _strip_kana_corp_suffix(k_hira)
            if k_core and k_core != k_hira:
                _add_alias(k_core, comp)
    return out


def normalize_voice_sales_query(query):
    """
    iPhone標準キーボード音声入力（🎤）特有の話し言葉・句読点・自社品番カタカナ読み・
    漢数字数量・品番内スペース/区切り文字誤認・英字O/数字0混同・ひらがなゆれを安全に補正する純粋関数。
    ※通常のPCテキスト入力や商品名・得意先名・ヘルプ質問は破壊しない。
    """
    s = unicodedata.normalize("NFKC", str(query or "")).strip()
    if not s:
        return ""

    # 1) 音声入力で入りやすい文頭フィラー・末尾句点を軽く整理
    s = re.sub(r'^(?:えーと|えっと|あのー|あの|すみません|ちょっと)[、,\s]*', '', s)
    s = re.sub(r'[。．]+$', '', s).strip()
    s = re.sub(r'(?:を)?(?:確認したい(?:です)?|調べたい(?:です)?|見てほしい(?:です)?|教えてください|お願いします)$', '', s).strip()

    # 1.5) ひらがなゆれの業務語を安全に漢字化（例：「かくほざいこ」→「確保在庫」）
    for h_term, k_term in _VOICE_HIRAGANA_TERM_MAP:
        s = s.replace(h_term, k_term)

    # 2) 自社品番プレフィックスのカタカナ・ひらがな読みは「直後に数字・区切り・ハイフン・ダッシュ・の・オー+数字が続く場合のみ」変換（一般語への誤爆防止）
    for k_read, code_up in _VOICE_SKU_PREFIX_MAP:
        s = re.sub(
            rf'{re.escape(k_read)}(?=[\s,、，・.\u3000]*(?:(?:ハイフン|はいふん|ダッシュ|だっしゅ|ー|-|の)[\s,、，・.\u3000]*)?(?:[0-9]|オー[0-9]|O[0-9]))',
            code_up,
            s,
            flags=re.IGNORECASE,
        )

    # 3) 品番読みの「ハイフン」「ダッシュ」「の」および音声入力区切り誤認（, 、 ， ・ . 空白 の）をハイフンへ正規化
    #    例：「ABO,08」「ABO、08」「ABO・08」「ABO.08」「ABOの08」「ABO 08」→「ABO-08」
    def _repl_alpha_sep_num(m):
        pfx = m.group(1).upper()
        sep_part = m.group(2)
        num_part = m.group(3)
        if pfx in _NON_SKU_ALPHA_WORDS:
            return m.group(0)
        if re.fullmatch(r'20\d{2}', num_part):
            return m.group(0)
        lead_zero = "0" if re.search(r'(?:オー|O)$', sep_part, re.IGNORECASE) else ""
        return f"{pfx}-{lead_zero}{num_part}"

    s = re.sub(
        r'(?<![A-Za-z0-9])([A-Za-z]{2,5})([\s\u3000,、，・.ー\-]+(?:(?:ハイフン|はいふん|ダッシュ|だっしゅ|の)[\s\u3000,、，・.ー\-]*)?(?:オー|O)?|(?:ハイフン|はいふん|ダッシュ|だっしゅ|の)[\s\u3000,、，・.ー\-]*(?:オー|O)?)([0-9]{1,5})(?![0-9])(?!\s*(?:個|ヶ|ケ|コ|点|本|枚|組|セット|台|箱|ケース|円|社|件|年|月|日|%))',
        _repl_alpha_sep_num,
        s,
        flags=re.IGNORECASE,
    )

    # 3.5) 品番内の英字「オー/O」と数字「0」の混同を安全補正（例：「ABO-O8」→「ABO-08」「ABO-283O」→「ABO-2830」）
    s = re.sub(
        r'(?<![A-Za-z0-9])([A-Za-z]{2,5})-(?:オー|O)([0-9]{1,4})',
        lambda m: m.group(0) if m.group(1).upper() in _NON_SKU_ALPHA_WORDS else f"{m.group(1).upper()}-0{m.group(2)}",
        s,
        flags=re.IGNORECASE,
    )
    s = re.sub(
        r'(?<![A-Za-z0-9])([A-Za-z]{2,5})-([0-9]{2,4})O(?![A-Za-z0-9])',
        lambda m: m.group(0) if m.group(1).upper() in _NON_SKU_ALPHA_WORDS else f"{m.group(1).upper()}-{m.group(2)}0",
        s,
    )

    # 4) 品番直後に続くカラー英字のカタカナ読みを変換（例：「ABO-08 ピーケー」→「ABO-08PK」）
    for k_suf, suf_up in _VOICE_SKU_SUFFIX_MAP:
        s = re.sub(
            rf'(?<![A-Za-z0-9])([A-Za-z]{{2,5}}[-_]?[0-9]{{1,5}})[\s\u3000,、，・.]*{re.escape(k_suf)}',
            rf'\1{suf_up}',
            s,
            flags=re.IGNORECASE,
        )

    # 5) 音声入力で品番数字とカラー英字の間がスペース・読点分断されたケースを結合（例：「ABO-08 PK」→「ABO-08PK」「ABO-2830 A」→「ABO-2830A」）
    s = re.sub(
        r'(?<![A-Za-z0-9])([A-Za-z]{2,5}-[0-9]{1,5})[\s\u3000,、，・.]+([A-Za-z]{1,4})(?![A-Za-z0-9])',
        lambda m: m.group(0) if m.group(2).upper() in _NON_SKU_ALPHA_WORDS else f"{m.group(1).upper()}{m.group(2).upper()}",
        s,
        flags=re.IGNORECASE,
    )

    # 6) 数量の漢数字を半角数字へ変換（例：「三百個」→「300個」「二百五十個」→「250個」）
    _qty_units = r'(?:個|ヶ|ケ|コ|点|本|枚|組|セット|台|箱|ケース|社|件|品番|品目)'
    def _repl_kanji_qty(m):
        val = _kanji_num_to_int(m.group(1))
        return f"{val}{m.group(2)}" if (val is not None and val > 0) else m.group(0)

    s = re.sub(rf'([〇零一二三四五六七八九十百千万]{{1,7}})({_qty_units})', _repl_kanji_qty, s)

    return re.sub(r'\s{2,}', ' ', s).strip()


def _norm_search_text(val):
    """app.py の売上分析検索と完全同一の正規化ルール（全角半角・大小文字・法人格・空白統一）"""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    s = unicodedata.normalize("NFKC", str(val)).lower()
    s = s.replace("株式会社", "㈱").replace("(株)", "㈱").replace("有限会社", "㈲").replace("(有)", "㈲")
    s = re.sub(r'[\s\u3000\xa0]+', '', s)
    return s


def _norm_text_for_match(text):
    if text is None:
        return ""
    s = unicodedata.normalize("NFKC", str(text)).strip().lower()
    s = re.sub(r'[\s\u3000\xa0・･\-‐ー（）()「」『』【】]+', '', s)
    return s


def _strip_corp_suffix(norm_s):
    s = norm_s
    for w in ("株式会社", "有限会社", "合同会社", "合資会社", "合名会社", "一般社団法人", "公益社団法人", "㈱", "㈲", "株", "有", "御中", "様"):
        s = s.replace(w, "")
    return s


def _shift_ym_years(ym_str, delta_years):
    if not ym_str or len(ym_str) < 7:
        return ym_str
    return f"{int(ym_str[:4]) + delta_years:04d}年{int(ym_str[5:7]):02d}月"


def _shift_ym_months(ym_str, delta_months):
    if not ym_str or len(ym_str) < 7:
        return ym_str
    total = int(ym_str[:4]) * 12 + (int(ym_str[5:7]) - 1) + int(delta_months)
    yy, mm = divmod(total, 12)
    return f"{yy:04d}年{mm + 1:02d}月"


def _has_explicit_period(query):
    """クエリに明示的な期間指定が含まれているか判定（深掘り時の期間引き継ぎ用）"""
    q = unicodedata.normalize("NFKC", str(query or ""))
    if re.search(r'(?:20\d{2}\s*[年/\-]|(?<!\d)(?:1[0-2]|0?[1-9])\s*月)', q):
        return True
    return any(k in q for k in (
        "今月", "当月", "最新月", "先月", "前月", "昨年度", "前期", "昨年", "去年",
        "今年度", "当期", "今期", "期首から", "直近", "過去", "1年間", "ここ1年", "この1年",
        "ここ半年", "この半年", "半年", "ここ3ヶ月", "ここ3か月", "全期間", "全データ", "通算", "これまで",
    ))


def _extract_top_n(query):
    """「上位10」「TOP10」「トップ5」「10社まで」等から表示件数上限を抽出する純粋関数"""
    q = unicodedata.normalize("NFKC", str(query or ""))
    pats = [
        r'(?:上位|TOP|top|Top|トップ|ベスト)\s*(\d{1,3})\s*(?:社|品番|品目|件|商品|個)?',
        r'(\d{1,3})\s*(?:位まで|件まで|社まで|品番まで|品目まで|商品まで)',
    ]
    for pt in pats:
        m = re.search(pt, q)
        if m:
            v = int(m.group(1))
            if 1 <= v <= 100:
                return v
    return None


def _extract_rank_reference(query):
    """「1位の会社」「2位の得意先」「1位の品番」等の順位参照を (target_kind, 0-based index) で抽出"""
    q = unicodedata.normalize("NFKC", str(query or ""))
    m_c = re.search(r'(\d{1,2})\s*位の?\s*(?:会社|得意先|取引先|客先|社)', q)
    if m_c:
        idx = int(m_c.group(1)) - 1
        if 0 <= idx < 20:
            return ("customer", idx)
    m_p = re.search(r'(\d{1,2})\s*位の?\s*(?:商品|品番|機種|アイテム)', q)
    if m_p:
        idx = int(m_p.group(1)) - 1
        if 0 <= idx < 20:
            return ("product", idx)
    return (None, None)


def _parse_period_from_query(query, valid_ym, latest_ym, fiscal_year, default_mode="fy"):
    """日本語クエリから (s_ym, e_ym, ly_s_ym, ly_e_ym, period_label) を抽出する純粋関数"""
    q = unicodedata.normalize("NFKC", str(query or ""))
    v_ym = sorted([str(x).strip() for x in (valid_ym or []) if str(x).strip()])
    lat = latest_ym or (v_ym[-1] if v_ym else _now_jst_safe().strftime("%Y年%m月"))
    lat_y, lat_m = int(lat[:4]), int(lat[5:7])
    fy = int(fiscal_year) if fiscal_year else (lat_y if lat_m >= 7 else lat_y - 1)

    def _make_ret(s_ym, e_ym, label):
        return s_ym, e_ym, _shift_ym_years(s_ym, -1), _shift_ym_years(e_ym, -1), label

    m_rng = re.search(
        r'(?:(20\d{2})\s*[年/\-])?\s*(1[0-2]|0?[1-9])\s*月?\s*[〜~\-から]+\s*(?:(20\d{2})\s*[年/\-])?\s*(1[0-2]|0?[1-9])\s*月',
        q,
    )
    if m_rng:
        y1 = int(m_rng.group(1)) if m_rng.group(1) else lat_y
        m1 = int(m_rng.group(2))
        y2 = int(m_rng.group(3)) if m_rng.group(3) else y1
        m2 = int(m_rng.group(4))
        if not m_rng.group(1) and m1 > lat_m and m2 <= lat_m:
            y1 = lat_y - 1
            y2 = lat_y
        s_ym = f"{y1:04d}年{m1:02d}月"
        e_ym = f"{y2:04d}年{m2:02d}月"
        if s_ym > e_ym:
            s_ym, e_ym = e_ym, s_ym
        return _make_ret(s_ym, e_ym, f"{s_ym}〜{e_ym}")

    m_ym = re.search(r'(20\d{2})\s*[年/\-]\s*(1[0-2]|0?[1-9])\s*月?', q)
    if m_ym:
        ym = f"{int(m_ym.group(1)):04d}年{int(m_ym.group(2)):02d}月"
        return _make_ret(ym, ym, f"{ym}（単月）")

    m_fy = re.search(r'(20\d{2})\s*年度', q)
    if m_fy:
        yy = int(m_fy.group(1))
        return _make_ret(f"{yy:04d}年07月", f"{yy + 1:04d}年06月", f"{yy}年度（{yy}年07月〜{yy + 1}年06月）")
    m_yr = re.search(r'(20\d{2})\s*年(?!\s*\d)', q)
    if m_yr:
        yy = int(m_yr.group(1))
        return _make_ret(f"{yy:04d}年01月", f"{yy:04d}年12月", f"{yy}年（1〜12月）")

    m_only = re.search(r'(?<!\d)(1[0-2]|0?[1-9])\s*月(?:度|分)?', q)
    if m_only:
        mm = int(m_only.group(1))
        yy = lat_y if mm <= lat_m else (lat_y - 1)
        ym = f"{yy:04d}年{mm:02d}月"
        return _make_ret(ym, ym, f"{ym}（単月）")

    if any(k in q for k in ("今月", "当月", "最新月")):
        return _make_ret(lat, lat, f"{lat}（当月）")
    if any(k in q for k in ("先月", "前月")):
        if lat in v_ym and v_ym.index(lat) > 0:
            prev = v_ym[v_ym.index(lat) - 1]
        else:
            py, pm = (lat_y - 1, 12) if lat_m == 1 else (lat_y, lat_m - 1)
            prev = f"{py:04d}年{pm:02d}月"
        return _make_ret(prev, prev, f"{prev}（前月）")
    if any(k in q for k in ("昨年度", "前期", "昨年年度")):
        return _make_ret(f"{fy - 1:04d}年07月", f"{fy:04d}年06月", f"前期（{fy - 1}年07月〜{fy}年06月）")
    if any(k in q for k in ("昨年", "去年")):
        return _make_ret(f"{lat_y - 1:04d}年01月", f"{lat_y - 1:04d}年12月", f"昨年（{lat_y - 1}年1〜12月）")
    if any(k in q for k in ("今年度", "当期", "今期", "期首から")):
        return _make_ret(f"{fy:04d}年07月", lat, f"当期累計（{fy}年07月〜{lat}）")
    if any(k in q for k in ("直近1年", "過去1年", "1年間", "ここ1年", "この1年", "直近12ヶ月", "直近12か月")):
        s_ym = _shift_ym_months(lat, -11)
        return _make_ret(s_ym, lat, f"直近12ヶ月（{s_ym}〜{lat}）")
    if any(k in q for k in ("直近6ヶ月", "直近6か月", "過去6ヶ月", "ここ半年", "この半年", "半年")):
        s_ym = _shift_ym_months(lat, -5)
        return _make_ret(s_ym, lat, f"直近6ヶ月（{s_ym}〜{lat}）")
    if any(k in q for k in ("直近3ヶ月", "直近3か月", "過去3ヶ月", "ここ3ヶ月", "ここ3か月")):
        s_ym = _shift_ym_months(lat, -2)
        return _make_ret(s_ym, lat, f"直近3ヶ月（{s_ym}〜{lat}）")
    if any(k in q for k in ("全期間", "全データ", "通算", "これまで")):
        s_ym = v_ym[0] if v_ym else lat
        return _make_ret(s_ym, lat, f"全期間（{s_ym}〜{lat}）")

    if default_mode == "month":
        return _make_ret(lat, lat, f"{lat}（当月）")
    if default_mode == "1y":
        s_ym = _shift_ym_months(lat, -11)
        return _make_ret(s_ym, lat, f"直近12ヶ月（{s_ym}〜{lat}）")
    return _make_ret(f"{fy:04d}年07月", lat, f"当期累計（{fy}年07月〜{lat}）")


def _sku_matches_prefix_strict(sku_up, prefix_up):
    """
    SKU前方一致の厳密境界判定：
    例：prefix_up="ADS-001" は ADS-001 / ADS-001BK / ADS-001WH / ADS-001-BK のみ一致。
    直後に数字が続く別品番（ADS-0010 / ABO-28100 等）は絶対に混ぜない！
    """
    if not sku_up or not prefix_up or not sku_up.startswith(prefix_up):
        return False
    p_len = len(prefix_up)
    if len(sku_up) == p_len:
        return True
    nxt = sku_up[p_len]
    if prefix_up[-1].isdigit():
        return (not nxt.isdigit()) and (nxt.isalpha() or nxt in ("-", "_"))
    return True


def _extract_skus_from_query(query, all_skus):
    """クエリ文から英数字の商品コード候補（完全一致／厳密境界シリーズ前方一致）を抽出する純粋関数"""
    q_up = unicodedata.normalize("NFKC", str(query or "")).upper()
    sku_set = {str(s).strip().upper(): str(s).strip() for s in (all_skus or []) if str(s).strip()}
    raw_tokens = re.findall(r'(?<![A-Z0-9])[A-Z]{2,5}[-_]?[0-9]{1,5}[A-Z0-9]{0,5}(?![A-Z0-9])', q_up)
    matched_exact = []
    matched_prefix = []
    seen = set()
    for tok in raw_tokens:
        if re.match(r'^20\d{2}$', tok):
            continue
        if tok in sku_set and sku_set[tok] not in seen:
            matched_exact.append(sku_set[tok])
            seen.add(sku_set[tok])
        else:
            m_sp = re.match(r'^([A-Z]{2,5})([0-9].*)$', tok)
            alt_tok = f"{m_sp.group(1)}-{m_sp.group(2)}" if m_sp else tok
            if alt_tok in sku_set and sku_set[alt_tok] not in seen:
                matched_exact.append(sku_set[alt_tok])
                seen.add(sku_set[alt_tok])
            else:
                pref_hits = [
                    orig for up_k, orig in sku_set.items()
                    if _sku_matches_prefix_strict(up_k, tok) or _sku_matches_prefix_strict(up_k, alt_tok)
                ]
                if pref_hits:
                    label = alt_tok if (alt_tok != tok and any(_sku_matches_prefix_strict(k, alt_tok) for k in sku_set)) else tok
                    matched_prefix.append((label, sorted(pref_hits)))
    return matched_exact, matched_prefix


def _is_bounded_customer_match(q_nfkc, token):
    """
    短い会社名（4文字以下）が商品名カタカナ・英数字の途中（例：「ダンボールストッカー」内の「ダン」「カー」等）
    に誤一致して商品名を破壊するのを防ぐ境界チェック。
    """
    if not token:
        return False
    if len(token) >= 5:
        return True
    q_low = unicodedata.normalize("NFKC", str(q_nfkc or "")).lower()
    t_low = unicodedata.normalize("NFKC", str(token)).lower()
    if not t_low:
        return False

    def _char_class(ch):
        if not ch:
            return ""
        if ("\u30A0" <= ch <= "\u30FF") or ch == "ー":
            return "KATA"
        if ("a" <= ch <= "z") or ("0" <= ch <= "9"):
            return "ALNUM"
        return "OTHER"

    first_cls = _char_class(t_low[0])
    last_cls = _char_class(t_low[-1])
    start = 0
    while True:
        idx = q_low.find(t_low, start)
        if idx < 0:
            return False
        prev_ch = q_low[idx - 1] if idx > 0 else ""
        next_ch = q_low[idx + len(t_low)] if (idx + len(t_low)) < len(q_low) else ""
        left_ok = (first_cls == "OTHER") or (_char_class(prev_ch) != first_cls)
        right_ok = (last_cls == "OTHER") or (_char_class(next_ch) != last_cls)
        if left_ok and right_ok:
            return True
        start = idx + 1


def _clean_query_for_fuzzy(raw_query):
    """
    あいまい検索用にストップワード・記号・トークン前後端の助詞だけを安全に除去する。
    ※「はさみ」「まごの手」「ドアのぶ」等の語中ひらがなは絶対に削らない！
    """
    s = unicodedata.normalize("NFKC", str(raw_query or ""))
    for sp in _QUERY_STOP_PHRASES:
        s = s.replace(sp, " ")
    s = re.sub(r'(?:ありますか|ありませんか|あるかな|あるか|ある|ですか|ますか)(?=$|[\s\u3000?!！？、。])', ' ', s)
    chunks = re.split(r'[\s\u3000,、。・/／「」『』（）()【】?!！？]+', s)
    out = []
    for ch in chunks:
        tok = re.sub(r'[のをとがにはでもへや]+$', '', ch.strip())
        # 先頭助詞は直後が漢字・カタカナ・英数字のときのみ剥ぐ（「はさみ」「のれん」等のひらがな語頭は絶対保護！）
        tok = re.sub(r'^[のをとがにはでもへや]+(?=[一-龠々ァ-ヶーA-Za-z0-9])', '', tok)
        if len(tok) >= 2:
            out.append(tok)
    return " ".join(out).strip()


def _extract_customers_with_matched_tokens(query, all_customers, product_name_norms=None, cust_kana_alias_map=None):
    """
    クエリ文から取引先名候補を抽出する純粋関数（カタカナ・ひらがな統一＋order_rカナ列＋読み別名辞書対応）。
    戻り値: (matched_customers_list, matched_alias_tokens_list)
    """
    q_nfkc_orig = unicodedata.normalize("NFKC", str(query or ""))
    q_norm = _norm_text_for_match(query)
    q_hira = _to_hiragana_norm(query)
    if not q_norm:
        return [], []
    base_stop_words = {
        "商品", "全体", "全社", "今年度", "昨年度", "今月", "先月", "当月", "前月", "現状", "価格", "登録",
        "値上げ", "売上", "販売", "金額", "在庫", "確保", "担当", "自分", "会社", "得意先", "取引先",
        "前年", "直近", "売れ数", "数量", "商品別", "会社別", "得意先別", "月別", "防災", "緊急", "新商品", "提案",
        "ダンボール", "段ボール", "ストッカー", "アラーム", "ライト", "トイレ", "ブザー", "チェッカー",
    }
    base_stop_hira = {_to_hiragana_norm(w) for w in base_stop_words}
    scored = []
    seen_orig = set()
    matched_alias_tokens = []

    def _record_alias_token(hira_key):
        if not hira_key:
            return
        if hira_key not in matched_alias_tokens:
            matched_alias_tokens.append(hira_key)
        # クエリ中のカタカナ表記も同時に剥がせるようカタカナ版も記録
        kata_key = "".join(chr(ord(ch) + 0x60) if 0x3041 <= ord(ch) <= 0x3096 else ch for ch in hira_key)
        if kata_key and kata_key not in matched_alias_tokens:
            matched_alias_tokens.append(kata_key)

    def _is_bounded_hira(hira_token):
        if not hira_token:
            return False
        if len(hira_token) >= 5:
            return True
        if _is_bounded_customer_match(q_nfkc_orig, hira_token):
            return True
        kata_t = "".join(chr(ord(ch) + 0x60) if 0x3041 <= ord(ch) <= 0x3096 else ch for ch in hira_token)
        return _is_bounded_customer_match(q_nfkc_orig, kata_t)

    for orig in (all_customers or []):
        o_str = str(orig or "").strip()
        if not o_str or o_str in seen_orig:
            continue
        seen_orig.add(o_str)
        c_norm = _norm_text_for_match(o_str)
        c_core = _strip_corp_suffix(c_norm)
        # 括弧付き支店・カテゴリ名（「アマゾンベンダー（アクセサリー）」「和気産業株式会社(東京店)」）のベース名も照合
        o_no_paren = re.sub(r'[（(][^）)]*[）)]', '', unicodedata.normalize("NFKC", o_str))
        c_base = _strip_corp_suffix(_norm_text_for_match(o_no_paren))
        if not c_core or len(c_core) < 2:
            continue
        if c_norm and c_norm in q_norm and (len(c_norm) >= 4 or _is_bounded_customer_match(q_nfkc_orig, c_norm)):
            scored.append((1000 + len(c_norm), o_str))
        elif c_core not in base_stop_words and c_core in q_norm and _is_bounded_customer_match(q_nfkc_orig, c_core):
            scored.append((600 + len(c_core), o_str))
        elif c_base and len(c_base) >= 3 and c_base not in base_stop_words and c_base in q_norm and _is_bounded_customer_match(q_nfkc_orig, c_base):
            scored.append((550 + len(c_base), o_str))
        else:
            # カタカナ⇔ひらがな統一照合（例：「あまぞんべんだー」⇔「アマゾンベンダー」）
            c_hira = _to_hiragana_norm(c_core)
            if len(c_hira) >= 3 and c_hira not in base_stop_hira and c_hira in q_hira and _is_bounded_hira(c_hira):
                scored.append((520 + len(c_hira), o_str))
                _record_alias_token(c_hira)

    # order_r（マスター）.xlsx のカナ列辞書からの解決
    if isinstance(cust_kana_alias_map, dict) and cust_kana_alias_map:
        for k_hira, target_names in cust_kana_alias_map.items():
            kh = _to_hiragana_norm(k_hira)
            if len(kh) < 2 or kh in base_stop_hira or kh not in q_hira:
                continue
            if not _is_bounded_hira(kh):
                continue
            for t_nm in (target_names or []):
                t_s = str(t_nm or "").strip()
                if not t_s:
                    continue
                if t_s in seen_orig:
                    scored.append((580 + len(kh), t_s))
                    _record_alias_token(kh)
                else:
                    t_core = _strip_corp_suffix(_norm_text_for_match(t_s))
                    if len(t_core) >= 2:
                        for orig in seen_orig:
                            if t_core in _strip_corp_suffix(_norm_text_for_match(orig)):
                                scored.append((540 + len(kh), orig))
                                _record_alias_token(kh)

    # 主要得意先の読み別名辞書（例：「マルキン」→「丸金」→「丸金株式会社」）からの解決
    for alias_hira, kanji_hints in _DEFAULT_CUSTOMER_KANA_ALIASES.items():
        if len(alias_hira) < 2 or alias_hira in base_stop_hira or alias_hira not in q_hira:
            continue
        if not _is_bounded_hira(alias_hira):
            continue
        for khint in kanji_hints:
            hc = _strip_corp_suffix(_norm_text_for_match(khint))
            if len(hc) < 2:
                continue
            for orig in seen_orig:
                c_core = _strip_corp_suffix(_norm_text_for_match(orig))
                if hc in c_core:
                    scored.append((560 + len(alias_hira) - abs(len(c_core) - len(hc)) * 0.05, orig))
                    _record_alias_token(alias_hira)

    if not scored:
        q_nfkc = unicodedata.normalize("NFKC", str(query or ""))
        strong_hints = re.findall(
            r'([ァ-ヶー一-龠A-Za-z0-9]{2,14}?)(?:株式会社|会社|商事|電機|工業|産業|社|様|御中|の(?:現状|価格|登録|値上げ))',
            q_nfkc,
        )
        # 「アマゾンベンダー で 提案したらいい」「〇〇で新商品」等の助詞「で/に/へ/向け」ヒントも取得
        ctx_hints = re.findall(
            r'([ァ-ヶー一-龠A-Za-z0-9]{2,14}?)\s*(?:で|に|へ|向け)\s*(?:提案|未導入|未提案|新商品|売れ|おすすめ|価格|値上げ)',
            q_nfkc,
        )
        ambig_hints = re.findall(
            r'([ァ-ヶー一-龠A-Za-z0-9]{2,14}?)の(?:売上|推移|前年|売れ数|販売)',
            q_nfkc,
        )
        p_norms = product_name_norms or []
        hint_pairs = [(h, True) for h in strong_hints] + [(h, False) for h in ctx_hints] + [(h, False) for h in ambig_hints]
        for hint, is_strong in hint_pairs:
            h_core = _strip_corp_suffix(_norm_text_for_match(hint))
            if len(h_core) < 2 or h_core in base_stop_words:
                continue
            if (not is_strong) and p_norms:
                h_search = _norm_search_text(hint)
                if h_search and (
                    any(h_search in pn for pn in p_norms)
                    or any(m in h_search for m in ("防災", "緊急", "トイレ", "ライト", "ランタン", "ろうそく", "線香"))
                ):
                    continue
            for orig in seen_orig:
                c_core = _strip_corp_suffix(_norm_text_for_match(orig))
                if h_core in c_core:
                    scored.append((200 + len(h_core) - abs(len(c_core) - len(h_core)) * 0.1, orig))

    scored.sort(key=lambda x: (-x[0], x[1]))
    out = []
    seen_out = set()
    for _, name in scored:
        if name not in seen_out:
            out.append(name)
            seen_out.add(name)
        if len(out) >= 10:
            break
    return out, matched_alias_tokens


def _extract_customers_from_query(query, all_customers, product_name_norms=None, cust_kana_alias_map=None):
    """クエリ文から取引先名候補を長さ優先・完全一致・括弧除去・カナ統一照合で抽出する純粋関数"""
    custs, _ = _extract_customers_with_matched_tokens(
        query,
        all_customers,
        product_name_norms=product_name_norms,
        cust_kana_alias_map=cust_kana_alias_map,
    )
    return custs


_QUERY_STOP_PHRASES = sorted([
    "自社拠点", "スマイルキッズ除外", "自社除外", "スマイルキッズを除", "スマイルキッズ",
    "パワーポイント", "パワポ", "スライド資料", "会議資料", "営業会議資料", "提案資料", "営業資料", "スライド", "レポート", "pptx", "PPTX",
    "直近12ヶ月", "直近12か月", "直近6ヶ月", "直近6か月", "直近3ヶ月", "直近3か月", "直近1年", "過去1年", "過去6ヶ月", "過去3ヶ月", "1年間", "ここ1年", "この1年", "ここ半年", "この半年", "ここ3ヶ月", "ここ3か月", "半年", "直近", "過去",
    "今年度", "昨年度", "昨年年度", "当期累計", "前期累計", "全期間", "全データ", "期首から", "これまで",
    "今月", "当月", "先月", "前月", "最新月", "昨年", "去年", "当期", "今期", "前期", "通算",
    "現状の価格登録", "価格登録データ", "現状登録価格", "登録価格", "価格登録", "価格改定", "価格表",
    "単価バラつき", "単価ばらつき", "単価格差", "価格統制", "安売り", "安く売って", "卸単価が安",
    "一緒に売れる", "ついで買い", "セット売れ", "セット提案", "併売", "クロスセル", "合わせ買い",
    "季節先取り", "ヒット予告", "来月売れる", "再来月売れる", "来月の売れ筋", "季節予告", "先行案内",
    "商談準備", "商談ブリーフ", "1分ブリーフ", "明日の商談", "商談前", "攻略カルテ",
    "値上げ試算", "値上げ案内", "値上げ", "ランク価格", "ロット単価", "最低下代", "下代", "単価", "価格",
    "全体販売金額", "販売金額", "売上金額", "売上合計", "売上推移", "売上実績", "売上分析", "売上",
    "売れ数", "売れ筋", "販売数量", "出荷数", "数量", "個数",
    "粗利率が低い", "粗利率低い", "粗利率が高い", "粗利率高い", "利益率が低い", "利益率が高い",
    "低粗利", "高粗利", "薄利", "粗利率順", "利益率順", "粗利額順", "利益額順", "粗利順", "粗利額", "粗利率", "粗利", "利益率", "利益額", "利益", "原価",
    "前年同期比", "前年実績", "前年比", "前年差", "前年", "達成率", "目標", "着地見込", "未出荷",
    "商品別", "品番別", "機種別", "会社別", "得意先別", "取引先別", "客先別", "担当者別", "担当別", "月別", "クロス",
    "ランキング", "サマリー", "一覧", "内訳", "詳細", "推移", "比較", "分析", "状況", "確認したい", "調べたい", "チェックしたい", "確認して", "チェックして", "調べて", "確認", "全社", "全体", "全て", "すべて", "全部",
    "上がったところ", "下がったところ", "伸びたところ", "落ちたところ", "増えたところ", "減ったところ",
    "落ちている", "落ちてる", "落ちた", "下がっている", "下がってる", "下がった", "伸びている", "伸びてる", "伸びた", "上がっている", "上がってる", "上がった", "増えた", "減った", "急落", "急伸", "爆売れ", "ところ",
    "ダウン", "アップ", "減少", "増加", "上位", "トップ", "ベスト", "TOP",
    "今日の作戦", "営業作戦", "ブリーフィング", "朝会", "御用聞き", "リピート切れ", "注文が止まってる", "止まってる", "買い忘れ", "定期発注",
    "その中で", "この中で", "そのうち", "このうち", "さらに", "続けて", "これの", "それを", "さっきの", "今の", "同じ条件", "追加で",
    "絞り込んで", "絞り込み", "絞って", "除外して", "詳しく", "深掘りして", "深掘り", "掘り下げて", "掘り下げ", "並べ替えて", "並べ替え", "並び替えて", "並び替え",
    "未導入", "横展開", "提案候補", "見比べて", "見比べ", "比べて", "比較して", "比較", "並べて", "カルテ", "提案したらいい", "提案していない", "提案してない", "未提案", "まだ提案",
    "提案してるけど", "提案しているけど", "提案済みなのに", "提案済なのに", "提案したのに", "提案済み", "提案してる", "提案している",
    "導入していない", "導入してない", "買っていない", "買ってない", "未採用", "何を提案", "提案すべき", "提案ネタ", "提案商品", "提案する", "提案",
    "新商品", "新製品", "新作", "新規商品", "売れていない", "売れてない", "動いていない", "動いてない", "売れない", "苦戦", "おすすめ", "オススメ",
    "在庫アラート", "確保割れ", "要発注", "フリー在庫", "入荷予定", "未検品在庫", "在庫状況", "在庫確認", "在庫数", "確保数", "在庫確保数", "発注点", "未検品", "在庫", "確保", "発注", "欠品", "入荷", "即納", "納期", "いつ入る", "何個ある", "いくつある", "いける", "行ける", "足りる", "出せる",
    "スマレジ注文数", "スマレジ注文", "当日注文", "未出荷数", "未出荷", "発送待ち", "注文数", "受注数",
    "Excel", "excel", "EXCEL", "エクセル", "データ", "資料", "ファイル", "メール", "下書き", "試算付き", "試算",
    "出して下さい", "出してください", "教えてください", "作って下さい", "作ってください", "まとめてください", "見せてください",
    "出して", "教えて", "作って", "まとめて", "見せて", "知りたい", "見たい", "ほしい", "欲しい", "お願い", "ください", "下さい", "したい", "できる",
    "商品", "品番", "機種", "会社", "得意先", "取引先", "客先", "担当", "自分", "私", "マイ担当", "営業",
    "売れ順", "売上順", "数量順", "金額順", "多い順", "高い順", "低い順", "順", "のみ", "だけ", "関連", "シリーズ", "カテゴリ",
    "以下", "未満", "以上", "超え", "より少ない", "より多い", "より低い", "より高い", "下回る", "上回る", "以内",
], key=len, reverse=True)

# 営業現場でよく使われる言い換え・修飾語グループ（例：「防災トイレ」「ダンボールストッカー」「ドアノブレバー」）
_SYNONYM_GROUPS = [
    ("防災", "緊急", "災害", "非常", "非常用", "災害用", "簡易", "携帯", "避難"),
    ("ダンボール", "段ボール", "だんぼーる"),
    ("ドアノブレバー", "ドアレバー", "ドアノブ"),
    ("ろうそく", "ローソク", "ロウソク", "キャンドル"),
    ("線香", "せんこう", "お線香"),
    ("ライト", "ランタン", "懐中電灯", "ランプ"),
    ("電池", "乾電池", "バッテリー"),
    ("ウォーター", "給水", "水のう"),
    ("はさみ", "ハサミ", "鋏"),
    ("しっぷ", "シップ", "湿布"),
    ("まごの手", "孫の手", "まごのて"),
    ("ほこり", "ホコリ", "埃"),
    ("すべり止め", "滑り止め", "スベリ止め"),
    ("マグネット", "磁石", "まぐねっと"),
]


def _get_synonym_group(word):
    wn = _norm_search_text(word)
    for grp in _SYNONYM_GROUPS:
        if any(_norm_search_text(g) == wn for g in grp):
            return grp
    return None


def _split_compound_jp(word):
    """複合語を文字種境界や既知修飾語接頭辞で (mod, core) に分解する（例: '防災トイレ' -> ('防災', 'トイレ')）"""
    w = str(word or "").strip()
    if len(w) < 4:
        return []
    splits = []
    # 1) 既知の修飾語接頭辞（カタカナ複合語「ダンボールストッカー」「ドアノブレバー」等も確実に分解）
    prefixes = (
        "非常用", "災害用", "防災用", "携帯用", "家庭用", "業務用", "防臭", "抗菌", "消臭",
        "ダンボール", "段ボール", "だんぼーる", "ドアノブ", "ドア", "コンセント", "マグネット",
        "スマホ", "タブレット", "キッチン", "トイレ", "テレビ", "エアコン", "冷蔵庫", "洗濯機",
        "防災", "緊急", "災害", "非常", "簡易", "携帯", "避難", "電気", "充電", "乾電池", "ソーラー", "ミニ", "LED", "led",
    )
    for pf in prefixes:
        if w.lower().startswith(pf.lower()) and len(w) - len(pf) >= 2:
            splits.append((w[:len(pf)], w[len(pf):]))
    # 2) 文字種境界（漢字↔カタカナ↔ひらがな↔英数字）
    seg = re.findall(r'[一-龠々]+|[ァ-ヶー]+|[ぁ-ん]+|[A-Za-z0-9]+', w)
    if len(seg) >= 2:
        for i in range(1, len(seg)):
            left = "".join(seg[:i])
            right = "".join(seg[i:])
            if len(left) >= 2 and len(right) >= 2 and (left, right) not in splits:
                splits.append((left, right))
    return splits


def _extract_product_keywords_from_query(query, product_name_norms, exact_skus=None, prefix_skus=None, matched_customers=None, staff="", extra_strip_tokens=None):
    """
    自然文クエリから日本語・英字の商品名キーワードを抽出する純粋関数。
    - 完全一致語だけでなく、「防災トイレ」→「(緊急/災害/防災/非常/簡易/携帯) AND トイレ」の複合語・言い換えを自動解決。
    - どの商品名にも一致しなかった未知語は unresolved として返し、無関係な全社データへの誤フォールバックを完全に防ぐ。
    戻り値: (confirmed_clauses, resolution_notes, unresolved_terms, alt_keyword_suggestions)
      confirmed_clauses の要素は str（単一必須語）または tuple[str, ...]（OR同義語グループ）。全要素をAND検索する。
    """
    if not query or not product_name_norms:
        return [], [], [], []
    work = unicodedata.normalize("NFKC", str(query))

    # ★ 最重要：SKU（ハイフン有無両対応）を裸数字除去より必ず先に消去（「ADS-001」→「ADS- 」破壊バグを根絶！）
    for sk in (exact_skus or []):
        pat_sk = "[-_]?".join(re.escape(p) for p in re.split(r'[-_]', unicodedata.normalize("NFKC", str(sk))))
        work = re.sub(pat_sk, " ", work, flags=re.IGNORECASE)
    for pref, _ in (prefix_skus or []):
        pat_pf = "[-_]?".join(re.escape(p) for p in re.split(r'[-_]', unicodedata.normalize("NFKC", str(pref))))
        work = re.sub(pat_pf, " ", work, flags=re.IGNORECASE)
    for ext_t in (extra_strip_tokens or []):
        if ext_t:
            work = re.sub(re.escape(unicodedata.normalize("NFKC", str(ext_t))), " ", work, flags=re.IGNORECASE)

    work = re.sub(r'20\d{2}\s*[年/\-]\s*\d{1,2}\s*月?', ' ', work)
    work = re.sub(r'20\d{2}\s*年度?', ' ', work)
    work = re.sub(r'(?<!\d)\d{1,2}\s*月(?:度|分)?', ' ', work)
    # TOP10 / 上位10 / 数値条件（100個以下・50万円以上・30%以下等）を先に除去（ただし「10回分」「6L」「7枚入」「1連」「単3」等の仕様表記は残す！）
    work = re.sub(r'(?:上位|TOP|top|Top|トップ|ベスト)\s*\d{1,3}\s*(?:社|品番|品目|件|商品|個)?', ' ', work)
    work = re.sub(r'\d+(?:,\d{3})*(?:\.\d+)?\s*(?:万円|千円|円|個|点|本|枚|社|%|％)\s*(?:以下|未満|以上|超え|超|以内|より少ない|より多い|より低い|より高い|下回る|上回る|しか(?:売れていない|売れてない|動いていない|動いてない|売れない|出ていない|出てない)?)', ' ', work)
    work = re.sub(r'\d+(?:,\d{3})*\s*(?:個|ヶ|ケ|コ|点|本|枚|組|セット|台|箱|ケース)', ' ', work)
    work = re.sub(r'\d+(?:\.\d+)?\s*(?:%|倍|件まで|社まで|品番まで|品目まで|位まで|件|社|品目|円|位|ヶ月|か月|カ月|年間)', ' ', work)
    work = re.sub(r'(?<![0-9A-Za-z\-_一-龠ァ-ヶぁ-ん])\d{1,4}(?![0-9A-Za-z回枚連LｌWｗ])', ' ', work)

    for c_nm in (matched_customers or []):
        if c_nm:
            work = work.replace(unicodedata.normalize("NFKC", str(c_nm)), " ")
            core_c = _strip_corp_suffix(_norm_text_for_match(c_nm))
            if core_c and len(core_c) >= 2:
                work = re.sub(re.escape(core_c), " ", work, flags=re.IGNORECASE)
    if staff:
        work = work.replace(staff, " ")

    for sp in _QUERY_STOP_PHRASES:
        work = work.replace(sp, " ")
    # 「ドアノブレバーある？」「電池チェッカーありますか？」等の文末語を安全に除去
    work = re.sub(r'(?:ありますか|ありませんか|あるかな|あるか|ある|ですか|ますか)(?=$|[\s\u3000?!！？、。])', ' ', work)

    raw_chunks = re.split(r'[\s\u3000,、。・/／「」『』（）()【】?!！？]+', work)
    confirmed = []
    seen = set()
    resolution_notes = []
    unresolved = []
    alt_suggestions = []

    def _has_hit(clause):
        if isinstance(clause, tuple):
            norms = [_norm_search_text(x) for x in clause if _norm_search_text(x)]
            return any(any(n in pn for n in norms) for pn in product_name_norms)
        cn = _norm_search_text(clause)
        return bool(cn) and any(cn in pn for pn in product_name_norms)

    def _has_and_hit(clauses):
        for pn in product_name_norms:
            ok = True
            for cl in clauses:
                if isinstance(cl, tuple):
                    if not any(_norm_search_text(x) in pn for x in cl):
                        ok = False
                        break
                else:
                    if _norm_search_text(cl) not in pn:
                        ok = False
                        break
            if ok:
                return True
        return False

    def _add_clause(cl):
        key = tuple(_norm_search_text(x) for x in cl) if isinstance(cl, tuple) else _norm_search_text(cl)
        if key and key not in seen:
            confirmed.append(cl)
            seen.add(key)

    def _try_confirm_single(cand_str):
        c_clean = str(cand_str or "").strip()
        c_norm = _norm_search_text(c_clean)
        # 裸の数字やハイフン終わり品番残骸（「ads-」「abo-」等）は絶対に商品キーワードとして採用しない
        if not c_norm or len(c_norm) < 2 or re.fullmatch(r'[\d\.\-_]+', c_norm) or re.fullmatch(r'[a-z0-9\-_]+[-_]', c_norm):
            return False
        if _has_hit(c_clean):
            _add_clause(c_clean)
            return True
        syn = _get_synonym_group(c_clean)
        if syn:
            hit_syns = tuple(s for s in syn if _has_hit(s))
            if hit_syns:
                _add_clause(hit_syns)
                resolution_notes.append(f"「{c_clean}」→ 表記ゆれ（{' / '.join(hit_syns[:4])}）で自動抽出")
                return True
        return False

    def _try_confirm_compound(cand_str):
        """
        複合語（「防災トイレ」等）の分解＋同義語展開。
        重要：「防災」のような広義カテゴリ修飾語を含む場合は、1品番だけ文字一致する狭いAND（「防災」×「トイレ」）で止めず、
        必ず同義語グループ展開（防災/緊急/災害/非常/簡易/携帯 × トイレ）を優先して全関連品番を漏れなく拾う！
        """
        splits = _split_compound_jp(cand_str)
        # 1) 修飾語・コアのいずれかが同義語グループに属する場合は、同義語展開ANDを最優先！
        for left, right in splits:
            l_syn = _get_synonym_group(left)
            r_syn = _get_synonym_group(right)
            if l_syn or r_syn:
                l_cl = tuple(x for x in l_syn if _has_hit(x)) if l_syn else (left if _has_hit(left) else None)
                r_cl = tuple(x for x in r_syn if _has_hit(x)) if r_syn else (right if _has_hit(right) else None)
                if l_cl and r_cl and _has_and_hit([l_cl, r_cl]):
                    _add_clause(l_cl)
                    _add_clause(r_cl)
                    l_disp = "/".join(l_cl[:4]) if isinstance(l_cl, tuple) else l_cl
                    r_disp = "/".join(r_cl[:4]) if isinstance(r_cl, tuple) else r_cl
                    resolution_notes.append(
                        f"「{cand_str}」はカタログ表記ゆれも含めて「{l_disp}」×「{r_disp}」で漏れなく自動抽出しました"
                    )
                    if isinstance(r_cl, str):
                        if _has_hit(f"緊急{r_cl}"):
                            alt_suggestions.append(f"緊急{r_cl}")
                        alt_suggestions.append(r_cl)
                    return True
        # 2) 同義語グループ以外の複合語は、そのまま left AND right
        for left, right in splits:
            if _has_and_hit([left, right]):
                _add_clause(left)
                _add_clause(right)
                resolution_notes.append(f"「{cand_str}」→「{left}」×「{right}」のAND検索で自動抽出")
                return True
        # 3) 右側（名詞コア）だけヒットする場合の最終フォールバック
        for left, right in splits:
            r_syn = _get_synonym_group(right)
            r_cl = tuple(x for x in r_syn if _has_hit(x)) if r_syn else (right if _has_hit(right) else None)
            if r_cl and _has_hit(r_cl):
                _add_clause(r_cl)
                r_disp = "/".join(r_cl[:4]) if isinstance(r_cl, tuple) else r_cl
                resolution_notes.append(f"「{cand_str}」の完全一致がなかったため、関連キーワード「{r_disp}」で自動抽出しました")
                return True
        return False

    particles = set("のをとがにはでもへや")
    ignore_grammar = {"して", "した", "する", "している", "していない", "してる", "してない", "なる", "ある", "ない", "こと", "もの", "ため", "よう", "それ", "これ", "どれ", "など", "から", "まで", "より", "って", "です", "ます", "かな", "かも", "だけ", "ほど", "ぐらい", "くらい", "みたい", "つけて", "付けて", "付け"}

    for ch in raw_chunks:
        if not ch:
            continue
        sub_blocks = re.split(r'(?:について|に関して|における|ごとに|から|まで|より|など|って)+', ch)
        for blk in sub_blocks:
            blk = blk.strip()
            if len(blk) < 2:
                continue
            n_b = len(blk)
            l_max = 0
            while l_max < n_b and blk[l_max] in particles:
                l_max += 1
            r_max = 0
            while r_max < n_b and blk[n_b - 1 - r_max] in particles:
                r_max += 1
            cand_slices = []
            for li in range(l_max + 1):
                for ri in range(r_max + 1):
                    end_i = n_b - ri
                    if end_i - li >= 2:
                        cand_slices.append(blk[li:end_i])
            cand_slices.sort(key=len, reverse=True)

            matched_whole = False
            for cs in cand_slices:
                if _try_confirm_single(cs):
                    matched_whole = True
                    break
            if not matched_whole:
                # 複合語・言い換え解決は、まず前後助詞を完全に剥がした本体（「防災トイレ」等）から優先チェック
                trimmed_core = blk[l_max: n_b - r_max] if (n_b - r_max) > l_max else blk
                comp_cands = [trimmed_core] + [cs for cs in cand_slices if cs != trimmed_core]
                for cs in comp_cands:
                    if _try_confirm_compound(cs):
                        matched_whole = True
                        break
            if not matched_whole:
                trimmed = blk[l_max: n_b - r_max] if (n_b - r_max) > l_max else blk
                pieces = [p.strip() for p in re.split(r'[のをとがにはでもへや]+', trimmed) if len(p.strip()) >= 2]
                any_piece_hit = False
                for pc in pieces:
                    if _try_confirm_single(pc) or _try_confirm_compound(pc):
                        any_piece_hit = True
                    elif pc not in ignore_grammar and not re.fullmatch(r'[ぁ-ん]{1,3}', pc):
                        if pc not in unresolved:
                            unresolved.append(pc)
                if not pieces and len(trimmed) >= 2 and trimmed not in ignore_grammar and not re.fullmatch(r'[ぁ-ん]{1,3}', trimmed):
                    if trimmed not in unresolved:
                        unresolved.append(trimmed)
                elif any_piece_hit:
                    pass

    return confirmed, resolution_notes, unresolved, list(dict.fromkeys(alt_suggestions))


def _format_clause_label(clause):
    if isinstance(clause, tuple):
        return "/".join(clause[:3]) + ("等" if len(clause) > 3 else "")
    return str(clause)


def _extract_staff_from_query(query, all_staffs, active_bookmark_staff=""):
    q = unicodedata.normalize("NFKC", str(query or ""))
    if any(k in q for k in ("自分", "私", "マイ担当")) and active_bookmark_staff:
        return active_bookmark_staff
    for st_nm in sorted([str(s).strip() for s in (all_staffs or []) if str(s).strip()], key=len, reverse=True):
        if st_nm in q:
            return st_nm
    return ""


def _extract_raise_pct(query):
    q = unicodedata.normalize("NFKC", str(query or ""))
    # 「粗利率30%以下」「前年比80%以下」を値上げ率と誤認しないよう、値上げ文脈のときのみ % を採用
    if any(k in q for k in ("値上げ", "改定", "引上げ", "引き上げ", "試算", "アップ")):
        m_pct = re.search(r'(\d+(?:\.\d+)?)\s*%', q)
        if m_pct:
            v = float(m_pct.group(1))
            if 0 < v <= 200:
                return v
    m_mul = re.search(r'(1\.\d+)\s*倍', q)
    if m_mul:
        v = round((float(m_mul.group(1)) - 1.0) * 100.0, 1)
        if v > 0:
            return v
    return None


def _extract_metric_filters(query):
    """
    自然文クエリから数値条件フィルタを抽出する純粋関数。
    例：「今期で売れ数が100個以下の商品」 -> [{"metric": "qty", "op": "<=", "value": 100, "label": "数量 100個以下"}]
        「売上が50万円以上の会社」 -> [{"metric": "sales", "op": ">=", "value": 500000, "label": "販売金額 50万円以上"}]
        「粗利率が30%以下の商品」 -> [{"metric": "margin", "op": "<=", "value": 30.0, "label": "粗利率 30%以下"}]
        「前年比80%以下の得意先」 -> [{"metric": "yoy", "op": "<=", "value": 80.0, "label": "前年比 80%以下"}]
    """
    q = unicodedata.normalize("NFKC", str(query or ""))
    filters = []
    op_map = {
        "以下": "<=", "以内": "<=", "しか": "<=",
        "未満": "<", "より少ない": "<", "より低い": "<", "より小さい": "<", "下回る": "<",
        "以上": ">=",
        "超え": ">", "超": ">", "より多い": ">", "より高い": ">", "より大きい": ">", "上回る": ">",
    }
    op_pat = r'(以下|以内|未満|より少ない|より低い|より小さい|下回る|以上|超え|超|より多い|より高い|より大きい|上回る|しか(?:売れていない|売れてない|動いていない|動いてない|売れない|出ていない|出てない)?)'
    pat = re.compile(r'([0-9][0-9,]*(?:\.\d+)?)\s*(万円|千円|円|個|点|本|社|%)\s*' + op_pat)

    for m in pat.finditer(q):
        raw_num = float(m.group(1).replace(",", ""))
        unit = m.group(2)
        op_ja_raw = m.group(3)
        op_ja = "以下" if op_ja_raw.startswith("しか") else op_ja_raw
        op = "<=" if op_ja_raw.startswith("しか") else op_map.get(op_ja_raw, "<=")
        ctx_before = q[max(0, m.start() - 16): m.start()]

        if unit in ("個", "点", "本"):
            metric = "qty"
            val = int(round(raw_num))
            lbl = f"数量 {val:,}{unit}{op_ja}"
        elif unit in ("万円", "千円", "円"):
            mul = 10000 if unit == "万円" else (1000 if unit == "千円" else 1)
            val = int(round(raw_num * mul))
            if any(k in ctx_before for k in ("単価", "下代", "価格")):
                metric = "unit_price"
                lbl = f"平均単価 ¥{val:,}{op_ja}"
            else:
                metric = "sales"
                lbl = f"販売金額 {m.group(1)}{unit}{op_ja}"
        elif unit == "%":
            if any(k in ctx_before for k in ("値上げ", "改定", "引上げ")):
                continue
            val = float(raw_num)
            if any(k in ctx_before for k in ("前年比", "前年")):
                metric = "yoy"
                lbl = f"前年比 {val:g}%{op_ja}"
            else:
                metric = "margin"
                lbl = f"粗利率 {val:g}%{op_ja}"
        elif unit == "社":
            # 「上位10社」等は除外し、「導入社数3社以下」「5社以上に売れている」等を拾う
            if re.search(r'(?:上位|TOP|トップ|ベスト)\s*$', ctx_before, re.IGNORECASE):
                continue
            metric = "cust_cnt"
            val = int(round(raw_num))
            lbl = f"導入社数 {val:,}社{op_ja}"
        else:
            continue

        filters.append({"metric": metric, "op": op, "value": val, "label": lbl})
    return filters


def _detect_filter_entity_type(query, axes):
    """数値条件検索の対象軸（product / customer）を判定"""
    q = unicodedata.normalize("NFKC", str(query or ""))
    if axes and axes[0] in ("product", "customer"):
        return axes[0]
    p_pos = [q.find(k) for k in ("商品", "品番", "機種", "アイテム") if q.find(k) >= 0]
    c_pos = [q.find(k) for k in ("得意先", "取引先", "会社", "客先") if q.find(k) >= 0]
    if p_pos and (not c_pos or max(p_pos) >= max(c_pos)):
        return "product"
    if c_pos:
        return "customer"
    return "product"


def _detect_sort_by_and_axes(query):
    """並び順（数量/金額/粗利額/高粗利率/低粗利率/減少/増加）と明示有無、優先表示軸を判定"""
    q = unicodedata.normalize("NFKC", str(query or ""))
    sort_explicit = True
    if any(k in q for k in ("粗利率が低", "粗利率低", "利益率が低", "低粗利", "薄利", "粗利が低")):
        sort_by = "margin_asc"
    elif any(k in q for k in ("粗利率が高", "粗利率高", "利益率が高", "高粗利", "粗利率順", "利益率順")):
        sort_by = "margin_desc"
    elif any(k in q for k in ("粗利額", "利益額", "粗利順", "儲かっ")):
        sort_by = "profit"
    elif any(k in q for k in ("落ち", "ダウン", "減少", "下がっ", "悪化")):
        sort_by = "diff_asc"
    elif any(k in q for k in ("伸び", "アップ", "増加", "好調", "上が", "急伸", "爆売れ")):
        sort_by = "diff_desc"
    elif any(k in q for k in ("売れ数", "数量", "個数", "出荷数", "販売数")):
        sort_by = "qty"
    elif any(k in q for k in ("販売金額", "売上金額", "金額順", "高い順", "売上順")):
        sort_by = "sales"
    else:
        sort_by = "sales"
        sort_explicit = False

    axes_pos = []
    for key, kws in [
        ("product", ("商品別", "品番別", "機種別")),
        ("customer", ("会社別", "得意先別", "取引先別", "客先別")),
        ("crosssell", ("未導入", "横展開", "提案候補")),
        ("month", ("月別", "推移")),
        ("cross", ("クロス", "内訳")),
    ]:
        idxs = [q.find(k) for k in kws if q.find(k) >= 0]
        if idxs:
            axes_pos.append((min(idxs), key))
    axes_pos.sort(key=lambda x: x[0])
    axes = [k for _, k in axes_pos]
    return sort_by, axes, sort_explicit


def _is_spec_refinement_clause(clause):
    """「10回分」「30回分」「6L」「1連」「単3」等の仕様絞り込み語かどうか判定"""
    if isinstance(clause, tuple):
        return False
    s = unicodedata.normalize("NFKC", str(clause or ""))
    return bool(re.search(r'\d+\s*(?:回分|枚入|連|L|l|W|w|個入|本入)|^単[1-4]$', s))


_JAN_QUERY_FULL_RE = re.compile(r'(?<!\d)(\d{13}|\d{12}|\d{8}|4[59]\d{4,5}[\s\-]\d{6,7})(?!\d)')
_JAN_QUERY_TAIL_RE = re.compile(r'(?<!\d)(\d{6,11})(?!\d)')


def _extract_skus_from_jan_in_query(query, jan_master_dict):
    """自然文クエリ内のJANコード（13桁/12桁/8桁/ハイフン付き/末尾6〜11桁）からSKU一覧を解決する純粋関数"""
    if not query or not isinstance(jan_master_dict, dict) or not jan_master_dict:
        return [], [], []
    q = unicodedata.normalize("NFKC", str(query))
    # 日付・電話番号・郵便番号はJANと誤認しないよう先にマスク
    q_masked = re.sub(r'20\d{2}[/\-年]\d{1,2}[/\-月]?\d{0,2}日?', ' ', q)
    q_masked = re.sub(r'0\d{1,4}-\d{1,4}-\d{3,4}|〒\s*\d{3}-?\d{4}', ' ', q_masked)
    q_masked = re.sub(r'\d[\d,]*\s*(?:万円|千円|円|個|ヶ|ケ|コ|点|本|枚|組|セット|台|箱|ケース|%|％)', ' ', q_masked)

    jan_to_skus = {}
    for sk, jv in jan_master_dict.items():
        sk_s = str(sk or "").strip()
        j_dig = re.sub(r'\D+', '', re.sub(r'\.0+$', '', str(jv or "").strip()))
        if sk_s and len(j_dig) in (8, 12, 13):
            jan_to_skus.setdefault(j_dig, [])
            if sk_s not in jan_to_skus[j_dig]:
                jan_to_skus[j_dig].append(sk_s)
    if not jan_to_skus:
        return [], [], []

    found_skus = []
    matched_toks = []
    notes = []

    # 1) フル桁JAN完全一致（13/12/8桁・ハイフン付き）
    for m in _JAN_QUERY_FULL_RE.finditer(q_masked):
        raw_tok = m.group(1)
        dig = re.sub(r'\D+', '', raw_tok)
        hits = jan_to_skus.get(dig) or []
        if hits:
            matched_toks.append(raw_tok)
            for h in hits:
                if h not in found_skus:
                    found_skus.append(h)
            notes.append(f"JAN `{dig}` → 品番 `{', '.join(hits[:3])}` を自動特定しました")

    # 2) フル桁一致が無い場合のみ、JAN末尾6〜11桁の部分一致（西暦や金額・数量は除外済み）
    if not found_skus:
        for m in _JAN_QUERY_TAIL_RE.finditer(q_masked):
            raw_tok = m.group(1)
            if len(raw_tok) < 6:
                continue
            hits = []
            for j_k, sk_vs in jan_to_skus.items():
                if j_k.endswith(raw_tok):
                    for sk_v in sk_vs:
                        if sk_v not in hits:
                            hits.append(sk_v)
            if 1 <= len(hits) <= 8:
                matched_toks.append(raw_tok)
                for h in hits:
                    if h not in found_skus:
                        found_skus.append(h)
                notes.append(f"JAN末尾 `{raw_tok}` → 品番 `{', '.join(hits[:4])}` を自動特定しました")

    return found_skus, matched_toks, notes


def parse_sales_query(
    query,
    *,
    all_customers,
    all_skus,
    all_staffs,
    valid_ym,
    latest_ym,
    fiscal_year,
    product_name_norms=None,
    active_bookmark_staff="",
    override_customer="",
    override_sku="",
    prev_context=None,
    jan_master_dict=None,
    cust_kana_alias_map=None,
):
    """営業スタッフの日本語指示を構造化コマンドへ変換する純粋関数（マルチターン深掘り引き継ぎ＆JAN直接検索対応）"""
    q_orig = unicodedata.normalize("NFKC", str(query or "")).strip()

    # 操作方法・使い方・検索ガイド系の質問は最優先で図解ヘルプへルーティング（通常データ検索へ誤爆させない）
    if (not override_customer) and (not override_sku):
        _help_topic = detect_help_guide_topic(q_orig)
        if _help_topic:
            s_ym_h, e_ym_h, ly_s_ym_h, ly_e_ym_h, p_lbl_h = _parse_period_from_query(
                q_orig, valid_ym, latest_ym, fiscal_year, default_mode="month"
            )
            return {
                "raw_query": q_orig,
                "intent": "help_guide",
                "help_topic": _help_topic,
                "is_followup": False,
                "inherited_note": "",
                "exact_skus": [],
                "prefix_skus": [],
                "product_keywords": [],
                "resolution_notes": [],
                "unresolved_terms": [],
                "alt_keywords": [],
                "customers": [],
                "staff": "",
                "raise_pct": 0.0,
                "proposal_mode": "recommend",
                "has_slow_kw": False,
                "trend_direction": "up",
                "trend_metric": "sales",
                "metric_filters": [],
                "filter_entity": "product",
                "top_n": None,
                "sort_by": "sales",
                "axes": [],
                "exclude_smilekids": False,
                "s_ym": s_ym_h,
                "e_ym": e_ym_h,
                "ly_s_ym": ly_s_ym_h,
                "ly_e_ym": ly_e_ym_h,
                "period_label": p_lbl_h,
                "period_explicit": False,
                "req_qty": 1,
            }

    q = normalize_voice_sales_query(q_orig)
    exact_skus, prefix_skus = _extract_skus_from_query(q, all_skus)
    jan_skus, jan_tokens, jan_notes = _extract_skus_from_jan_in_query(q, jan_master_dict)
    for _jsk in jan_skus:
        if _jsk not in exact_skus:
            exact_skus.append(_jsk)
    if override_sku:
        exact_skus = [override_sku] + [s for s in exact_skus if s != override_sku]
    if override_customer:
        matched_customers, _cust_alias_strip_tokens = [override_customer], []
    else:
        matched_customers, _cust_alias_strip_tokens = _extract_customers_with_matched_tokens(
            q,
            all_customers,
            product_name_norms=product_name_norms,
            cust_kana_alias_map=cust_kana_alias_map,
        )
    staff = _extract_staff_from_query(q, all_staffs, active_bookmark_staff=active_bookmark_staff)
    raise_pct = _extract_raise_pct(q)
    metric_filters = _extract_metric_filters(q)
    top_n = _extract_top_n(q)
    rank_kind, rank_idx = _extract_rank_reference(q)
    sort_by, axes, sort_explicit = _detect_sort_by_and_axes(q)
    filter_entity = _detect_filter_entity_type(q, axes)
    exclude_sk = any(k in q for k in ("スマイルキッズ除外", "自社除外", "スマイルキッズを除"))
    period_explicit = _has_explicit_period(q)

    has_price_kw = any(k in q for k in ("値上げ", "価格", "単価", "下代", "ランク", "ロット", "登録データ", "価格表", "いくら", "何円", "売価", "仕切"))
    has_inv_kw = any(k in q for k in (
        "在庫", "確保", "発注", "要発注", "発注状況", "発注検討", "発注点", "安全在庫",
        "欠品", "入荷", "フリー", "即納", "未検品", "納期", "いつ入る", "いつ入",
        "ある？", "ある?", "いける？", "いける?", "行ける？", "行ける?", "足りる？", "足りる?",
        "出せる？", "出せる?", "何個ある", "いくつある", "いくつ", "残ってる", "残数", "在庫いくつ",
    ))
    _has_sales_agg_early = any(k in q for k in (
        "売上", "販売金額", "販売数", "売れ数", "前年", "推移", "ランキング",
        "会社別", "得意先別", "商品別", "担当者別", "月別", "粗利", "利益",
    ))
    has_rt_order_kw = (
        any(k in q for k in ("スマレジ注文", "未出荷", "当日注文", "発送待ち", "注文数", "受注数"))
        and (not period_explicit)
        and (not _has_sales_agg_early)
    )
    if has_rt_order_kw:
        has_inv_kw = True

    # 外出先5秒即答 在庫チャット向け：希望数量＆うろ覚え部分品番（2830 / 08PK）をキーワード抽出より前に厳密境界で抽出！
    req_qty = 1
    _m_rq = re.search(r'(?:[×xX\*]\s*([0-9,]+)|([0-9,]+)\s*(?:個|ヶ|ケ|コ|点|本|枚|組|セット|台|箱|ケース)(?!\s*(?:以下|以上|未満|超|より|しか)))', q)
    if _m_rq:
        _rq_s = (_m_rq.group(1) or _m_rq.group(2) or "").replace(",", "")
        if _rq_s.isdigit() and 1 <= int(_rq_s) <= 1_000_000:
            req_qty = int(_rq_s)
    _partial_strip_tokens = []
    if has_inv_kw and (not exact_skus) and (not prefix_skus):
        _q_no_rq = re.sub(r'20\d{2}\s*[年/\-]\s*\d{1,2}\s*月?', ' ', q.upper())
        _q_no_rq = re.sub(r'20\d{2}\s*年度?', ' ', _q_no_rq)
        _q_no_rq = re.sub(r'(?:[×xX\*]\s*[0-9,]+|[0-9,]+\s*(?:個|ヶ|ケ|コ|点|本|枚|組|セット|台|箱|ケース))', ' ', _q_no_rq)
        _partial_toks = re.findall(r'(?<![A-Z0-9])(?:[0-9]{2,4}[A-Z]{1,3}|[0-9]{4,5})(?![A-Z0-9])', _q_no_rq)
        for _pt in _partial_toks:
            # 仕様単位（10L / 500ML / 10CM / 100G 等）や西暦は除外
            if re.fullmatch(r'20\d{2}', _pt) or re.fullmatch(r'\d{1,3}(?:ML|CM|MM|KG|L|W|G)', _pt):
                continue
            _nd = re.sub(r'[-_\s]+', '', _pt)
            if _nd[-1].isdigit():
                _pat_p = re.compile(rf'^[A-Z]{{2,5}}[-_]?{re.escape(_nd)}(?:$|[^0-9])')
                _hits_p = [str(s).strip() for s in (all_skus or []) if _pat_p.match(unicodedata.normalize("NFKC", str(s)).strip().upper())]
            else:
                _pat_exact_suf = re.compile(rf'^[A-Z]{{2,5}}[-_]?{re.escape(_nd)}$')
                _hits_p = [str(s).strip() for s in (all_skus or []) if _pat_exact_suf.match(unicodedata.normalize("NFKC", str(s)).strip().upper())]
                if not _hits_p:
                    _pat_flex = re.compile(rf'^[A-Z]{{2,5}}[-_]?{re.escape(_nd)}(?:[-_A-Z]|$)')
                    _hits_p = [str(s).strip() for s in (all_skus or []) if _pat_flex.match(unicodedata.normalize("NFKC", str(s)).strip().upper())]
            if _hits_p:
                _hits_p.sort(key=len)
                _partial_strip_tokens.append(_pt)
                for _hp in _hits_p[:6]:
                    if _hp not in exact_skus:
                        exact_skus.append(_hp)

    product_keywords, resolution_notes, unresolved_terms, alt_keywords = _extract_product_keywords_from_query(
        q,
        product_name_norms or [],
        exact_skus=exact_skus,
        prefix_skus=prefix_skus,
        matched_customers=matched_customers,
        staff=staff,
        extra_strip_tokens=list(_partial_strip_tokens) + list(jan_tokens) + list(_cust_alias_strip_tokens) + ["JAN", "jan", "JANコード", "janコード"],
    )
    if jan_notes:
        resolution_notes = list(jan_notes) + list(resolution_notes or [])
    has_staff_kw = any(k in q for k in ("達成", "目標", "着地", "未出荷"))
    has_risk_kw = any(k in q for k in ("ヤバい", "やばい", "離脱", "未発注", "ご無沙汰", "挽回", "攻める", "どこを攻め", "危ない", "フォロー先"))
    has_unproposed_kw = any(k in q for k in ("提案してない", "提案していない", "未提案", "まだ提案", "未導入", "導入してない", "導入していない", "買ってない", "買っていない", "未採用"))
    has_proposed_slow_kw = any(k in q for k in ("提案してるけど", "提案しているけど", "提案済みなのに", "提案済なのに", "提案したのに", "提案済みで売れ")) or (
        (not has_unproposed_kw) and any(k in q for k in ("提案してる", "提案している", "提案済", "ロット")) and any(k in q for k in ("売れてない", "売れていない", "動いてない", "動いていない", "売れない", "苦戦"))
    )
    has_proposal_kw = has_unproposed_kw or has_proposed_slow_kw or any(k in q for k in ("何を提案", "提案したらいい", "提案すべき", "提案でき", "提案ネタ", "提案候補", "提案商品", "提案する", "おすすめ", "オススメ", "商談ネタ", "売り込む"))
    has_new_prod_kw = any(k in q for k in ("新商品", "新作", "新製品", "新規商品", "最近出た"))
    has_slow_kw = any(k in q for k in ("売れてない", "売れていない", "動いてない", "動いていない", "苦戦", "伸び悩み", "売れない"))
    has_low_mgn_kw = any(k in q for k in ("赤字", "値上げ対象", "値上げすべき", "粗利改善", "低粗利チェック", "低粗利洗い出し", "薄利洗い出し"))
    has_briefing_kw = any(k in q for k in ("今日の作戦", "営業作戦", "ブリーフィング", "朝会", "今日どうする", "何からやれば", "優先アクション", "今日の営業"))
    has_repeat_kw = any(k in q for k in ("リピート切れ", "そろそろ注文", "注文が止まっ", "買い忘れ", "御用聞き", "定期発注", "止まってる得意先", "途絶え"))
    has_qty_word = any(k in q for k in ("売れ数", "数量", "個数", "出荷数", "販売数"))
    has_down_word = any(k in q for k in ("下が", "落ち", "減", "ダウン", "悪化", "急落"))
    has_up_word = any(k in q for k in ("上が", "伸び", "増", "アップ", "好調", "急伸", "爆売れ"))
    has_both_trend_kw = (has_up_word and has_down_word) or any(k in q for k in ("上がったところと下がったところ", "伸びたところと落ちたところ", "上がった社と下がった社"))
    has_trend_mover_kw = (
        has_both_trend_kw
        or (has_qty_word and (has_down_word or has_up_word))
        or any(k in q for k in ("急落", "急伸", "爆売れ", "売上が上が", "売上が下が", "売上が伸び", "売上が落ち", "売上上が", "売上下が"))
    ) and not has_staff_kw
    has_meeting_prep_kw = any(k in q for k in ("商談準備", "商談ブリーフ", "1分ブリーフ", "明日の商談", "商談前", "攻略カルテ"))
    has_price_disp_kw = any(k in q for k in ("単価バラつき", "単価ばらつき", "単価格差", "価格統制", "安売り", "安く売って", "卸単価が安"))
    has_cross_sell_kw = any(k in q for k in ("一緒に売れる", "ついで買い", "セット売れ", "セット提案", "併売", "クロスセル", "合わせ買い"))
    has_seasonal_kw = any(k in q for k in ("季節先取り", "ヒット予告", "来月売れる", "再来月売れる", "来月の売れ筋", "季節予告", "先行案内"))
    has_mail_draft_kw = (
        ("メール" in q or "文面" in q)
        and any(k in q for k in ("作って", "作成", "書いて", "案", "ドラフト", "下書き", "提案", "フォロー", "値上げ", "改定", "お礼", "案内"))
    )
    has_cause_diag_kw = (
        any(k in q for k in ("理由", "原因", "なぜ", "なんで", "どうして", "対策", "挽回策", "どうすれば"))
        and any(k in q for k in ("落ち", "下が", "減", "悪い", "不振", "売れてない", "売れていない", "売れな", "伸び悩", "売上", "挽回", "対策"))
    )
    has_open_consult_kw = any(k in q for k in (
        "なにを売れ", "何を売れ", "何売れ", "どこに営業", "どの会社に営業",
        "粗利を上げ", "利益を上げ", "在庫が余", "在庫余", "余ってる在庫",
        "おすすめ教えて", "何から売", "相談", "アドバイス",
    ))
    trend_direction = "both" if has_both_trend_kw else ("down" if has_down_word else "up")
    trend_metric = "qty" if has_qty_word else "sales"
    proposal_mode = "proposed_but_slow" if has_proposed_slow_kw else ("unproposed" if has_unproposed_kw else "recommend")

    # ==========================================================
    # マルチターン深掘り（前の分析コンテキストの自動引き継ぎ）
    # ==========================================================
    inherited_note = ""
    prev_p = (prev_context or {}).get("parsed") if isinstance(prev_context, dict) else None
    prev_top_custs = (prev_context or {}).get("top_customers") or []
    prev_top_skus = (prev_context or {}).get("top_skus") or []
    explicit_reset = any(k in q for k in ("リセット", "別件", "最初から", "新しく"))

    # 順位参照（「1位の会社」「2位の品番」等）および指示代名詞（「その商品」「さっきの会社」等）を前の結果から即解決
    if prev_p and (not explicit_reset) and rank_kind == "customer" and rank_idx is not None and rank_idx < len(prev_top_custs):
        picked_c = prev_top_custs[rank_idx]
        if picked_c not in matched_customers:
            matched_customers = [picked_c] + matched_customers
    elif prev_p and (not explicit_reset) and rank_kind == "product" and rank_idx is not None and rank_idx < len(prev_top_skus):
        picked_s = prev_top_skus[rank_idx]
        if picked_s not in exact_skus:
            exact_skus = [picked_s] + exact_skus

    _ref_prod_pronoun = any(k in q for k in ("その商品", "この商品", "その品番", "この品番", "さっきの商品", "さっきの品番", "それの", "これの"))
    _ref_cust_pronoun = any(k in q for k in ("その会社", "この会社", "その得意先", "この得意先", "さっきの会社", "さっきの得意先", "そこの"))
    if prev_p and (not explicit_reset) and _ref_prod_pronoun and not (exact_skus or prefix_skus):
        _p_ref = (prev_top_skus[:1] if prev_top_skus else list(prev_p.get("exact_skus") or [])[:3])
        for _ps in _p_ref:
            if _ps not in exact_skus:
                exact_skus.append(_ps)
    if prev_p and (not explicit_reset) and _ref_cust_pronoun and not matched_customers:
        _c_ref = (prev_top_custs[:1] if prev_top_custs else list(prev_p.get("customers") or [])[:1])
        for _pc in _c_ref:
            if _pc not in matched_customers:
                matched_customers.append(_pc)

    has_new_prod = bool(exact_skus or prefix_skus or product_keywords)
    all_new_are_spec = bool(product_keywords) and all(_is_spec_refinement_clause(k) for k in product_keywords) and not (exact_skus or prefix_skus)
    has_followup_cue = any(k in q for k in (
        "その中で", "この中で", "そのうち", "このうち", "さらに", "続けて", "これの", "それを", "さっきの", "今の",
        "同じ条件", "追加で", "絞り", "絞って", "だけ", "のみ", "除外", "詳しく", "深掘り", "掘り下げ", "並べ替え", "並び替え",
        "その商品", "この商品", "その品番", "この品番", "その会社", "この会社", "そこの", "じゃあ", "ちなみに", "ついでに",
    ))
    prev_had_prod = bool(prev_p and (prev_p.get("exact_skus") or prev_p.get("prefix_skus") or prev_p.get("product_keywords")))
    prev_had_cust = bool(prev_p and prev_p.get("customers"))

    is_followup = False
    if prev_p and (not explicit_reset) and prev_p.get("intent") != "not_found":
        if has_followup_cue or (rank_kind is not None) or all_new_are_spec:
            is_followup = True
        elif (not has_new_prod) and (not unresolved_terms) and (
            top_n is not None or bool(metric_filters) or sort_explicit or bool(axes) or exclude_sk
            or has_inv_kw or has_price_kw or has_trend_mover_kw or has_price_disp_kw or has_cross_sell_kw
            or has_mail_draft_kw or has_cause_diag_kw
            or (period_explicit and (prev_had_prod or prev_had_cust))
        ):
            # ただし「今期で売れ数が100個以下の商品」のように新規の期間＋数値条件＋対象エンティティが揃っている場合は独立検索として扱う
            if bool(metric_filters) and period_explicit and not has_followup_cue:
                is_followup = False
            elif has_seasonal_kw or has_briefing_kw or has_repeat_kw:
                is_followup = False
            else:
                is_followup = True

    if is_followup:
        # 1) 商品条件の引き継ぎ・追加絞り込み
        # 重要：ユーザーが具体的な品番（例：「ABO-2830Aだけ深掘り」）を明示した場合は、前のカテゴリ語を残さずその品番のみに絞る！
        if prev_had_prod and not has_price_kw:
            if exact_skus or prefix_skus:
                pass  # 明示品番を優先し、前の広い product_keywords は引き継がない（期間・並び順だけ引き継ぐ）
            elif not has_new_prod:
                exact_skus = list(prev_p.get("exact_skus") or [])
                prefix_skus = list(prev_p.get("prefix_skus") or [])
                product_keywords = list(prev_p.get("product_keywords") or [])
                if not resolution_notes:
                    resolution_notes = list(prev_p.get("resolution_notes") or [])
            elif all_new_are_spec or has_followup_cue:
                # 前の商品条件に「10回分」等の絞り込み条件をAND追加！
                merged_kws = list(prev_p.get("product_keywords") or [])
                for nk in product_keywords:
                    if nk not in merged_kws:
                        merged_kws.append(nk)
                product_keywords = merged_kws
                if not exact_skus:
                    exact_skus = list(prev_p.get("exact_skus") or [])
                if not prefix_skus:
                    prefix_skus = list(prev_p.get("prefix_skus") or [])
        # 2) 在庫深掘り（「これの在庫は？」）やメール作成（「それで提案メール作って」）で商品条件が無ければ前の上位品番を引き継ぐ
        if (has_inv_kw or has_mail_draft_kw) and not (exact_skus or prefix_skus or product_keywords) and prev_top_skus:
            exact_skus = list(prev_top_skus[:5 if has_mail_draft_kw else 10])
        if (has_mail_draft_kw or has_cause_diag_kw) and (not matched_customers) and prev_top_custs:
            matched_customers = [prev_top_custs[0]]
        # 3) 得意先・担当者・スマイルキッズ除外の引き継ぎ
        if (not matched_customers) and prev_had_cust and not has_new_prod:
            matched_customers = list(prev_p.get("customers") or [])
        if (not staff) and prev_p.get("staff") and not matched_customers:
            staff = prev_p.get("staff")
        if (not exclude_sk) and prev_p.get("exclude_smilekids"):
            exclude_sk = True
        # 4) 並び順・軸の引き継ぎ
        if (not sort_explicit) and prev_p.get("sort_by"):
            sort_by = prev_p["sort_by"]
        if (not axes) and prev_p.get("axes"):
            axes = list(prev_p["axes"])
        inherited_note = "前の分析条件を引き継いで深掘りしました"

    has_prop_board_strict_kw = any(k in q for k in (
        "商品提案", "進捗管理", "提案ダッシュボード", "提案ボード", "企画提案",
        "企画書", "企画資料", "起案", "提案進捗",
        "提案一覧", "提案履歴", "提案案件", "新商品提案", "提案用紙",
        "報奨金ポイント", "報奨ポイント",
        "採用・商品化", "サンプル確認", "市場調査中", "上長確認", "営業預かり",
    ))
    has_prop_doc_generic_kw = any(k in q for k in ("提案書", "提案資料"))
    has_sales_agg_kw = any(k in q for k in ("売れ数", "売上", "販売金額", "数量", "ランキング", "推移", "前年"))
    has_prop_board_explicit_kw = has_prop_board_strict_kw or (has_prop_doc_generic_kw and not has_sales_agg_kw)
    has_prop_item_kw = any(k in q for k in ("提案商品", "提案品", "提案アイテム"))
    # 「12月の提案商品」「提案品を出して」など得意先名なし → 商品提案・進捗管理ダッシュボード検索
    # 「アマゾンベンダーに提案商品」など得意先名あり → 従来通り得意先向け未導入提案ネタ（customer_proposal）
    has_prop_board_kw = has_prop_board_explicit_kw or (has_prop_item_kw and not matched_customers and not has_unproposed_kw and not has_proposed_slow_kw)
    has_prod_target = bool(exact_skus or prefix_skus or product_keywords)
    has_compare_kw = any(k in q for k in ("比較", "見比べ", "比べ", "並べ", "vs", "VS"))

    # 意図の決定（メール自動作成・原因診断・商品提案資料・4大必殺機能・複数品番比較・ブリーフィング・リピート切れ・増減同時/急落急伸・新商品・提案/未提案・数値条件を優先）
    if has_mail_draft_kw:
        intent = "mail_draft"
        def_p = "1y"
    elif has_cause_diag_kw and not metric_filters:
        intent = "cause_diagnosis"
        def_p = "fy"
    elif has_prop_board_kw and not has_price_kw and not has_price_disp_kw:
        intent = "proposal_docs"
        def_p = "month"
    elif has_open_consult_kw and not matched_customers and not has_prod_target and not metric_filters and not has_briefing_kw:
        intent = "open_consult"
        def_p = "fy"
    elif has_meeting_prep_kw and matched_customers:
        intent = "meeting_prep"
        def_p = "1y"
    elif has_price_disp_kw:
        intent = "price_dispersion"
        def_p = "1y"
    elif has_cross_sell_kw:
        intent = "cross_sell"
        def_p = "1y"
    elif has_seasonal_kw:
        intent = "seasonal_preview"
        def_p = "month"
    elif len(exact_skus) >= 2 and (has_compare_kw or not has_inv_kw):
        intent = "sku_compare"
        def_p = "fy"
    elif has_briefing_kw:
        intent = "morning_briefing"
        def_p = "month"
    elif has_repeat_kw:
        intent = "repeat_overdue"
        def_p = "month"
    elif has_new_prod_kw:
        intent = "new_product_analysis"
        def_p = "1y"
    elif has_both_trend_kw and not metric_filters and not has_price_kw:
        intent = "trend_both"
        def_p = "1y"
    elif has_trend_mover_kw and not metric_filters and not has_price_kw:
        intent = "trend_mover"
        def_p = "fy"
    elif (has_proposal_kw or has_slow_kw) and matched_customers and not has_prod_target and not metric_filters:
        intent = "customer_proposal"
        def_p = "1y"
    elif has_risk_kw and not has_prod_target and not metric_filters:
        intent = "risk_recovery"
        def_p = "month"
    elif has_low_mgn_kw and not has_prod_target and not metric_filters:
        intent = "low_margin_audit"
        def_p = "fy"
    elif (
        ("確保割れ" not in q)
        and (
            any(k in q for k in (
                "確保一覧", "確保明細", "確保中", "確保データ", "確保状況",
                "誰が確保", "誰の確保", "確保注文", "確保伝票", "確保リスト",
            ))
            or (
                (not has_prod_target)
                and any(k in q for k in (
                    "確保在庫", "在庫確保", "確保分", "確保残", "確保してる",
                    "確保している", "スマレジ確保", "弥生確保",
                ))
            )
            or (
                (not has_prod_target)
                and ("確保" in q)
                and not any(k in q for k in (
                    "在庫", "フリー", "発注", "欠品", "入荷", "未検品", "即納",
                    "売上", "販売", "金額", "単価", "提案", "比較", "アラート"
                ))
            )
        )
    ):
        intent = "kakuho_list"
        def_p = "month"
    elif has_inv_kw and has_prod_target:
        intent = "inventory"
        def_p = "month"
    elif jan_skus and not has_sales_agg_kw and not has_price_kw and not has_compare_kw and not metric_filters and not matched_customers:
        # JANコードのみ貼り付けた場合は、即座に在庫・商品名・標準単価が確認できる在庫カードへ直行
        intent = "inventory"
        def_p = "month"
    elif has_price_kw and matched_customers and not metric_filters:
        intent = "customer_price"
        def_p = "1y"
    elif metric_filters:
        intent = "metric_filter"
        def_p = "fy"
    elif has_prod_target:
        intent = "product_sales"
        def_p = "fy"
    elif has_price_kw:
        intent = "customer_price"
        def_p = "1y"
    elif has_inv_kw:
        intent = "inventory"
        def_p = "month"
    elif matched_customers:
        intent = "customer_sales"
        def_p = "fy"
    elif staff or has_staff_kw or sort_by in ("diff_asc", "diff_desc"):
        intent = "staff_summary"
        def_p = "month"
    elif unresolved_terms:
        intent = "not_found"
        def_p = "month"
    else:
        intent = "company_overview"
        def_p = "fy"

    if is_followup and (not period_explicit) and prev_p and prev_p.get("s_ym") and prev_p.get("e_ym"):
        s_ym, e_ym = prev_p["s_ym"], prev_p["e_ym"]
        ly_s_ym, ly_e_ym = prev_p["ly_s_ym"], prev_p["ly_e_ym"]
        period_label = prev_p["period_label"]
    else:
        s_ym, e_ym, ly_s_ym, ly_e_ym, period_label = _parse_period_from_query(
            q, valid_ym, latest_ym, fiscal_year, default_mode=def_p
        )
    return {
        "raw_query": q,
        "intent": intent,
        "is_followup": is_followup,
        "inherited_note": inherited_note,
        "exact_skus": exact_skus,
        "prefix_skus": prefix_skus,
        "product_keywords": product_keywords,
        "resolution_notes": resolution_notes,
        "unresolved_terms": unresolved_terms,
        "alt_keywords": alt_keywords,
        "customers": matched_customers,
        "staff": staff,
        "raise_pct": raise_pct,
        "proposal_mode": proposal_mode,
        "has_slow_kw": has_slow_kw,
        "trend_direction": trend_direction,
        "trend_metric": trend_metric,
        "metric_filters": metric_filters,
        "filter_entity": filter_entity,
        "top_n": top_n,
        "sort_by": sort_by,
        "axes": axes,
        "exclude_smilekids": exclude_sk,
        "s_ym": s_ym,
        "e_ym": e_ym,
        "ly_s_ym": ly_s_ym,
        "ly_e_ym": ly_e_ym,
        "period_label": period_label,
        "period_explicit": period_explicit,
        "req_qty": req_qty,
    }
