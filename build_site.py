import html
import json
import re
import shutil
import tempfile
from datetime import datetime
from pathlib import Path
import pandas as pd

# ==========================================
# 1. 環境・サイト設定
# ==========================================
SITE_URL = "https://naka555-re.github.io/toujou-pachislo".rstrip("/")
SITE_DIR = Path(r"C:\Users\naka8\Desktop\仕事\toujouslo")
STORES_JSON = SITE_DIR / "data" / "stores.json"
NOTICES_CSV = SITE_DIR / "data" / "x_notices.csv"
NOTICES_JSON = SITE_DIR / "data" / "notices.json"
STORES_HTML_DIR = SITE_DIR / "stores"
INDEX_HTML_PATH = SITE_DIR / "index.html"
BATTLE_HTML_PATH = SITE_DIR / "battle.html"

BASE_DATA_DIR = Path(r"C:\Users\naka8\Desktop\がっつり")

STORE_WORK_DIRS = {
    "exa_first": "Exafirst",
    "concert_hall_f_narimasu": "コンサートホールF成増",
    "parlor_dios_shimoakatsuka": "パーラーディオス下赤塚",
    "yasuda5": "YASUDA5",
    "rakuen_oyama": "楽園大山",
    "maruhan_oyama": "マルハン大山",
    "slot_ocean": "大山オーシャン",
    "maruhan_ikebukuro": "マルハン池袋",
    "maruhan_ikebukuro_slotbase": "マルハンSLOTBASE",
    "yasuda7": "YASUDA7",
    "rakuen_ikebukuro": "楽園池袋",
    "rakuen_ikebukuro_greenside": "楽園池袋グリーンサイド",
}


def discover_excel_map() -> dict[str, Path]:
    found = {}
    for sid, folder_name in STORE_WORK_DIRS.items():
        d = BASE_DATA_DIR / folder_name
        if not d.exists():
            continue
        xlsx_files = sorted([p for p in d.glob("*.xlsx") if not p.name.startswith("~$")])
        if xlsx_files:
            found[sid] = xlsx_files[0]
    return found


EXCEL_MAP = discover_excel_map()

COLUMN_ALIASES = {
    "日付": "date",
    "機種名": "machine_name",
    "機種": "machine_name",
    "台番": "unit_no",
    "台番号": "unit_no",
    "差枚": "diff_coins",
    "差枚数": "diff_coins",
    "G数": "games",
    "総回転数": "games",
    "回転数": "games",
    "BB": "bb",
    "BIG": "bb",
    "RB": "rb",
    "REG": "rb",
    "ボーナス合計": "bonus_total",
    "取材": "media_raw",
    "取材名": "media_raw",
    "おすすめ機種": "recommend_raw",
}

WEEKDAY_JP = ["月", "火", "水", "木", "金", "土", "日"]
JUGGLER_PATTERN = re.compile(
    r"ジャグラー|マイジャグ|アイムジャグ|ファンキージャグ|ゴーゴージャグ|ハッピージャグ|ミスタージャグ"
)
DAY_STAGE_RE = re.compile(r"\s*(?:(\d+)日目|(初日)|(最終日))$")


def load_excel_sheets(xlsx_path: Path) -> tuple[pd.DataFrame, pd.DataFrame | None]:
    with tempfile.TemporaryDirectory() as tmpdir:
        tmp_file = Path(tmpdir) / xlsx_path.name
        shutil.copy2(xlsx_path, tmp_file)
        with pd.ExcelFile(tmp_file, engine="openpyxl") as xls:
            df_main = pd.read_excel(xls, sheet_name=0)
            df_media_sheet = None
            if "取材マスタ" in xls.sheet_names:
                df_media_sheet = pd.read_excel(xls, sheet_name="取材マスタ")
            return df_main, df_media_sheet


def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = df.columns.astype(str).str.strip()
    df = df.rename(columns=COLUMN_ALIASES)
    return df.loc[:, ~df.columns.duplicated()]


def clean_numeric(series: pd.Series) -> pd.Series:
    cleaned = (
        series.astype(str)
        .str.replace(",", "", regex=False)
        .str.replace("+", "", regex=False)
        .str.replace("枚", "", regex=False)
        .str.strip()
    )
    return pd.to_numeric(cleaned, errors="coerce")


def normalize_date(series: pd.Series) -> pd.Series:
    return pd.to_datetime(series, errors="coerce").dt.strftime("%Y-%m-%d")


def split_outside_brackets(text: str) -> list[str]:
    """括弧の外側にある ' / '（前後空白あり）または '／'（全角）のみで分割（12/? や 12/7 の日付スラッシュは保護）"""
    open_brackets = set("（(「『《【")
    close_brackets = set("）)」』》】")

    parts = []
    current = []
    depth = 0
    n = len(text)

    for i, ch in enumerate(text):
        if ch in open_brackets:
            depth += 1
            current.append(ch)
        elif ch in close_brackets:
            depth = max(0, depth - 1)
            current.append(ch)
        elif depth == 0 and ch == "／":
            part = "".join(current).strip()
            if part:
                parts.append(part)
            current = []
        elif depth == 0 and ch == "/":
            prev_is_space = (i > 0 and text[i - 1].isspace())
            next_is_space = (i + 1 < n and text[i + 1].isspace())
            if prev_is_space or next_is_space:
                part = "".join(current).strip()
                if part:
                    parts.append(part)
                current = []
            else:
                current.append(ch)
        else:
            current.append(ch)

    last_part = "".join(current).strip()
    if last_part:
        parts.append(last_part)
    return parts


def parse_event_with_stage(raw_text: str) -> tuple[str, str | None]:
    text = raw_text.strip()
    while True:
        new_text = re.sub(r"[（(][^（）()]*[）)]", "", text).strip()
        if new_text == text:
            break
        text = new_text
    text = re.sub(r"[（(][^）)]*$", "", text).strip()
    text = re.sub(r"\s+", " ", text)

    m = DAY_STAGE_RE.search(text)
    stage = None
    if m:
        if m.group(1):
            num = int(m.group(1))
            stage = "1日目(初日)" if num == 1 else f"{num}日目"
        elif m.group(2):
            stage = "1日目(初日)"
        elif m.group(3):
            stage = "最終日"
        base_name = DAY_STAGE_RE.sub("", text).strip()
    else:
        base_name = text

    return (base_name or raw_text.strip()), stage


def stage_sort_order(stage_label: str) -> int:
    if stage_label.startswith("1日目"):
        return 1
    m = re.match(r"^(\d+)日目$", stage_label)
    if m:
        return int(m.group(1))
    if stage_label == "最終日":
        return 99
    return 50


def split_and_classify_events(
    val,
) -> tuple[list[tuple[str, str | None]], list[tuple[str, str | None]], list[tuple[str, str | None]], list[str]]:
    """
    イベント文字列を4系統に分類して返す:
    - media_entries: 媒体取材
    - manager_entries: 店長ポスト（【店長】プレフィックス付き）
    - tweet_entries: 店舗公式告知・X示唆
    - raw_parts: 元テキストリスト
    """
    if pd.isna(val):
        return [], [], [], []
    text = str(val).strip()
    if not text or text in {"-", "―", "なし", "nan", "None"}:
        return [], [], [], []

    parts = split_outside_brackets(text)
    media_entries = []
    manager_entries = []
    tweet_entries = []

    for p in parts:
        is_mgr = p.startswith("【店長】")
        clean_p = re.sub(r"^【店長】\s*", "", p).strip()
        base, stage = parse_event_with_stage(clean_p)
        if is_mgr:
            manager_entries.append((base, stage))
        elif "取材" in clean_p:
            media_entries.append((base, stage))
        else:
            tweet_entries.append((base, stage))

    return (
        list(dict.fromkeys(media_entries)),
        list(dict.fromkeys(manager_entries)),
        list(dict.fromkeys(tweet_entries)),
        list(dict.fromkeys(parts)),
    )


def split_recommends(val) -> list[str]:
    if pd.isna(val):
        return []
    text = str(val).strip()
    if not text or text in {"-", "―", "なし", "nan", "None"}:
        return []
    parts = split_outside_brackets(text)
    return list(dict.fromkeys(parts))


def get_day_type_label(date_str: str, store: dict) -> tuple[bool, bool, str]:
    dt = datetime.strptime(date_str, "%Y-%m-%d")
    day = dt.day
    month = dt.month
    last_digit = day % 10
    is_weekend = dt.weekday() in {5, 6}

    valid_digits = {d for d in store.get("special_digits", []) if isinstance(d, int) and 0 <= d <= 9}
    rules = set(store.get("special_rules", []))

    labels = []
    if last_digit in valid_digits:
        labels.append(f"{last_digit}のつく日")
    if "zorome_day" in rules and day in {11, 22}:
        labels.append("ゾロ目日(11/22)")
    if "zorome_month_day" in rules and month == day:
        labels.append("月日ゾロ目")
    if "day_1_only" in rules and day == 1:
        labels.append("毎月1日")

    if labels:
        return True, is_weekend, "・".join(labels)
    return False, is_weekend, "通常日(その他)"


def calc_payout_rate(total_diff: float, total_games: float) -> float:
    if total_games <= 0:
        return 100.0
    return round(100.0 + (total_diff / (total_games * 3.0)) * 100.0, 2)


def load_active_notices(stores: list[dict]) -> list[dict]:
    if not NOTICES_CSV.exists():
        return []

    store_map = {s["id"]: s for s in stores}
    today_dt = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)

    df = pd.read_csv(NOTICES_CSV, encoding="utf-8-sig")
    df.columns = df.columns.astype(str).str.strip()
    active_list = []

    for _, r in df.iterrows():
        sid = str(r.get("store_id", "")).strip()
        if sid not in store_map:
            continue

        post_date_str = str(r.get("投稿日", "")).strip()
        post_dt = pd.to_datetime(post_date_str, errors="coerce")
        if pd.isna(post_dt):
            continue

        end_raw = str(r.get("終了日", "")).strip()
        end_dt = pd.to_datetime(end_raw, errors="coerce") if end_raw and end_raw != "nan" else pd.NaT
        if pd.isna(end_dt):
            end_dt = post_dt + pd.Timedelta(days=14)

        if today_dt > end_dt.to_pydatetime():
            continue

        st = store_map[sid]
        raw_url = str(r.get("URL", "")).strip()
        clean_url = raw_url.split("?")[0] if raw_url and raw_url != "nan" else ""

        active_list.append({
            "post_date": post_dt.strftime("%Y-%m-%d"),
            "store_id": sid,
            "store_name": st["name"],
            "station": st["station"],
            "category": str(r.get("種別", "注目投稿")).strip() or "注目投稿",
            "summary": str(r.get("内容要約", "")).strip(),
            "url": clean_url,
        })

    active_list.sort(key=lambda x: x["post_date"], reverse=True)
    return active_list


def aggregate_store_excel(store: dict, xlsx_path: Path) -> tuple[dict, dict] | None:
    if not xlsx_path.exists():
        print(f"[SKIP] Excel未検出: {xlsx_path}")
        return None

    print(f"[INFO] 集計開始: {store['name']} <- {xlsx_path.name}")
    df_raw, df_media_sheet = load_excel_sheets(xlsx_path)
    df_raw = normalize_columns(df_raw)

    required_cols = {"date", "machine_name", "unit_no", "games", "diff_coins"}
    if not required_cols.issubset(df_raw.columns):
        missing = required_cols - set(df_raw.columns)
        print(f"[ERROR] 必要列が不足 ({store['name']}): {missing}")
        return None

    df_raw["date"] = normalize_date(df_raw["date"])
    df_raw["diff_coins"] = clean_numeric(df_raw["diff_coins"])
    df_raw["games"] = clean_numeric(df_raw["games"])
    df_raw["unit_no"] = df_raw["unit_no"].astype(str).str.strip()
    df_raw["machine_name"] = df_raw["machine_name"].astype(str).str.strip()

    for opt_col in ("bb", "rb", "bonus_total"):
        if opt_col in df_raw.columns:
            df_raw[opt_col] = clean_numeric(df_raw[opt_col])
        else:
            df_raw[opt_col] = pd.NA

    df_raw = df_raw.dropna(subset=["date", "diff_coins", "games"])
    df_raw = df_raw.drop_duplicates(subset=["date", "unit_no"], keep="last")

    latest_date = df_raw["date"].max()
    latest_units = int(df_raw[df_raw["date"] == latest_date]["unit_no"].nunique())

    df_active = df_raw[df_raw["games"] > 0].copy()
    if df_active.empty:
        return None

    df_active["ym"] = df_active["date"].str.slice(0, 7)

    if "media_raw" not in df_active.columns:
        df_active["media_raw"] = None
    if "recommend_raw" not in df_active.columns:
        df_active["recommend_raw"] = None

    daily_meta = (
        df_active.groupby("date")
        .agg(
            media_raw=("media_raw", "first"),
            recommend_raw=("recommend_raw", "first"),
        )
        .reset_index()
    )

    parsed_events = daily_meta["media_raw"].apply(split_and_classify_events)
    daily_meta["media_entries"] = [p[0] for p in parsed_events]
    daily_meta["manager_entries"] = [p[1] for p in parsed_events]
    daily_meta["tweet_entries"] = [p[2] for p in parsed_events]
    daily_meta["raw_event_list"] = [p[3] for p in parsed_events]
    daily_meta["recommend_list"] = daily_meta["recommend_raw"].apply(split_recommends)

    if df_media_sheet is not None:
        df_ms = normalize_columns(df_media_sheet)
        if "date" in df_ms.columns:
            df_ms["date"] = normalize_date(df_ms["date"])
            df_ms = df_ms.dropna(subset=["date"])
            for d, grp in df_ms.groupby("date"):
                idx = daily_meta.index[daily_meta["date"] == d]
                if len(idx) == 0:
                    continue
                i = idx[0]
                m_add, mgr_add, t_add, r_add, rec_add = [], [], [], [], []
                for _, ms_row in grp.iterrows():
                    for col in ("media_raw", "Xのひとこと", "景品入荷"):
                        if col in df_ms.columns and pd.notna(ms_row[col]):
                            m, mgr, t, r = split_and_classify_events(ms_row[col])
                            m_add.extend(m)
                            mgr_add.extend(mgr)
                            t_add.extend(t)
                            r_add.extend(r)
                    if "recommend_raw" in df_ms.columns and pd.notna(ms_row["recommend_raw"]):
                        rec_add.extend(split_recommends(ms_row["recommend_raw"]))

                daily_meta.at[i, "media_entries"] = list(dict.fromkeys(daily_meta.at[i, "media_entries"] + m_add))
                daily_meta.at[i, "manager_entries"] = list(dict.fromkeys(daily_meta.at[i, "manager_entries"] + mgr_add))
                daily_meta.at[i, "tweet_entries"] = list(dict.fromkeys(daily_meta.at[i, "tweet_entries"] + t_add))
                daily_meta.at[i, "raw_event_list"] = list(dict.fromkeys(daily_meta.at[i, "raw_event_list"] + r_add))
                daily_meta.at[i, "recommend_list"] = list(dict.fromkeys(daily_meta.at[i, "recommend_list"] + rec_add))

    daily = (
        df_active.groupby("date")
        .agg(
            active_units=("unit_no", "count"),
            total_games=("games", "sum"),
            total_diff=("diff_coins", "sum"),
            win_units=("diff_coins", lambda s: int((s > 0).sum())),
            good_units=("diff_coins", lambda s: int((s >= 1000).sum())),
            over2000_units=("diff_coins", lambda s: int((s >= 2000).sum())),
        )
        .reset_index()
    )
    daily["ym"] = daily["date"].str.slice(0, 7)

    daily = pd.merge(
        daily,
        daily_meta[["date", "media_entries", "manager_entries", "tweet_entries", "raw_event_list", "recommend_list"]],
        on="date",
        how="left",
    )

    day_info = daily["date"].apply(lambda d: get_day_type_label(d, store))
    daily["is_special"] = [x[0] for x in day_info]
    daily["is_weekend"] = [x[1] for x in day_info]
    daily["day_type"] = [x[2] for x in day_info]
    daily["weekday"] = daily["date"].apply(lambda d: WEEKDAY_JP[datetime.strptime(d, "%Y-%m-%d").weekday()])
    daily["has_media"] = daily["media_entries"].apply(lambda x: len(x) > 0)
    daily["has_manager"] = daily["manager_entries"].apply(lambda x: len(x) > 0)
    daily["has_tweet"] = daily["tweet_entries"].apply(lambda x: len(x) > 0)

    # A. 月間差枚バトル用データの集計
    monthly_battle = {}
    df_active["is_juggler"] = df_active["machine_name"].str.contains(JUGGLER_PATTERN, na=False)

    for ym, d_grp in daily.groupby("ym"):
        u_all = int(d_grp["active_units"].sum())
        g_all = float(d_grp["total_games"].sum())
        d_all = float(d_grp["total_diff"].sum())
        w_all = int(d_grp["win_units"].sum())

        all_dept = {
            "store_id": store["id"],
            "store_name": store["name"],
            "station": store["station"],
            "days": int(len(d_grp)),
            "avg_diff": int(round(d_all / u_all)) if u_all > 0 else 0,
            "payout_rate": calc_payout_rate(d_all, g_all),
            "win_rate": round(w_all / u_all * 100, 1) if u_all > 0 else 0.0,
        }

        sp_grp = d_grp[d_grp["is_special"] | d_grp["is_weekend"]]
        if not sp_grp.empty:
            u_sp = int(sp_grp["active_units"].sum())
            g_sp = float(sp_grp["total_games"].sum())
            d_sp = float(sp_grp["total_diff"].sum())
            w_sp = int(sp_grp["win_units"].sum())
            special_dept = {
                "store_id": store["id"],
                "store_name": store["name"],
                "station": store["station"],
                "days": int(len(sp_grp)),
                "avg_diff": int(round(d_sp / u_sp)) if u_sp > 0 else 0,
                "payout_rate": calc_payout_rate(d_sp, g_sp),
                "win_rate": round(w_sp / u_sp * 100, 1) if u_sp > 0 else 0.0,
            }
        else:
            special_dept = None

        jug_sub = df_active[(df_active["ym"] == ym) & (df_active["is_juggler"])]
        if not jug_sub.empty:
            u_j = int(len(jug_sub))
            g_j = float(jug_sub["games"].sum())
            d_j = float(jug_sub["diff_coins"].sum())
            w_j = int((jug_sub["diff_coins"] > 0).sum())
            j_days = int(jug_sub["date"].nunique())

            valid_bb = jug_sub["bb"].dropna()
            valid_rb = jug_sub["rb"].dropna()
            sum_bb = float(valid_bb.sum()) if not valid_bb.empty else 0.0
            sum_rb = float(valid_rb.sum()) if not valid_rb.empty else 0.0

            if sum_bb > 0 or sum_rb > 0:
                sum_bon = sum_bb + sum_rb
            else:
                valid_bt = jug_sub["bonus_total"].dropna()
                sum_bon = float(valid_bt.sum()) if not valid_bt.empty else 0.0

            comb_prob = f"1/{g_j / sum_bon:.1f}" if sum_bon > 0 else "—"
            reg_prob = f"1/{g_j / sum_rb:.1f}" if sum_rb > 0 else "—"

            juggler_dept = {
                "store_id": store["id"],
                "store_name": store["name"],
                "station": store["station"],
                "days": j_days,
                "avg_diff": int(round(d_j / u_j)) if u_j > 0 else 0,
                "payout_rate": calc_payout_rate(d_j, g_j),
                "win_rate": round(w_j / u_j * 100, 1) if u_j > 0 else 0.0,
                "comb_prob": comb_prob,
                "reg_prob": reg_prob,
            }
        else:
            juggler_dept = None

        monthly_battle[str(ym)] = {
            "all": all_dept,
            "special": special_dept,
            "juggler": juggler_dept,
        }

    # B. 店舗個別ページ用データの集計
    def classify_condition(row):
        if row["is_special"] and row["has_media"]:
            return "特日 × 媒体取材"
        if row["is_special"] and not row["has_media"]:
            return "特日のみ（取材なし）"
        if not row["is_special"] and row["has_media"]:
            return "通常日 × 媒体取材"
        if not row["is_special"] and row["has_manager"]:
            return "通常日 × 店長ポスト示唆"
        if not row["is_special"] and row["has_tweet"]:
            return "通常日 × 店舗公式告知"
        return "通常営業（特日・取材・告知なし）"

    daily["condition"] = daily.apply(classify_condition, axis=1)

    condition_order = [
        "特日 × 媒体取材",
        "特日のみ（取材なし）",
        "通常日 × 媒体取材",
        "通常日 × 店長ポスト示唆",
        "通常日 × 店舗公式告知",
        "通常営業（特日・取材・告知なし）",
    ]

    def summarize_group(sub: pd.DataFrame) -> dict:
        sum_u = int(sub["active_units"].sum())
        sum_g = float(sub["total_games"].sum())
        sum_d = float(sub["total_diff"].sum())
        sum_w = int(sub["win_units"].sum())
        sum_good = int(sub["good_units"].sum())
        avg_over2000 = round(float(sub["over2000_units"].mean()), 1)
        return {
            "days": int(len(sub)),
            "avg_games": int(round(sum_g / sum_u)) if sum_u > 0 else 0,
            "avg_diff": int(round(sum_d / sum_u)) if sum_u > 0 else 0,
            "payout_rate": calc_payout_rate(sum_d, sum_g),
            "win_rate": round(sum_w / sum_u * 100, 1) if sum_u > 0 else 0.0,
            "good_rate": round(sum_good / sum_u * 100, 1) if sum_u > 0 else 0.0,
            "avg_over2000": avg_over2000,
        }

    matrix_summary = []
    for cond in condition_order:
        sub = daily[daily["condition"] == cond]
        if sub.empty:
            continue
        item = {"category": cond}
        item.update(summarize_group(sub))
        matrix_summary.append(item)

    day_type_summary = []
    for dt_label, grp in daily.groupby("day_type"):
        item = {"day_type": str(dt_label)}
        item.update(summarize_group(grp))
        day_type_summary.append(item)
    day_type_summary.sort(key=lambda x: (x["payout_rate"], x["days"]), reverse=True)

    df_machine_daily = (
        df_active.groupby(["date", "machine_name"])
        .agg(
            m_total_diff=("diff_coins", "sum"),
            m_units=("unit_no", "count"),
        )
        .reset_index()
    )

    def calc_strong_models(target_dates, n_days: int) -> list[str]:
        m_sub = df_machine_daily[
            (df_machine_daily["date"].isin(target_dates)) & (df_machine_daily["m_units"] >= 3)
        ]
        min_appear = 2 if n_days >= 3 else 1
        m_agg = (
            m_sub.groupby("machine_name")
            .agg(
                appear_days=("date", "count"),
                sum_m_diff=("m_total_diff", "sum"),
                sum_m_units=("m_units", "sum"),
            )
            .reset_index()
        )
        m_agg = m_agg[m_agg["appear_days"] >= min_appear].copy()
        if not m_agg.empty:
            m_agg["weighted_diff"] = m_agg["sum_m_diff"] / m_agg["sum_m_units"]
            m_agg = m_agg[m_agg["weighted_diff"] > 100].sort_values(
                by=["weighted_diff", "appear_days"], ascending=False
            ).head(2)
        return [
            f"{r['machine_name']} (+{int(round(r['weighted_diff'])):,}枚/{int(r['appear_days'])}回)"
            for _, r in m_agg.iterrows()
        ] if not m_agg.empty else ["特筆傾向なし"]

    def build_event_breakdown(col_name: str, kind_label: str) -> tuple[list[dict], list[dict]]:
        rows = []
        for _, r in daily.iterrows():
            for base_name, stage in r[col_name]:
                rows.append({
                    "date": r["date"],
                    "event_name": base_name,
                    "stage": stage,
                    "is_special": r["is_special"],
                    "active_units": r["active_units"],
                    "total_games": r["total_games"],
                    "total_diff": r["total_diff"],
                    "win_units": r["win_units"],
                    "over2000_units": r["over2000_units"],
                })
        if not rows:
            return [], []

        df_ev = pd.DataFrame(rows)

        df_ev_unique = df_ev.drop_duplicates(subset=["date", "event_name"])
        merged_results = []
        for ev_name, grp in df_ev_unique.groupby("event_name"):
            n_days = int(len(grp))
            sp_days = int(grp["is_special"].sum())
            sum_u = int(grp["active_units"].sum())
            sum_g = float(grp["total_games"].sum())
            sum_d = float(grp["total_diff"].sum())
            sum_w = int(grp["win_units"].sum())

            merged_results.append({
                "event_name": str(ev_name),
                "days": n_days,
                "special_days": sp_days,
                "avg_diff": int(round(sum_d / sum_u)) if sum_u > 0 else 0,
                "payout_rate": calc_payout_rate(sum_d, sum_g),
                "win_rate": round(sum_w / sum_u * 100, 1) if sum_u > 0 else 0.0,
                "avg_over2000": round(float(grp["over2000_units"].mean()), 1),
                "strong_models": calc_strong_models(grp["date"].unique(), n_days),
            })
        merged_results.sort(key=lambda x: (x["payout_rate"], x["days"]), reverse=True)

        multi_day_bases = set(df_ev[df_ev["stage"].notna()]["event_name"].unique())
        stage_results = []
        if multi_day_bases:
            df_multi = df_ev[df_ev["event_name"].isin(multi_day_bases)].copy()
            df_multi["stage_label"] = df_multi["stage"].fillna("1日目(無印・初日)")
            df_multi = df_multi.drop_duplicates(subset=["date", "event_name", "stage_label"])

            for (ev_name, st_label), grp in df_multi.groupby(["event_name", "stage_label"]):
                n_days = int(len(grp))
                sp_days = int(grp["is_special"].sum())
                sum_u = int(grp["active_units"].sum())
                sum_g = float(grp["total_games"].sum())
                sum_d = float(grp["total_diff"].sum())
                sum_w = int(grp["win_units"].sum())

                stage_results.append({
                    "kind": kind_label,
                    "event_name": str(ev_name),
                    "stage_label": str(st_label),
                    "stage_order": stage_sort_order(str(st_label)),
                    "days": n_days,
                    "special_days": sp_days,
                    "avg_diff": int(round(sum_d / sum_u)) if sum_u > 0 else 0,
                    "payout_rate": calc_payout_rate(sum_d, sum_g),
                    "win_rate": round(sum_w / sum_u * 100, 1) if sum_u > 0 else 0.0,
                    "avg_over2000": round(float(grp["over2000_units"].mean()), 1),
                    "strong_models": calc_strong_models(grp["date"].unique(), n_days),
                })

            stage_results.sort(key=lambda x: (x["event_name"], x["stage_order"]))

        return merged_results, stage_results

    media_breakdown, media_stages = build_event_breakdown("media_entries", "取材")
    manager_breakdown, manager_stages = build_event_breakdown("manager_entries", "店長")
    tweet_breakdown, tweet_stages = build_event_breakdown("tweet_entries", "店舗告知")
    all_stage_breakdown = media_stages + manager_stages + tweet_stages

    rec_records = []
    for _, row in daily.iterrows():
        d = row["date"]
        for rec_kw in row["recommend_list"]:
            matched_units = df_active[
                (df_active["date"] == d)
                & (df_active["machine_name"].str.contains(re.escape(rec_kw), na=False))
            ]
            if not matched_units.empty:
                rec_records.append({
                    "keyword": rec_kw,
                    "date": d,
                    "units": int(len(matched_units)),
                    "sum_games": float(matched_units["games"].sum()),
                    "sum_diff": float(matched_units["diff_coins"].sum()),
                    "win_units": int((matched_units["diff_coins"] > 0).sum()),
                })

    recommend_summary = []
    if rec_records:
        df_rec = pd.DataFrame(rec_records)
        for kw, grp in df_rec.groupby("keyword"):
            sum_u = int(grp["units"].sum())
            sum_g = float(grp["sum_games"].sum())
            sum_d = float(grp["sum_diff"].sum())
            sum_w = int(grp["win_units"].sum())
            recommend_summary.append({
                "keyword": str(kw),
                "days": int(len(grp)),
                "avg_diff": int(round(sum_d / sum_u)) if sum_u > 0 else 0,
                "payout_rate": calc_payout_rate(sum_d, sum_g),
                "win_rate": round(sum_w / sum_u * 100, 1) if sum_u > 0 else 0.0,
            })
        recommend_summary.sort(key=lambda x: (x["payout_rate"], x["days"]), reverse=True)

    best_condition = max(matrix_summary, key=lambda x: x["payout_rate"]) if matrix_summary else None
    top_media = [m for m in media_breakdown if m["avg_diff"] > 0][:3]
    top_managers = [m for m in manager_breakdown if m["avg_diff"] > 0][:3]
    top_tweets = [t for t in tweet_breakdown if t["avg_diff"] > 0][:3]
    top_recommends = [r for r in recommend_summary if r["avg_diff"] > 0][:3]

    recent_daily = []
    for _, r in daily.sort_values("date", ascending=False).head(30).iterrows():
        sum_u = int(r["active_units"])
        sum_g = float(r["total_games"])
        sum_d = float(r["total_diff"])
        m_texts = [f"{b}({s})" if s else b for b, s in r["media_entries"]]
        mgr_texts = [f"【店長】{b}({s})" if s else f"【店長】{b}" for b, s in r["manager_entries"]]
        t_texts = [f"{b}({s})" if s else b for b, s in r["tweet_entries"]]
        combined_tweets = mgr_texts + t_texts
        recent_daily.append({
            "date": r["date"],
            "weekday": r["weekday"],
            "day_type": r["day_type"],
            "active_units": sum_u,
            "avg_games": int(round(sum_g / sum_u)) if sum_u > 0 else 0,
            "total_diff": int(round(sum_d)),
            "avg_diff": int(round(sum_d / sum_u)) if sum_u > 0 else 0,
            "payout_rate": calc_payout_rate(sum_d, sum_g),
            "win_rate": round(int(r["win_units"]) / sum_u * 100, 1) if sum_u > 0 else 0.0,
            "over2000": int(r["over2000_units"]),
            "media_text": " / ".join(m_texts) if m_texts else "—",
            "tweet_text": " / ".join(combined_tweets) if combined_tweets else "—",
            "recommend_text": " / ".join(r["recommend_list"]) if r["recommend_list"] else "—",
        })

    store_stats = {
        "updated_at": datetime.now().strftime("%Y-%m-%d"),
        "period": f"{daily['date'].min()} 〜 {daily['date'].max()}",
        "total_days": int(len(daily)),
        "latest_units": latest_units,
        "best_condition": best_condition,
        "top_media": top_media,
        "top_managers": top_managers,
        "top_tweets": top_tweets,
        "top_recommends": top_recommends,
        "matrix_summary": matrix_summary,
        "day_type_summary": day_type_summary,
        "media_breakdown": media_breakdown,
        "manager_breakdown": manager_breakdown,
        "tweet_breakdown": tweet_breakdown,
        "stage_breakdown": all_stage_breakdown,
        "recommend_summary": recommend_summary,
        "recent_daily": recent_daily,
    }
    return store_stats, monthly_battle


def format_diff_html(val: int) -> str:
    if val > 0:
        return f'<span class="val-plus">+{val:,}枚</span>'
    if val < 0:
        return f'<span class="val-minus">{val:,}枚</span>'
    return "0枚"


def format_rate_html(rate: float) -> str:
    if rate >= 101.0:
        return f'<span class="val-plus">{rate:.2f}%</span>'
    if rate < 99.5:
        return f'<span class="val-minus">{rate:.2f}%</span>'
    return f"{rate:.2f}%"


def get_heatmap_class(avg_diff: int) -> str:
    if avg_diff >= 100:
        return "cell-hot"
    if avg_diff > 0:
        return "cell-warm"
    if avg_diff <= -100:
        return "cell-cold"
    return ""


def get_rank_badge(rank: int) -> str:
    if rank == 1:
        return '<span class="rank-badge rank-1">1位</span>'
    if rank == 2:
        return '<span class="rank-badge rank-2">2位</span>'
    if rank == 3:
        return '<span class="rank-badge rank-3">3位</span>'
    return f'<span class="rank-badge">{rank}位</span>'

def render_index_html(stores: list[dict], active_notices: list[dict]) -> str:
    """トップページ（index.html）を全店舗・全駅プルダウン入りの静的HTMLとして生成"""
    # station_order 順で重複なしの駅プルダウンを作成
    seen_stations = {}
    for s in sorted(stores, key=lambda x: x.get("station_order", 99)):
        st = s["station"]
        if st not in seen_stations:
            seen_stations[st] = s.get("station_order", 99)

    station_options = "".join(
        f'<option value="{html.escape(st)}">{html.escape(st)}駅</option>'
        for st in seen_stations.keys()
    )

    # 注目X投稿・匂わせ速報セクション
    notice_html = ""
    if active_notices:
        items_html = "".join(
            f"""
            <div class="notice-item">
              <div class="notice-meta">
                <span class="tag">{html.escape(n['category'])}</span>
                <span class="station-badge" style="margin:0;">{html.escape(n['station'])}駅</span>
                <a href="stores/{n['store_id']}.html"><strong>{html.escape(n['store_name'])}</strong></a>
                <span class="sub-num">（{n['post_date']} 投稿）</span>
              </div>
              <p class="notice-text">{html.escape(n['summary'])}</p>
              {f'<a href="{html.escape(n["url"])}" target="_blank" rel="noopener noreferrer" class="mini-x-link">𝕏 元ポストを確認 →</a>' if n['url'] else ''}
            </div>
            """
            for n in active_notices
        )
        notice_html = f"""
        <section id="notice-board">
          <div class="card notice-card">
            <h3>🔥 直近の注目X投稿・匂わせ速報</h3>
            <div class="notice-list">{items_html}</div>
          </div>
        </section>
        """

    # 全店舗カード
    cards_html = "".join(
        f"""
        <article class="card store-card" data-station="{html.escape(s['station'])}">
          <div>
            <div style="display:flex; justify-content:space-between; align-items:center; gap:6px; flex-wrap:wrap; margin-bottom:6px;">
              <span class="station-badge" style="margin-bottom:0;">{html.escape(s['station'])}駅</span>
              <div style="display:flex; gap:4px; flex-wrap:wrap;">
                {f'<a href="{html.escape(s["x_url"].split("?")[0])}" target="_blank" rel="noopener noreferrer" class="mini-x-link">𝕏 公式</a>' if s.get("x_url") else ""}
                {f'<a href="{html.escape(s["manager_x_url"].split("?")[0])}" target="_blank" rel="noopener noreferrer" class="mini-x-link" style="background:#fee2e2; color:#991b1b;">𝕏 店長</a>' if s.get("manager_x_url") else ""}
              </div>
            </div>
            <h2>{html.escape(s['name'])}</h2>
            <p class="store-meta">{html.escape(s['address'])}{f"（{s['slot_units']}台）" if s.get('slot_units') else ""}</p>
            <div class="tag-list">
              {"".join(f'<span class="tag">{html.escape(d)}</span>' for d in s["special_days"]) if s["special_days"] else '<span class="tag none">特日データ調査中</span>'}
            </div>
          </div>
          <a href="stores/{s['id']}.html" class="{'btn' if s.get('has_stats') else 'btn secondary'}">
            {'特日・取材分析を見る' if s.get('has_stats') else '店舗情報・集計状況'}
          </a>
        </article>
        """
        for s in stores
    )

    return f"""<!DOCTYPE html>
<html lang="ja">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>東武東上線 スロットデータラボ | 沿線ホールの特日・取材・月間差枚分析</title>
  <meta name="description" content="東武東上線（池袋〜朝霞）のパチスロ店舗別データ分析サイト。特日×取材の信頼度、店長X示唆、月間1台あたり平均差枚バトルを公開。">
  <link rel="canonical" href="{SITE_URL}/">
  <link rel="stylesheet" href="css/style.css">
</head>
<body data-page="index">
  <header class="site-header">
    <div class="container">
      <h1><a href="index.html">東武東上線 スロットデータラボ</a></h1>
      <p class="subtitle">沿線ホールの特日・取材実績・月間差枚ランキングの統計アーカイブ</p>
      <nav class="header-nav">
        <a href="index.html" class="nav-link active">店舗一覧・個別分析</a>
        <a href="battle.html" class="nav-link">🏆 月間差枚バトル（3部門）</a>
      </nav>
    </div>
  </header>

  <main class="container">
    <section class="card battle-banner">
      <div>
        <span class="station-badge">看板企画・自動集計</span>
        <h2 style="font-size:1.15rem; margin-bottom:4px;">🏆 東武東上線 月間差枚バトル（3部門ランキング）</h2>
        <p class="store-meta" style="margin-bottom:0;">
          1台あたり平均差枚で規模に関係なくガチ比較！「全日トータル」「特定日・週末限定」「ジャグラー部門」を公開中
        </p>
      </div>
      <a href="battle.html" class="btn" style="white-space:nowrap;">ランキングを見る →</a>
    </section>

    {notice_html}

    <!-- 広告枠プレースホルダー -->
    <!-- <div class="ad-slot"></div> -->

    <section class="filter-bar">
      <label for="station-filter">最寄駅で絞り込み：</label>
      <select id="station-filter">
        <option value="all">すべての駅（朝霞〜池袋）</option>
        {station_options}
      </select>
    </section>

    <section id="store-list" class="store-grid">
      {cards_html}
    </section>
  </main>

  <footer class="site-footer">
    <div class="container">
      <p>※掲載データは過去実績の統計集計であり、将来の出玉を保証するものではありません。</p>
      <p><a href="privacy.html">プライバシーポリシー・免責事項</a></p>
    </div>
  </footer>

  <script src="js/app.js"></script>
</body>
</html>
"""

def render_battle_html(all_monthly_battle: dict[str, dict]) -> str:
    today_str = datetime.now().strftime("%Y-%m-%d")
    months = sorted(all_monthly_battle.keys(), reverse=True)[:12]
    latest_ym = months[0] if months else None

    if latest_ym:
        latest_data = all_monthly_battle[latest_ym]
        all_rows = sorted(latest_data["all"], key=lambda x: (x["avg_diff"], x["payout_rate"]), reverse=True)
        sp_rows = sorted(latest_data["special"], key=lambda x: (x["avg_diff"], x["payout_rate"]), reverse=True)
        jug_rows = sorted(latest_data["juggler"], key=lambda x: (x["avg_diff"], x["payout_rate"]), reverse=True)

        month_options = "".join(
            f'<option value="{ym}">{ym.replace("-", "年")}月度</option>'
            for ym in months
        )

        def build_std_tbody(rows):
            if not rows:
                return '<tr><td colspan="7" class="center">該当データがありません</td></tr>'
            return "".join(
                f"""
                <tr>
                  <td class="center">{get_rank_badge(i + 1)}</td>
                  <td><a href="stores/{r['store_id']}.html"><strong>{html.escape(r['store_name'])}</strong></a></td>
                  <td><span class="station-badge" style="margin:0;">{html.escape(r['station'])}駅</span></td>
                  <td class="num">{r['days']}日</td>
                  <td class="num {get_heatmap_class(r['avg_diff'])}">{format_diff_html(r['avg_diff'])}</td>
                  <td class="num">{format_rate_html(r['payout_rate'])}</td>
                  <td class="num">{r['win_rate']:.1f}%</td>
                </tr>
                """
                for i, r in enumerate(rows)
            )

        def build_jug_tbody(rows):
            if not rows:
                return '<tr><td colspan="8" class="center">該当データがありません</td></tr>'
            return "".join(
                f"""
                <tr>
                  <td class="center">{get_rank_badge(i + 1)}</td>
                  <td><a href="stores/{r['store_id']}.html"><strong>{html.escape(r['store_name'])}</strong></a></td>
                  <td><span class="station-badge" style="margin:0;">{html.escape(r['station'])}駅</span></td>
                  <td class="num">{r['days']}日</td>
                  <td class="num {get_heatmap_class(r['avg_diff'])}">{format_diff_html(r['avg_diff'])}</td>
                  <td class="num">{format_rate_html(r['payout_rate'])}</td>
                  <td class="num">{html.escape(r['comb_prob'])}</td>
                  <td class="num">{html.escape(r['reg_prob'])}</td>
                </tr>
                """
                for i, r in enumerate(rows)
            )

        embedded_json = json.dumps(
            {ym: all_monthly_battle[ym] for ym in months},
            ensure_ascii=False,
        ).replace("</", "<\\/")

        battle_body = f"""
        <div class="filter-bar" style="justify-content:space-between; flex-wrap:wrap;">
          <div style="display:flex; align-items:center; gap:10px;">
            <label for="month-select">対象月を選択：</label>
            <select id="month-select">{month_options}</select>
          </div>
          <span class="store-meta" style="margin:0;">最終更新：{today_str} ／ 指標：1台あたり平均差枚（設置台数差を排除）</span>
        </div>

        <div class="card">
          <h3>① 全日トータル部門（ベースの甘さランキング）</h3>
          <p class="store-meta">月の全営業日を通じた1台あたり平均差枚。日々のベース設定の高さ・地力を評価</p>
          <div class="table-wrap">
            <table>
              <thead>
                <tr>
                  <th class="center">順位</th>
                  <th>店舗名</th>
                  <th>最寄駅</th>
                  <th class="num">集計日数</th>
                  <th class="num">1台平均差枚</th>
                  <th class="num">G数加重出率</th>
                  <th class="num">勝率</th>
                </tr>
              </thead>
              <tbody id="tbody-all">{build_std_tbody(all_rows)}</tbody>
            </table>
          </div>
        </div>

        <div class="card">
          <h3>② 特定日・週末限定部門（勝負どころランキング）</h3>
          <p class="store-meta">各店舗の特日および土日のみを対象とした1台あたり平均差枚。メリハリ営業店の本気度を評価</p>
          <div class="table-wrap">
            <table>
              <thead>
                <tr>
                  <th class="center">順位</th>
                  <th>店舗名</th>
                  <th>最寄駅</th>
                  <th class="num">対象日数</th>
                  <th class="num">1台平均差枚</th>
                  <th class="num">G数加重出率</th>
                  <th class="num">勝率</th>
                </tr>
              </thead>
              <tbody id="tbody-special">{build_std_tbody(sp_rows)}</tbody>
            </table>
          </div>
        </div>

        <div class="card">
          <h3>③ ジャグラー部門（ジャグラーシリーズ限定ランキング）</h3>
          <p class="store-meta">ジャグラー系機種のみの月間1台平均差枚・総G数基準の合算確率・REG確率</p>
          <div class="table-wrap">
            <table>
              <thead>
                <tr>
                  <th class="center">順位</th>
                  <th>店舗名</th>
                  <th>最寄駅</th>
                  <th class="num">集計日数</th>
                  <th class="num">1台平均差枚</th>
                  <th class="num">G数加重出率</th>
                  <th class="num">合成確率</th>
                  <th class="num">REG確率</th>
                </tr>
              </thead>
              <tbody id="tbody-juggler">{build_jug_tbody(jug_rows)}</tbody>
            </table>
          </div>
        </div>

        <script id="battle-data" type="application/json">{embedded_json}</script>
        <script>
          document.addEventListener("DOMContentLoaded", () => {{
            const sel = document.getElementById("month-select");
            const rawEl = document.getElementById("battle-data");
            if (!sel || !rawEl) return;
            const data = JSON.parse(rawEl.textContent);

            const fmtDiff = (v) => v > 0 ? `<span class="val-plus">+${{v.toLocaleString()}}枚</span>` : (v < 0 ? `<span class="val-minus">${{v.toLocaleString()}}枚</span>` : "0枚");
            const fmtRate = (r) => r >= 101 ? `<span class="val-plus">${{r.toFixed(2)}}%</span>` : (r < 99.5 ? `<span class="val-minus">${{r.toFixed(2)}}%</span>` : `${{r.toFixed(2)}}%`);
            const heat = (v) => v >= 100 ? "cell-hot" : (v > 0 ? "cell-warm" : (v <= -100 ? "cell-cold" : ""));
            const badge = (i) => i <= 3 ? `<span class="rank-badge rank-${{i}}">${{i}}位</span>` : `<span class="rank-badge">${{i}}位</span>`;

            sel.addEventListener("change", () => {{
              const m = data[sel.value];
              if (!m) return;

              const renderStd = (rows, elId) => {{
                const sorted = [...rows].sort((a, b) => (b.avg_diff - a.avg_diff) || (b.payout_rate - a.payout_rate));
                document.getElementById(elId).innerHTML = sorted.length
                  ? sorted.map((r, idx) => `
                    <tr>
                      <td class="center">${{badge(idx + 1)}}</td>
                      <td><a href="stores/${{r.store_id}}.html"><strong>${{r.store_name}}</strong></a></td>
                      <td><span class="station-badge" style="margin:0;">${{r.station}}駅</span></td>
                      <td class="num">${{r.days}}日</td>
                      <td class="num ${{heat(r.avg_diff)}}">${{fmtDiff(r.avg_diff)}}</td>
                      <td class="num">${{fmtRate(r.payout_rate)}}</td>
                      <td class="num">${{r.win_rate.toFixed(1)}}%</td>
                    </tr>`).join("")
                  : '<tr><td colspan="7" class="center">該当データがありません</td></tr>';
              }};

              renderStd(m.all, "tbody-all");
              renderStd(m.special, "tbody-special");

              const jugSorted = [...m.juggler].sort((a, b) => (b.avg_diff - a.avg_diff) || (b.payout_rate - a.payout_rate));
              document.getElementById("tbody-juggler").innerHTML = jugSorted.length
                ? jugSorted.map((r, idx) => `
                  <tr>
                    <td class="center">${{badge(idx + 1)}}</td>
                    <td><a href="stores/${{r.store_id}}.html"><strong>${{r.store_name}}</strong></a></td>
                    <td><span class="station-badge" style="margin:0;">${{r.station}}駅</span></td>
                    <td class="num">${{r.days}}日</td>
                    <td class="num ${{heat(r.avg_diff)}}">${{fmtDiff(r.avg_diff)}}</td>
                    <td class="num">${{fmtRate(r.payout_rate)}}</td>
                    <td class="num">${{r.comb_prob}}</td>
                    <td class="num">${{r.reg_prob}}</td>
                  </tr>`).join("")
                : '<tr><td colspan="8" class="center">該当データがありません</td></tr>';
            }});
          }});
        </script>
        """
    else:
        battle_body = """
        <div class="card">
          <h3>月間差枚バトル準備中</h3>
          <p class="store-meta">現在、各店舗の月次データを集計中です。</p>
        </div>
        """

    return f"""<!DOCTYPE html>
<html lang="ja">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>東武東上線 月間差枚バトル（3部門ランキング） | 東武東上線 スロットデータラボ</title>
  <meta name="description" content="東武東上線沿線パチスロ店の月間1台あたり平均差枚ランキング。全日トータル・特定日週末限定・ジャグラー部門の3部門で徹底比較。">
  <link rel="canonical" href="{SITE_URL}/battle.html">
  <link rel="stylesheet" href="css/style.css">
</head>
<body>
  <header class="site-header">
    <div class="container">
      <div class="site-title"><a href="index.html">東武東上線 スロットデータラボ</a></div>
      <p class="subtitle">沿線ホールの特日・取材実績・月間差枚ランキングの統計アーカイブ</p>
      <nav class="header-nav">
        <a href="index.html" class="nav-link">店舗一覧・個別分析</a>
        <a href="battle.html" class="nav-link active">🏆 月間差枚バトル（3部門）</a>
      </nav>
    </div>
  </header>

  <main class="container">
    <section class="card">
      <h1>🏆 東武東上線 月間差枚バトル</h1>
      <p class="store-meta" style="margin-bottom:0;">
        単日の偶然によるブレを平準化し、ホールの本当の地力を<strong>「1台あたり平均差枚」</strong>で横並び比較する月間ランキングです。
      </p>
    </section>

    {battle_body}
  </main>

  <footer class="site-footer">
    <div class="container">
      <p>※掲載データは過去実績の統計集計であり、将来の出玉を保証するものではありません。</p>
      <p><a href="privacy.html">プライバシーポリシー・免責事項</a></p>
    </div>
  </footer>
</body>
</html>
"""


def render_event_table(rows: list[dict], title: str, subtitle: str, empty_msg: str | None) -> str:
    if not rows:
        if empty_msg is None:
            return ""
        return f"""
        <div class="card">
          <h3>{html.escape(title)}</h3>
          <p class="store-meta">{html.escape(empty_msg)}</p>
        </div>
        """

    tbody = "".join(
        f"""
        <tr>
          <td><strong>{html.escape(m['event_name'])}</strong></td>
          <td class="num">{m['days']}回<span class="sub-num">（特日{m['special_days']}）</span></td>
          <td class="num {get_heatmap_class(m['avg_diff'])}">{format_diff_html(m['avg_diff'])}</td>
          <td class="num">{format_rate_html(m['payout_rate'])}</td>
          <td class="num">{m['win_rate']:.1f}%</td>
          <td class="num">{m['avg_over2000']}台</td>
          <td>{html.escape(' / '.join(m['strong_models']))}</td>
        </tr>
        """
        for m in rows
    )

    return f"""
    <div class="card">
      <h3>{html.escape(title)}</h3>
      <p class="store-meta">{html.escape(subtitle)}</p>
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>名称（全日程合算）</th>
              <th class="num">開催回数</th>
              <th class="num">台平均差枚</th>
              <th class="num">加重出率</th>
              <th class="num">勝率</th>
              <th class="num">+2000枚超</th>
              <th>好調機種傾向（3台以上稼働）</th>
            </tr>
          </thead>
          <tbody>{tbody}</tbody>
        </table>
      </div>
    </div>
    """


def render_stage_table(rows: list[dict], sec_num: int) -> str:
    if not rows:
        return ""

    tbody = "".join(
        f"""
        <tr>
          <td><span class="station-badge" style="margin:0;">{html.escape(r['kind'])}</span></td>
          <td><strong>{html.escape(r['event_name'])}</strong></td>
          <td><span class="tag">{html.escape(r['stage_label'])}</span></td>
          <td class="num">{r['days']}回<span class="sub-num">（特日{r['special_days']}）</span></td>
          <td class="num {get_heatmap_class(r['avg_diff'])}">{format_diff_html(r['avg_diff'])}</td>
          <td class="num">{format_rate_html(r['payout_rate'])}</td>
          <td class="num">{r['win_rate']:.1f}%</td>
          <td class="num">{r['avg_over2000']}台</td>
          <td>{html.escape(' / '.join(r['strong_models']))}</td>
        </tr>
        """
        for r in rows
    )

    return f"""
    <div class="card">
      <h3>{sec_num}. 複数日開催イベントの「日目別（初日〜最終日）」推移</h3>
      <p class="store-meta">2日目・3日目・最終日などの表記があるイベントについて、初日（無印含む）からの日次ごとの強弱を比較</p>
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>区分</th>
              <th>イベント名</th>
              <th>開催日次</th>
              <th class="num">回数</th>
              <th class="num">台平均差枚</th>
              <th class="num">加重出率</th>
              <th class="num">勝率</th>
              <th class="num">+2000枚超</th>
              <th>好調機種傾向</th>
            </tr>
          </thead>
          <tbody>{tbody}</tbody>
        </table>
      </div>
    </div>
    """


def render_store_html(
    store: dict,
    stats: dict | None,
    same_station_stores: list[dict],
    store_notices: list[dict],
) -> str:
    raw_name = store["name"]
    raw_station = store["station"]
    special_str = "・".join(store["special_days"]) if store["special_days"] else "調査中"

    raw_title = f"{raw_name}（{raw_station}駅）の特日・取材・店長X分析 | 東武東上線 スロットデータラボ"
    raw_meta_desc = f"東武東上線{raw_station}駅「{raw_name}」の特日（{special_str}）・媒体取材・店長X示唆・店舗公式告知データの統計分析レポート。"

    name = html.escape(raw_name)
    station = html.escape(raw_station)
    address = html.escape(store["address"])
    tel = html.escape(store.get("tel") or "非公開/調査中")
    open_time = html.escape(store.get("open_time") or "10:00")
    canonical_url = f"{SITE_URL}/stores/{store['id']}.html"

    unit_count = (stats.get("latest_units") if stats else None) or store.get("slot_units")
    units_text = f" ／ スロット台数：{unit_count}台" if unit_count else ""

    # 店舗公式X ＋ 店長X のリンクボタン生成
    x_buttons = []
    raw_x_url = (store.get("x_url") or "").strip()
    if raw_x_url:
        clean_x = raw_x_url.split("?")[0].rstrip("/")
        handle = clean_x.split("/")[-1]
        x_buttons.append(
            f'<a href="{html.escape(clean_x)}" target="_blank" rel="noopener noreferrer" '
            f'class="x-link-btn">𝕏 店舗公式 (@{html.escape(handle)})</a>'
        )
    raw_mgr_url = (store.get("manager_x_url") or "").strip()
    if raw_mgr_url:
        clean_mgr = raw_mgr_url.split("?")[0].rstrip("/")
        mgr_handle = clean_mgr.split("/")[-1]
        x_buttons.append(
            f'<a href="{html.escape(clean_mgr)}" target="_blank" rel="noopener noreferrer" '
            f'class="x-link-btn" style="background:#b91c1c;">𝕏 店長X (@{html.escape(mgr_handle)})</a>'
        )
    x_link_html = (
        f'<div style="display:flex; gap:8px; flex-wrap:wrap;">{"".join(x_buttons)}</div>'
        if x_buttons
        else ""
    )

    notice_html = ""
    if store_notices:
        n_items = "".join(
            f"""
            <div class="notice-item">
              <div class="notice-meta">
                <span class="tag">{html.escape(n['category'])}</span>
                <span class="sub-num">{n['post_date']} 投稿</span>
              </div>
              <p class="notice-text">{html.escape(n['summary'])}</p>
              {f'<a href="{html.escape(n["url"])}" target="_blank" rel="noopener noreferrer" class="mini-x-link">𝕏 元ポストを確認 →</a>' if n['url'] else ''}
            </div>
            """
            for n in store_notices
        )
        notice_html = f"""
        <section class="card notice-card">
          <h3>🔥 直近の注目X投稿・店長示唆</h3>
          <div class="notice-list">{n_items}</div>
        </section>
        """

    robots_meta = "" if stats else '\n  <meta name="robots" content="noindex, follow">'

    tags_html = (
        "".join(f'<span class="tag">{html.escape(d)}</span>' for d in store["special_days"])
        if store["special_days"]
        else '<span class="tag none">特日データ調査中</span>'
    )

    chart_script = ""

    if stats:
        bc = stats["best_condition"]
        best_cond_html = (
            f"<strong>{html.escape(bc['category'])}</strong><br>"
            f"台平均 {format_diff_html(bc['avg_diff'])} / 出率 {format_rate_html(bc['payout_rate'])}（{bc['days']}日）"
            if bc
            else "データ蓄積中"
        )

        top_m_html = (
            "<ul class='summary-list'>"
            + "".join(
                f"<li><strong>{html.escape(m['event_name'])}</strong>（{m['days']}回 / {format_diff_html(m['avg_diff'])}）</li>"
                for m in stats["top_media"]
            )
            + "</ul>"
            if stats["top_media"]
            else "<p class='store-meta'>プラス実績の取材データ蓄積中</p>"
        )

        # 店長ポストが強い場合は優先表示し、なければ店舗公式X示唆を表示
        combined_top_x = [
            {"label": f"【店長】{m['event_name']}", "days": m["days"], "avg_diff": m["avg_diff"]}
            for m in stats["top_managers"]
        ] + [
            {"label": t["event_name"], "days": t["days"], "avg_diff": t["avg_diff"]}
            for t in stats["top_tweets"]
        ]
        combined_top_x.sort(key=lambda x: x["avg_diff"], reverse=True)

        top_t_html = (
            "<ul class='summary-list'>"
            + "".join(
                f"<li><strong>{html.escape(x['label'])}</strong>（{x['days']}回 / {format_diff_html(x['avg_diff'])}）</li>"
                for x in combined_top_x[:3]
            )
            + "</ul>"
            if combined_top_x
            else "<p class='store-meta'>プラス実績の店長・店舗Xデータ蓄積中</p>"
        )

        top_r_html = (
            "<ul class='summary-list'>"
            + "".join(
                f"<li><strong>{html.escape(r['keyword'])}</strong>（{r['days']}日 / {format_diff_html(r['avg_diff'])}）</li>"
                for r in stats["top_recommends"]
            )
            + "</ul>"
            if stats["top_recommends"]
            else "<p class='store-meta'>おすすめ機種データ蓄積中</p>"
        )

        takeaway_section = f"""
        <div class="card takeaway-card">
          <h3>狙い目・立ち回りサマリー（結論）</h3>
          <p class="store-meta">集計期間：{stats['period']}（計{stats['total_days']}営業日 / 最終更新：{stats['updated_at']}）</p>
          <div class="takeaway-grid">
            <div class="takeaway-box">
              <div class="takeaway-label">最優先の狙い目条件</div>
              <div class="takeaway-val">{best_cond_html}</div>
            </div>
            <div class="takeaway-box">
              <div class="takeaway-label">期待できる媒体取材</div>
              <div class="takeaway-val">{top_m_html}</div>
            </div>
            <div class="takeaway-box">
              <div class="takeaway-label">強い店長ポスト・X示唆</div>
              <div class="takeaway-val">{top_t_html}</div>
            </div>
            <div class="takeaway-box">
              <div class="takeaway-label">好調な指定おすすめ機種</div>
              <div class="takeaway-val">{top_r_html}</div>
            </div>
          </div>
        </div>
        """

        matrix_rows = "".join(
            f"""
            <tr>
              <td><strong>{html.escape(r['category'])}</strong></td>
              <td class="num">{r['days']}日</td>
              <td class="num">{r['avg_games']:,}G</td>
              <td class="num {get_heatmap_class(r['avg_diff'])}">{format_diff_html(r['avg_diff'])}</td>
              <td class="num">{format_rate_html(r['payout_rate'])}</td>
              <td class="num">{r['win_rate']:.1f}%</td>
              <td class="num">{r['good_rate']:.1f}%</td>
              <td class="num">{r['avg_over2000']}台</td>
            </tr>
            """
            for r in stats["matrix_summary"]
        )

        chart_labels = json.dumps([r["category"] for r in stats["matrix_summary"]], ensure_ascii=False).replace("</", "<\\/")
        chart_diffs = json.dumps([r["avg_diff"] for r in stats["matrix_summary"]], ensure_ascii=False).replace("</", "<\\/")
        chart_rates = json.dumps([r["payout_rate"] for r in stats["matrix_summary"]], ensure_ascii=False).replace("</", "<\\/")

        chart_script = f"""
        <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.3/dist/chart.umd.min.js"></script>
        <script>
          document.addEventListener("DOMContentLoaded", () => {{
            const ctx = document.getElementById("conditionChart");
            if (!ctx) return;
            const labels = {chart_labels};
            const diffs = {chart_diffs};
            const rates = {chart_rates};
            new Chart(ctx, {{
              data: {{
                labels: labels,
                datasets: [
                  {{
                    type: "bar",
                    label: "台平均差枚 (枚)",
                    data: diffs,
                    backgroundColor: diffs.map(v => v >= 0 ? "rgba(220, 38, 38, 0.75)" : "rgba(37, 99, 235, 0.65)"),
                    borderRadius: 4,
                    yAxisID: "yDiff"
                  }},
                  {{
                    type: "line",
                    label: "G数加重出率 (%)",
                    data: rates,
                    borderColor: "#d97706",
                    backgroundColor: "#d97706",
                    borderWidth: 2,
                    tension: 0.2,
                    yAxisID: "yRate"
                  }}
                ]
              }},
              options: {{
                responsive: true,
                maintainAspectRatio: false,
                interaction: {{ mode: "index", intersect: false }},
                scales: {{
                  yDiff: {{
                    type: "linear",
                    position: "left",
                    title: {{ display: true, text: "台平均差枚 (枚)" }}
                  }},
                  yRate: {{
                    type: "linear",
                    position: "right",
                    grid: {{ drawOnChartArea: false }},
                    title: {{ display: true, text: "加重出率 (%)" }}
                  }}
                }}
              }}
            }});
          }});
        </script>
        """

        matrix_section = f"""
        <div class="card">
          <h3>1. 特日 × 媒体取材 × 店長・店舗X 条件別パフォーマンス</h3>
          <div class="chart-box">
            <canvas id="conditionChart"></canvas>
          </div>
          <div class="table-wrap">
            <table>
              <thead>
                <tr>
                  <th>条件区分</th>
                  <th class="num">日数</th>
                  <th class="num">平均G数</th>
                  <th class="num">台平均差枚</th>
                  <th class="num">G数加重出率</th>
                  <th class="num">勝率</th>
                  <th class="num">好結果率</th>
                  <th class="num">+2000枚超</th>
                </tr>
              </thead>
              <tbody>{matrix_rows}</tbody>
            </table>
          </div>
        </div>
        """

        dt_rows = "".join(
            f"""
            <tr>
              <td><strong>{html.escape(r['day_type'])}</strong></td>
              <td class="num">{r['days']}日</td>
              <td class="num">{r['avg_games']:,}G</td>
              <td class="num {get_heatmap_class(r['avg_diff'])}">{format_diff_html(r['avg_diff'])}</td>
              <td class="num">{format_rate_html(r['payout_rate'])}</td>
              <td class="num">{r['win_rate']:.1f}%</td>
              <td class="num">{r['avg_over2000']}台</td>
            </tr>
            """
            for r in stats["day_type_summary"]
        )
        day_type_section = f"""
        <div class="card">
          <h3>2. 特定日区分別の実績比較（出率順）</h3>
          <div class="table-wrap">
            <table>
              <thead>
                <tr>
                  <th>特定日区分</th>
                  <th class="num">日数</th>
                  <th class="num">平均G数</th>
                  <th class="num">台平均差枚</th>
                  <th class="num">G数加重出率</th>
                  <th class="num">勝率</th>
                  <th class="num">+2000枚超</th>
                </tr>
              </thead>
              <tbody>{dt_rows}</tbody>
            </table>
          </div>
        </div>
        """

        sec_num = 3
        media_section = render_event_table(
            stats["media_breakdown"],
            f"{sec_num}. 媒体「取材」別の信頼度ランキング（全日程合算）",
            "「取材」を含む第三者媒体イベントのみを抽出し、括弧書き・開催日数を統合した総合実績",
            "現在、「取材」に該当するイベントデータは蓄積中です。",
        )
        sec_num += 1

        # 店長ポスト（ある場合のみ独立表示）
        manager_section = render_event_table(
            stats["manager_breakdown"],
            f"{sec_num}. 店長ポスト・店長示唆別の実績（全日程合算）",
            "店長アカウントの投稿（【店長】タグ）があった日の出玉・好調機種傾向",
            None,
        )
        if manager_section:
            sec_num += 1

        tweet_section = render_event_table(
            stats["tweet_breakdown"],
            f"{sec_num}. 店舗公式告知・X示唆（スローガン・新装等）別の実績（全日程合算）",
            "店舗公式アカウントの投稿・スローガン・新装告知ワード別の総合実績",
            "現在、店舗告知・X示唆のデータは蓄積中です。",
        )
        sec_num += 1

        stage_section = render_stage_table(stats["stage_breakdown"], sec_num)
        if stage_section:
            sec_num += 1

        if stats["recommend_summary"]:
            rec_rows = "".join(
                f"""
                <tr>
                  <td><strong>{html.escape(r['keyword'])}</strong></td>
                  <td class="num">{r['days']}日</td>
                  <td class="num {get_heatmap_class(r['avg_diff'])}">{format_diff_html(r['avg_diff'])}</td>
                  <td class="num">{format_rate_html(r['payout_rate'])}</td>
                  <td class="num">{r['win_rate']:.1f}%</td>
                </tr>
                """
                for r in stats["recommend_summary"]
            )
            rec_section = f"""
            <div class="card">
              <h3>{sec_num}. 「おすすめ機種」指定時の対象機種実績</h3>
              <p class="store-meta">店舗・店長のおすすめ機種に指定された日の対象機種のみの加重平均成績</p>
              <div class="table-wrap">
                <table>
                  <thead>
                    <tr>
                      <th>指定機種名</th>
                      <th class="num">指定日数</th>
                      <th class="num">対象台平均差枚</th>
                      <th class="num">G数加重出率</th>
                      <th class="num">対象台勝率</th>
                    </tr>
                  </thead>
                  <tbody>{rec_rows}</tbody>
                </table>
              </div>
            </div>
            """
            sec_num += 1
        else:
            rec_section = ""

        recent_rows = "".join(
            f"""
            <tr>
              <td class="nowrap">{r['date']}</td>
              <td class="center">{r['weekday']}</td>
              <td class="nowrap">{html.escape(r['day_type'])}</td>
              <td class="num">{r['active_units']}台</td>
              <td class="num">{r['avg_games']:,}G</td>
              <td class="num">{format_diff_html(r['total_diff'])}</td>
              <td class="num {get_heatmap_class(r['avg_diff'])}">{format_diff_html(r['avg_diff'])}</td>
              <td class="num">{format_rate_html(r['payout_rate'])}</td>
              <td class="num">{r['win_rate']:.1f}%</td>
              <td class="num">{r['over2000']}</td>
              <td>{html.escape(r['media_text'])}</td>
              <td>{html.escape(r['tweet_text'])}</td>
              <td>{html.escape(r['recommend_text'])}</td>
            </tr>
            """
            for r in stats["recent_daily"]
        )
        recent_section = f"""
        <div class="card">
          <h3>{sec_num}. 直近30営業日の日別営業レポート</h3>
          <p class="store-meta">横スクロールで取材・店長ポスト・店舗告知・おすすめ機種の履歴を確認できます</p>
          <div class="table-wrap">
            <table class="report-table">
              <thead>
                <tr>
                  <th>日付</th>
                  <th>曜</th>
                  <th>特定日区分</th>
                  <th class="num">稼働台</th>
                  <th class="num">平均G数</th>
                  <th class="num">総差枚</th>
                  <th class="num">平均差枚</th>
                  <th class="num">加重出率</th>
                  <th class="num">勝率</th>
                  <th class="num">2000超</th>
                  <th>媒体取材</th>
                  <th>店長・店舗X告知</th>
                  <th>おすすめ機種</th>
                </tr>
              </thead>
              <tbody>{recent_rows}</tbody>
            </table>
          </div>
        </div>
        """

        body_stats_html = (
            takeaway_section
            + matrix_section
            + day_type_section
            + media_section
            + manager_section
            + tweet_section
            + stage_section
            + rec_section
            + recent_section
        )
    else:
        body_stats_html = f"""
        <div class="card">
          <h3>出玉・取材データ集計状況</h3>
          <p style="margin-top:8px;">
            <strong>{name}</strong>（{station}駅）の過去差枚データおよび取材スケジュールの収集・突合を順次進めています。
          </p>
          <p class="store-meta" style="margin-top:8px;">
            ※本ページは基本店舗情報および特日スケジュール（{html.escape(special_str)}）のアーカイブとして公開しています。
          </p>
        </div>
        """

    if same_station_stores:
        nearby_links = "".join(
            f'<li><a href="{s["id"]}.html">{html.escape(s["name"])}</a></li>'
            for s in same_station_stores
        )
        nearby_html = f"""
        <div class="card">
          <h3>{station}駅周辺の他ホールデータ</h3>
          <ul style="margin: 10px 0 0 20px; line-height: 2;">
            {nearby_links}
          </ul>
        </div>
        """
    else:
        nearby_html = ""

    return f"""<!DOCTYPE html>
<html lang="ja">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>{html.escape(raw_title)}</title>
  <meta name="description" content="{html.escape(raw_meta_desc)}">{robots_meta}
  <link rel="canonical" href="{canonical_url}">
  <link rel="stylesheet" href="../css/style.css">
</head>
<body>
  <header class="site-header">
    <div class="container">
      <div class="site-title"><a href="../index.html">東武東上線 スロットデータラボ</a></div>
      <p class="subtitle">沿線ホールの特日・取材実績・月間差枚ランキングの統計アーカイブ</p>
      <nav class="header-nav">
        <a href="../index.html" class="nav-link">店舗一覧・個別分析</a>
        <a href="../battle.html" class="nav-link">🏆 月間差枚バトル（3部門）</a>
      </nav>
    </div>
  </header>

  <main class="container">
    <nav class="breadcrumb">
      <a href="../index.html">← 店舗一覧に戻る</a> ／ {station}駅エリア
    </nav>

    <section class="card">
      <div class="store-top-row">
        <div>
          <span class="station-badge">{station}駅</span>
          <h1>{name}</h1>
        </div>
        {x_link_html}
      </div>
      <p class="store-meta">住所：{address} ／ 営業時間：{open_time}〜 ／ TEL：{tel}{units_text}</p>
      <div class="tag-list">{tags_html}</div>
    </section>

    {notice_html}

    <!-- 広告枠プレースホルダー -->
    <!-- <div class="ad-slot"></div> -->

    <section>
      {body_stats_html}
    </section>

    {nearby_html}
  </main>

  <footer class="site-footer">
    <div class="container">
      <p>※掲載データは過去実績の統計集計であり、将来の出玉を保証するものではありません。</p>
      <p><a href="../privacy.html">プライバシーポリシー・免責事項</a></p>
    </div>
  </footer>
  {chart_script}
</body>
</html>
"""


def generate_sitemap_and_robots(stores: list[dict], has_battle: bool):
    today = datetime.now().strftime("%Y-%m-%d")
    urls = [
        f"  <url><loc>{SITE_URL}/</loc><lastmod>{today}</lastmod><priority>1.0</priority></url>",
    ]
    if has_battle:
        urls.append(
            f"  <url><loc>{SITE_URL}/battle.html</loc><lastmod>{today}</lastmod><priority>0.9</priority></url>"
        )
    urls.append(
        f"  <url><loc>{SITE_URL}/privacy.html</loc><lastmod>{today}</lastmod><priority>0.3</priority></url>"
    )

    for s in stores:
        if not s.get("has_stats"):
            continue
        urls.append(
            f"  <url><loc>{SITE_URL}/stores/{s['id']}.html</loc><lastmod>{today}</lastmod><priority>0.8</priority></url>"
        )

    sitemap_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        '<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">\n'
        + "\n".join(urls)
        + "\n</urlset>\n"
    )
    (SITE_DIR / "sitemap.xml").write_text(sitemap_xml, encoding="utf-8")

    robots_txt = f"User-agent: *\nAllow: /\nSitemap: {SITE_URL}/sitemap.xml\n"
    (SITE_DIR / "robots.txt").write_text(robots_txt, encoding="utf-8")
    print("[OK] sitemap.xml / robots.txt 生成完了")


def main():
    with open(STORES_JSON, encoding="utf-8") as f:
        stores = json.load(f)

    STORES_HTML_DIR.mkdir(parents=True, exist_ok=True)
    stats_cache = {}
    all_monthly_battle = {}

    active_notices = load_active_notices(stores)
    with open(NOTICES_JSON, "w", encoding="utf-8") as f:
        json.dump(active_notices, f, ensure_ascii=False, indent=2)
    print(f"[OK] 注目X投稿データ出力完了（有効件数: {len(active_notices)}件）")

    for store in stores:
        store["has_stats"] = False
        sid = store["id"]
        if sid in EXCEL_MAP:
            res = aggregate_store_excel(store, EXCEL_MAP[sid])
            if res:
                stats, monthly_battle = res
                stats_cache[sid] = stats
                store["has_stats"] = True
                if stats.get("latest_units"):
                    store["slot_units"] = stats["latest_units"]

                for ym, depts in monthly_battle.items():
                    if ym not in all_monthly_battle:
                        all_monthly_battle[ym] = {"all": [], "special": [], "juggler": []}
                    if depts["all"]:
                        all_monthly_battle[ym]["all"].append(depts["all"])
                    if depts["special"]:
                        all_monthly_battle[ym]["special"].append(depts["special"])
                    if depts["juggler"]:
                        all_monthly_battle[ym]["juggler"].append(depts["juggler"])

    for store in stores:
        sid = store["id"]
        same_station = [s for s in stores if s["station"] == store["station"] and s["id"] != sid]
        store_notices = [n for n in active_notices if n["store_id"] == sid]
        html_content = render_store_html(store, stats_cache.get(sid), same_station, store_notices)
        (STORES_HTML_DIR / f"{sid}.html").write_text(html_content, encoding="utf-8")

    print(f"[OK] 全{len(stores)}店舗分のHTMLページを stores/ に出力完了（集計済: {len(stats_cache)}店舗）")

    battle_html = render_battle_html(all_monthly_battle)
    BATTLE_HTML_PATH.write_text(battle_html, encoding="utf-8")
    # トップページ（index.html）を生成
    INDEX_HTML_PATH.write_text(render_index_html(stores, active_notices), encoding="utf-8")
    print("[OK] トップページ（index.html）出力完了")
    print(f"[OK] 月間差枚バトルページ（battle.html）出力完了（対象月数: {len(all_monthly_battle)}ヶ月）")

    with open(STORES_JSON, "w", encoding="utf-8") as f:
        json.dump(stores, f, ensure_ascii=False, indent=2)

    generate_sitemap_and_robots(stores, has_battle=bool(all_monthly_battle))


if __name__ == "__main__":
    main()