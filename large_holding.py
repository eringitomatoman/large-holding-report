"""日本株 大量保有報告書 日次サマリー

EDINET API v2 から大量保有報告書・変更報告書を日付ごとに取得し、発行会社・提出者・
保有割合の増減・保有目的を整理して、アクティビスト／機関投資家などの資金が
どの銘柄に向かっているかを HTML レポートと CSV に出力する。

事前準備:
    EDINET API キーを取得し (https://api.edinet-fsa.go.jp/api/auth/index.aspx?mode=1)、
    環境変数 EDINET_API_KEY に設定する。

使い方:
    .venv\\Scripts\\python large_holding.py                   # 本日分を取得し、取得済みの全期間を集計
    .venv\\Scripts\\python large_holding.py --date 2026-12-04
    .venv\\Scripts\\python large_holding.py --days 90         # 少なくとも直近90日を集計 (未取得の日は取得する)
    .venv\\Scripts\\python large_holding.py --refresh         # キャッシュを使わず取り直す
"""

import argparse
import datetime as dt
import io
import json
import os
import re
import sys
import time
import unicodedata
import zipfile
from pathlib import Path

import numpy as np
import pandas as pd
import requests
import yfinance as yf

ROOT = Path(__file__).resolve().parent
DATA_DIR = ROOT / "data"
CACHE_DIR = DATA_DIR / "large_holding"
REPORT_DIR = ROOT / "reports"
JPX_URL = "https://www.jpx.co.jp/markets/statistics-equities/misc/tvdivq0000001vg2-att/data_j.xlsx"
JPX_FILE = DATA_DIR / "data_j.xlsx"

EDINET_API = "https://api.edinet-fsa.go.jp/api/v2"
EDINET_VIEW = "https://disclosure2.edinet-fsa.go.jp/WZEK0040.aspx?{}"
LARGE_HOLDING_ORDINANCE = "060"
DOC_TYPES = {"350", "360"}  # 大量保有報告書・変更報告書 / 訂正報告書

# CSV(XBRL変換)から取り出す項目: (要素IDのローカル名, 項目名)。どちらかに一致した行を使う
ITEMS = {
    "issuer_name": ("NameOfIssuer", "発行者の名称"),
    "issuer_code": ("SecurityCodeOfIssuer", "証券コード"),
    "ratio": ("HoldingRatioOfShareCertificatesEtc", "株券等保有割合"),
    "ratio_prev": ("HoldingRatioOfShareCertificatesEtcPerLastReport", "直前の報告書に記載された株券等保有割合"),
    "held": ("TotalNumberOfStocksEtcHeld", "保有株券等の数（総数）"),
    "outstanding": ("TotalNumberOfOutstandingStocksEtc", "発行済株式等総数"),
    "purpose": ("PurposeOfHolding", "保有目的"),
    "trigger_date": ("DateWhenFilingRequirementAroseCoverPage", "報告義務発生日、表紙"),
    "reason": ("ReasonForFilingChangeReportCoverPage", "変更報告書提出事由、表紙"),
}
COLUMNS = ["docID", "submitted", "kind", "description", "filer", "filer_edinet", "issuer_edinet", "issuer_name",
           "code", "ratio", "ratio_prev", "held", "outstanding", "purpose", "trigger_date", "reason"]
NEW_REPORT_THRESHOLD = 5.0  # 新規報告の直前割合は非開示 (5%未満) のため、増加分は 割合 - 5pt と保守的に見積もる

# 提出者名(NFKC・空白/中黒除去後)に対する分類。上から順に判定する
FILER_CATEGORIES = {
    "アクティビスト": [
        "エフィッシモ", "シティインデックスイレブンス", "株式会社レノ", "南青山不動産", "エスグラント", "野村絢", "村上世彰",
        "ATRA", "ストラテジックキャピタル", "オアシスマネジメント", "ダルトン", "エリオット", "バリューアクト",
        "スリーディーインベストメント", "3Dインベストメント", "アセットバリューインベスターズ", "ひびきパース",
        "シルチェスター", "ファラロン", "キングストリート", "いちごアセット", "ニッポンアクティブバリュー",
        "タイヨウファンド", "タイヨウパシフィック", "パリサー", "サードポイント", "リムアドバイザーズ",
        "カナメキャピタル", "ありあけキャピタル", "山内ナンバーテン", "インディペンデントフランチャイズ",
        "ストーンバーグ", "グリーンライト", "マネックスアクティビスト", "アクティビスト",
    ],
    "証券会社": [
        "証券", "證券", "セキュリティーズ", "SECURITIES", "メリルリンチ", "グローバルマーケッツ",
        "パリバエスエー", "インターナショナルピーエルシー", "ユービーエスエイジー", "モルガンスタンレーアンドカンパニー",
    ],
    "機関投資家": [
        "アセットマネジメント", "アセットマネージメント", "投信", "投資顧問", "インベストメントマネジメント",
        "インベストメントマネージメント", "インベストメンツ", "キャピタルマネジメント", "信託銀行", "生命保険",
        "損害保険", "海上火災", "銀行", "ブラックロック", "バンガード", "フィデリティ", "キャピタルリサーチ",
        "キャピタルグループ", "ステートストリート", "ノルウェー", "インベスコ", "ウエリントン", "ウェリントン",
        "ロウプライス", "アライアンスバーンスタイン", "シュローダー", "レオスキャピタル", "ノーザントラスト",
        "ディメンショナル", "アバディーン", "ジェーピーモルガン", "ゴールドマンサックス", "ベイリーギフォード",
        "ブランデス", "マラソン", "ジャナス", "アムンディ", "ピクテ", "日興",
    ],
}
CATEGORY_OTHER = "その他（事業会社・提携・個人等）"
# 保有目的がこれに当たる報告は、提出者が銀行・運用会社等でも市場外の要因 (提携・統合・政策保有) としてその他に回す
STRATEGIC_PURPOSE = r"資本業務提携|業務提携|資本提携|経営統合|経営参加|子会社化|完全子会社|安定株主|政策(?:保有|投資)|公開買付"
# 証券会社 (貸株・トレーディング) とその他 (TOB・資本提携・創業家等) は市場での資金の向きを表しにくいため初期表示から外す
DEFAULT_CATEGORIES = ["アクティビスト", "機関投資家"]


def normalize_name(name: str) -> str:
    s = unicodedata.normalize("NFKC", name or "").upper()
    return re.sub(r"[\s・･,.\-ー‐()（）]", "", s)


def classify_filer(name: str) -> str:
    key = normalize_name(name)
    for cat, words in FILER_CATEGORIES.items():
        if any(normalize_name(w) in key for w in words):
            return cat
    return CATEGORY_OTHER


def api_key() -> str:
    key = os.environ.get("EDINET_API_KEY")
    if not key:
        sys.exit("環境変数 EDINET_API_KEY が未設定です (EDINET API キーを設定してください)")
    return key


def edinet_get(session: requests.Session, path: str, params: dict, key: str) -> requests.Response:
    """キーは URL のクエリに載るため、例外・エラー表示に URL を含めない"""
    for attempt in range(4):
        try:
            resp = session.get(f"{EDINET_API}/{path}", params={**params, "Subscription-Key": key}, timeout=60)
        except requests.RequestException as e:
            raise RuntimeError(f"EDINET API 通信エラー ({path}): {type(e).__name__}") from None
        if resp.status_code in (429, 500, 502, 503, 504):
            time.sleep(2 ** attempt)
            continue
        if resp.status_code == 401:
            sys.exit("EDINET API キーが無効です (401)")
        if resp.ok:
            return resp
        break
    raise RuntimeError(f"EDINET API エラー ({path}, {params}): HTTP {resp.status_code}")


def list_filings(session: requests.Session, date: dt.date, key: str) -> list[dict]:
    body = edinet_get(session, "documents.json", {"date": f"{date:%Y-%m-%d}", "type": 2}, key).json()
    status = str(body.get("metadata", {}).get("status", body.get("statusCode", "200")))
    if status != "200":
        raise RuntimeError(f"EDINET API エラー {status}: {body}")
    return [d for d in body.get("results") or []
            if d.get("ordinanceCode") == LARGE_HOLDING_ORDINANCE and d.get("docTypeCode") in DOC_TYPES
            and d.get("withdrawalStatus") == "0"]


def fetch_items(session: requests.Session, doc_id: str, key: str) -> pd.DataFrame:
    """書類の XBRL→CSV (type=5) をメモリ上で展開して結合する"""
    resp = edinet_get(session, f"documents/{doc_id}", {"type": 5}, key)
    frames = []
    with zipfile.ZipFile(io.BytesIO(resp.content)) as zf:
        for name in zf.namelist():
            if name.startswith("XBRL_TO_CSV/") and name.endswith(".csv"):
                frames.append(pd.read_csv(io.BytesIO(zf.read(name)), sep="\t", encoding="utf-16", dtype=str))
    return pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()


def pick(items: pd.DataFrame, field: str) -> pd.DataFrame:
    elem, label = ITEMS[field]
    local = items["要素ID"].str.split(":").str[-1]
    hit = items[(local == elem) | (items["項目名"].str.strip() == label)]
    return hit[hit["値"].notna() & ~hit["値"].str.strip().isin(["", "－", "-"])]


def pick_number(items: pd.DataFrame, field: str) -> float:
    """共同保有者がいる場合は個別と合計が並ぶため、最大値(=合計)を採る"""
    vals = pd.to_numeric(pick(items, field)["値"], errors="coerce").dropna()
    return float(vals.max()) if len(vals) else np.nan


def pick_ratio(items: pd.DataFrame, field: str) -> float:
    """XBRLの割合は小数 (0.05=5%) なので % に直す"""
    v = pick_number(items, field)
    return v * 100 if v <= 1 else v


def pick_text(items: pd.DataFrame, field: str) -> str:
    hit = pick(items, field)
    return hit["値"].iloc[0].strip() if len(hit) else ""


def report_kind(meta: dict) -> str:
    desc = meta.get("docDescription") or ""
    if meta.get("docTypeCode") == "360" or "訂正" in desc:
        return "訂正"
    if "変更報告書" in desc:
        return "変更"
    return "新規"


def parse_filing(meta: dict, items: pd.DataFrame) -> dict:
    rec = {
        "docID": meta["docID"], "submitted": meta.get("submitDateTime"), "kind": report_kind(meta),
        "description": meta.get("docDescription"), "filer": meta.get("filerName"),
        "filer_edinet": meta.get("edinetCode"), "issuer_edinet": meta.get("issuerEdinetCode"),
    }
    if items.empty:
        return rec
    code = pick_text(items, "issuer_code")
    rec.update({
        "issuer_name": pick_text(items, "issuer_name"),
        "code": code[:4] if code else "",
        "ratio": pick_ratio(items, "ratio"),
        "ratio_prev": pick_ratio(items, "ratio_prev"),
        "held": pick_number(items, "held"),
        "outstanding": pick_number(items, "outstanding"),
        "purpose": pick_text(items, "purpose"),
        "trigger_date": pick_text(items, "trigger_date"),
        "reason": pick_text(items, "reason"),
    })
    return rec


def load_day(session: requests.Session, date: dt.date, key: str, refresh: bool) -> pd.DataFrame:
    """1日分の大量保有報告をパースして返す。当日以前の確定日はキャッシュする"""
    cache = CACHE_DIR / f"{date:%Y%m%d}.csv"
    final = date < dt.date.today()
    if cache.exists() and final and not refresh:
        df = pd.read_csv(cache, dtype={"code": str, "docID": str}, encoding="utf-8-sig")
        if set(COLUMNS) <= set(df.columns):  # 項目追加前の古いキャッシュは取り直す
            return df

    metas = list_filings(session, date, key)
    records = []
    for meta in metas:
        items = fetch_items(session, meta["docID"], key) if meta.get("csvFlag") == "1" else pd.DataFrame()
        records.append(parse_filing(meta, items))
        time.sleep(0.2)
    print(f"  {date:%Y-%m-%d}: {len(metas)}件")
    df = pd.DataFrame(records, columns=COLUMNS)
    df["date"] = f"{date:%Y-%m-%d}"
    if final:
        CACHE_DIR.mkdir(parents=True, exist_ok=True)
        df.to_csv(cache, index=False, encoding="utf-8-sig")
    return df


def load_sectors() -> pd.DataFrame:
    if not JPX_FILE.exists():
        DATA_DIR.mkdir(exist_ok=True)
        resp = requests.get(JPX_URL, timeout=60)
        resp.raise_for_status()
        JPX_FILE.write_bytes(resp.content)
    df = pd.read_excel(JPX_FILE, dtype={"コード": str})
    df = df.rename(columns={"コード": "code", "銘柄名": "jpx_name", "33業種区分": "sector33", "市場・商品区分": "market"})
    return df[["code", "jpx_name", "sector33", "market"]].drop_duplicates("code")


def display_name(name) -> str:
    """全角英数・全角スペースを半角にそろえる"""
    return re.sub(r"\s+", " ", unicodedata.normalize("NFKC", name if isinstance(name, str) else "")).strip()


def fetch_prices(codes: list[str], start: pd.Timestamp) -> pd.DataFrame:
    tickers = [f"{c}.T" for c in codes]
    cache = DATA_DIR / f"prices_lh_{dt.date.today():%Y%m%d}_{start:%Y%m%d}_{len(tickers)}.pkl"
    if cache.exists():
        return pd.read_pickle(cache)
    raw = yf.download(tickers, start=start, auto_adjust=False, progress=False, threads=True)
    close = raw["Close"].dropna(axis=1, how="all").ffill()
    close.to_pickle(cache)
    return close


def attach_prices(df: pd.DataFrame) -> pd.DataFrame:
    """報告義務発生日 (なければ提出日) 時点の終値を付け、増減分の推定金額 (億円) を出す"""
    df = df.copy()
    when = pd.to_datetime(df["trigger_date"].fillna(df["date"]), errors="coerce").fillna(pd.to_datetime(df["date"]))
    codes = sorted(c for c in df["code"].unique() if c)
    # 訂正報告は義務発生日が数年前のこともあるため、取得期間は集計期間を基準にする
    start = pd.Timestamp(df["date"].min()) - pd.Timedelta(days=30)
    close = fetch_prices(codes, start) if codes else pd.DataFrame()

    def price(code: str, at: pd.Timestamp) -> float:
        if f"{code}.T" not in close.columns:
            return np.nan
        s = close[f"{code}.T"].dropna()
        before = s.loc[:at]
        if len(before):
            return float(before.iloc[-1])
        return float(s.iloc[0]) if len(s) else np.nan

    df["price"] = [price(c, w) for c, w in zip(df["code"], when)]
    df["est_amount"] = df["est_delta"] / 100 * df["outstanding"] * df["price"] / 1e8
    return df


def enrich(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df["code"] = df["code"].fillna("").astype(str)
    df["filer"] = df["filer"].map(display_name)
    df["issuer_name"] = df["issuer_name"].map(display_name)
    df["category"] = df["filer"].map(classify_filer)
    strategic = df["purpose"].fillna("").str.contains(STRATEGIC_PURPOSE)
    df.loc[strategic & df["category"].isin(["機関投資家", "証券会社"]), "category"] = CATEGORY_OTHER
    df["delta"] = df["ratio"] - df["ratio_prev"]
    df["base"] = np.where(df["kind"] == "新規", NEW_REPORT_THRESHOLD, df["ratio_prev"])
    df["est_delta"] = np.where(df["kind"] == "訂正", np.nan, df["ratio"] - df["base"])
    purpose = df["purpose"].fillna("")
    # 「重要提案行為等を行うことはない」のような否定は除く
    df["proposal"] = purpose.str.contains("重要提案行為") & ~purpose.str.contains(r"重要提案行為.{0,12}?(?:ない|なし|ません)")
    # 新規は直前の割合が5%未満(非開示)のため増加扱い、変更は割合の増減で判定
    df["direction"] = np.select(
        [df["kind"] == "訂正", df["kind"] == "新規", df["delta"] > 0, df["delta"] < 0],
        ["訂正", "増加", "増加", "減少"], "変化なし")
    df = df.merge(load_sectors(), on="code", how="left")
    df["issuer"] = df["issuer_name"].where(df["issuer_name"] != "", df["jpx_name"])
    df["url"] = df["docID"].map(EDINET_VIEW.format)
    return attach_prices(df)


def build_report(df: pd.DataFrame, meta: dict) -> str:
    cols = ["date", "submitted", "docID", "kind", "direction", "code", "issuer", "sector33", "market", "filer",
            "filer_edinet", "category", "ratio", "ratio_prev", "base", "est_delta", "outstanding", "price",
            "est_amount", "purpose", "proposal", "reason", "trigger_date", "url"]
    out = df[cols].replace([np.inf, -np.inf], np.nan).round({"ratio": 2, "ratio_prev": 2, "base": 2, "est_delta": 2,
                                                             "price": 1, "est_amount": 2})
    records = json.loads(out.to_json(orient="records", force_ascii=False))
    payload = {"filings": records, "meta": meta, "categories": [*FILER_CATEGORIES, CATEGORY_OTHER],
               "default_categories": DEFAULT_CATEGORIES}
    template = (ROOT / "large_holding_template.html").read_text(encoding="utf-8")
    return template.replace("/*__DATA__*/null", json.dumps(payload, ensure_ascii=False))


def print_summary(day: pd.DataFrame, date: dt.date) -> None:
    body = day[day["kind"] != "訂正"]
    print(f"\n■ {date:%Y-%m-%d} の大量保有報告: {len(day)}件 (新規 {(day['kind'] == '新規').sum()} / "
          f"変更 {(day['kind'] == '変更').sum()} / 訂正 {(day['kind'] == '訂正').sum()})")
    if body.empty:
        return
    by_cat = body.groupby("category").agg(件数=("docID", "size"), 増減pt計=("est_delta", "sum"),
                                          推定金額_億円=("est_amount", "sum"))
    print(by_cat.round(2).to_string())
    flow = body[body["category"].isin(DEFAULT_CATEGORIES)]
    cols = ["code", "issuer", "filer", "kind", "ratio", "est_delta", "est_amount"]
    for title, part in (("アクティビスト", body[body["category"] == "アクティビスト"]),
                        ("重要提案行為あり", body[body["proposal"]]),
                        ("新規 (5%超え)", body[body["kind"] == "新規"].sort_values("ratio", ascending=False)),
                        ("推定買い金額 上位 (アクティビスト・機関投資家)",
                         flow[flow["est_amount"] > 0].sort_values("est_amount", ascending=False)),
                        ("推定売り金額 上位 (アクティビスト・機関投資家)",
                         flow[flow["est_amount"] < 0].sort_values("est_amount"))):
        if len(part):
            print(f"\n■ {title}")
            print(part[cols].head(10).round(2).to_string(index=False))


def main() -> None:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--date", type=dt.date.fromisoformat, default=dt.date.today(), help="基準日 (YYYY-MM-DD)")
    parser.add_argument("--days", type=int, default=30, help="少なくとも集計する直近の日数 (暦日)。それより前もキャッシュがあれば含める")
    parser.add_argument("--refresh", action="store_true", help="キャッシュを使わず取り直す")
    args = parser.parse_args()

    key = api_key()
    session = requests.Session()
    # 過去に取得した日はすべて集計に含める (レポートの「全期間」はキャッシュの最古日から)
    start = args.date - dt.timedelta(days=args.days - 1)
    cached = [dt.datetime.strptime(f.stem, "%Y%m%d").date() for f in CACHE_DIR.glob("*.csv")]
    start = min([start, *(d for d in cached if d <= args.date)])
    dates = [start + dt.timedelta(days=i) for i in range((args.date - start).days + 1)]
    print(f"大量保有報告を取得中 ({dates[0]:%Y-%m-%d} 〜 {dates[-1]:%Y-%m-%d})...")
    frames = [load_day(session, d, key, args.refresh) for d in dates if d.weekday() < 5]
    df = enrich(pd.concat(frames, ignore_index=True))
    if df.empty:
        sys.exit("対象期間に大量保有報告がありません")

    day = df[df["date"] == f"{args.date:%Y-%m-%d}"]
    meta = {"asof": f"{args.date:%Y-%m-%d}", "start": f"{dates[0]:%Y-%m-%d}", "days": len(dates),
            "generated": f"{dt.datetime.now():%Y-%m-%d %H:%M}", "n": int(len(df)), "n_day": int(len(day))}

    REPORT_DIR.mkdir(exist_ok=True)
    stem = f"large_holding_{args.date:%Y%m%d}"
    day.drop(columns=["url"]).to_csv(REPORT_DIR / f"{stem}.csv", index=False, encoding="utf-8-sig")
    html_path = REPORT_DIR / f"{stem}.html"
    html_path.write_text(build_report(df, meta), encoding="utf-8")

    print_summary(day, args.date)
    print(f"\nレポート: {html_path}")


if __name__ == "__main__":
    main()
