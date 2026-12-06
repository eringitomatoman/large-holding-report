"""日本株 セクター別 株価動向・資金フロー集計ツール

JPX上場銘柄一覧で業種分類した構成銘柄の株価・出来高(Yahoo Finance)から、
33業種/17業種ごとの騰落率と資金流入・流出の代理指標を集計し、HTMLレポートとCSVを出力する。

使い方:
    .venv\\Scripts\\python sector_flow.py                  # TOPIX1000相当で集計
    .venv\\Scripts\\python sector_flow.py --universe topix500
    .venv\\Scripts\\python sector_flow.py --refresh        # 銘柄一覧・株価を取り直す
"""

import argparse
import datetime as dt
import json
import sys
from pathlib import Path

import numpy as np
import pandas as pd
import requests
import yfinance as yf

ROOT = Path(__file__).resolve().parent
DATA_DIR = ROOT / "data"
REPORT_DIR = ROOT / "reports"
JPX_URL = "https://www.jpx.co.jp/markets/statistics-equities/misc/tvdivq0000001vg2-att/data_j.xlsx"
JPX_FILE = DATA_DIR / "data_j.xlsx"

WINDOWS = {"1W": 5, "1M": 21, "3M": 63}
WINDOW_LABELS = {"1W": "1週", "1M": "1か月", "3M": "3か月"}

UNIVERSES = {
    "topix500": ["TOPIX Core30", "TOPIX Large70", "TOPIX Mid400"],
    "topix1000": ["TOPIX Core30", "TOPIX Large70", "TOPIX Mid400", "TOPIX Small 1"],
    "prime": None,  # プライム市場の内国株式すべて
}

# NEXT FUNDS TOPIX-17業種別ETF (17業種の時価総額加重リターンの参照用)
SECTOR17_ETF = {
    "食品": "1617.T", "エネルギー資源": "1618.T", "建設・資材": "1619.T",
    "素材・化学": "1620.T", "医薬品": "1621.T", "自動車・輸送機": "1622.T",
    "鉄鋼・非鉄": "1623.T", "機械": "1624.T", "電機・精密": "1625.T",
    "情報通信・サービスその他": "1626.T", "電力・ガス": "1627.T",
    "運輸・物流": "1628.T", "商社・卸売": "1629.T", "小売": "1630.T",
    "銀行": "1631.T", "金融（除く銀行）": "1632.T", "不動産": "1633.T",
}


def load_universe(universe: str, refresh: bool) -> pd.DataFrame:
    DATA_DIR.mkdir(exist_ok=True)
    stale = not JPX_FILE.exists() or (
        dt.datetime.now() - dt.datetime.fromtimestamp(JPX_FILE.stat().st_mtime)
    ).days >= 7
    if refresh or stale:
        resp = requests.get(JPX_URL, timeout=60)
        resp.raise_for_status()
        JPX_FILE.write_bytes(resp.content)

    df = pd.read_excel(JPX_FILE, dtype={"コード": str})
    df = df[df["33業種区分"] != "-"]
    if UNIVERSES[universe] is None:
        df = df[df["市場・商品区分"].str.startswith("プライム")]
    else:
        df = df[df["規模区分"].isin(UNIVERSES[universe])]
    df = df.rename(columns={"コード": "code", "銘柄名": "name",
                            "33業種区分": "sector33", "17業種区分": "sector17"})
    df["ticker"] = df["code"] + ".T"
    return df[["ticker", "code", "name", "sector33", "sector17"]].reset_index(drop=True)


def fetch_prices(tickers: list[str], refresh: bool) -> tuple[pd.DataFrame, pd.DataFrame]:
    cache = DATA_DIR / f"prices_{dt.date.today():%Y%m%d}_{len(tickers)}.pkl"
    if cache.exists() and not refresh:
        raw = pd.read_pickle(cache)
    else:
        raw = yf.download(tickers, period="1y", auto_adjust=True, progress=False, threads=True)
        raw.to_pickle(cache)
    close = raw["Close"].dropna(axis=1, how="all").ffill()
    volume = raw["Volume"].reindex(columns=close.columns).fillna(0)
    return close, volume


def aggregate(close: pd.DataFrame, volume: pd.DataFrame, groups: pd.Series) -> pd.DataFrame:
    """groups: ticker -> 業種名。業種ごとの指標を返す。"""
    value = close * volume  # 売買代金(円, 概算)
    daily_ret = close.pct_change()
    signed_value = np.sign(daily_ret).fillna(0) * value
    above_ma25 = close.iloc[-1] > close.rolling(25).mean().iloc[-1]

    by = groups.reindex(close.columns)
    rows = {"銘柄数": close.notna().iloc[-1].groupby(by).sum(),
            "25日線上比率": above_ma25.groupby(by).mean() * 100}
    for key, w in WINDOWS.items():
        ret = (close.iloc[-1] / close.iloc[-1 - w] - 1) * 100
        cur = value.iloc[-w:].sum()
        prev = value.iloc[-2 * w:-w].sum()
        flow = signed_value.iloc[-w:].sum()

        cur_s, prev_s, flow_s = cur.groupby(by).sum(), prev.groupby(by).sum(), flow.groupby(by).sum()
        rows[f"騰落率_{key}"] = ret.groupby(by).mean()
        rows[f"上昇比率_{key}"] = (ret > 0).groupby(by).mean() * 100
        rows[f"相対騰落率_{key}"] = rows[f"騰落率_{key}"] - ret.mean()
        rows[f"売買代金_{key}"] = cur_s / 1e8  # 億円
        rows[f"売買代金増減率_{key}"] = (cur_s / prev_s - 1) * 100
        rows[f"代金シェア変化_{key}"] = (cur_s / cur.sum() - prev_s / prev.sum()) * 100
        rows[f"MF比率_{key}"] = flow_s / cur_s * 100
        rows[f"MF額_{key}"] = flow_s / 1e8
    return pd.DataFrame(rows)


def etf_returns(refresh: bool) -> pd.DataFrame:
    close, _ = fetch_prices(list(SECTOR17_ETF.values()), refresh)
    inv = {v: k for k, v in SECTOR17_ETF.items()}
    out = {}
    for key, w in WINDOWS.items():
        out[f"ETF騰落率_{key}"] = (close.iloc[-1] / close.iloc[-1 - w] - 1) * 100
    return pd.DataFrame(out).rename(index=inv)


def classify(row: pd.Series, key: str) -> str:
    strong = row[f"相対騰落率_{key}"] >= 0
    share_up = row[f"代金シェア変化_{key}"] >= 0
    if strong and share_up:
        return "資金流入・主導"
    if strong:
        return "上昇も資金細る"
    if share_up:
        return "下落に売買集中"
    return "資金流出・閑散"


def build_report(s33: pd.DataFrame, s17: pd.DataFrame, meta: dict) -> str:
    def to_records(df: pd.DataFrame) -> list[dict]:
        df = df.reset_index(names="業種").replace([np.inf, -np.inf], np.nan)
        return json.loads(df.round(2).to_json(orient="records", force_ascii=False))

    payload = {"s33": to_records(s33), "s17": to_records(s17), "meta": meta,
               "windows": WINDOW_LABELS}
    template = (ROOT / "report_template.html").read_text(encoding="utf-8")
    return template.replace("/*__DATA__*/null", json.dumps(payload, ensure_ascii=False))


def print_summary(s33: pd.DataFrame) -> None:
    for key, label in WINDOW_LABELS.items():
        df = s33.sort_values(f"代金シェア変化_{key}", ascending=False)
        cols = [f"騰落率_{key}", f"代金シェア変化_{key}", f"MF比率_{key}"]
        print(f"\n■ {label}: 売買代金シェア増加 上位5業種")
        print(df[cols].head(5).round(2).to_string())
        print(f"■ {label}: 売買代金シェア減少 上位5業種")
        print(df[cols].tail(5).iloc[::-1].round(2).to_string())


def main() -> None:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--universe", choices=UNIVERSES, default="topix1000")
    parser.add_argument("--refresh", action="store_true", help="キャッシュを使わず取り直す")
    args = parser.parse_args()

    uni = load_universe(args.universe, args.refresh)
    print(f"対象銘柄: {len(uni)} ({args.universe}) 株価取得中...")
    close, volume = fetch_prices(uni["ticker"].tolist(), args.refresh)
    if len(close) < 2 * max(WINDOWS.values()) + 1:
        sys.exit("株価データの日数が不足しています")
    missing = len(uni) - close.shape[1]
    print(f"取得成功: {close.shape[1]}銘柄 (欠損 {missing}) / 最終日 {close.index[-1]:%Y-%m-%d}")

    by_ticker = uni.set_index("ticker")
    s33 = aggregate(close, volume, by_ticker["sector33"])
    s17 = aggregate(close, volume, by_ticker["sector17"]).join(etf_returns(args.refresh))
    for df in (s33, s17):
        for key in WINDOWS:
            df[f"判定_{key}"] = df.apply(classify, axis=1, key=key)

    asof = close.index[-1]
    meta = {"asof": f"{asof:%Y-%m-%d}", "generated": f"{dt.datetime.now():%Y-%m-%d %H:%M}",
            "universe": args.universe, "n": int(close.shape[1]), "missing": int(missing)}

    REPORT_DIR.mkdir(exist_ok=True)
    stem = f"sector_flow_{asof:%Y%m%d}"
    s33.round(3).to_csv(REPORT_DIR / f"{stem}_33.csv", encoding="utf-8-sig")
    s17.round(3).to_csv(REPORT_DIR / f"{stem}_17.csv", encoding="utf-8-sig")
    html_path = REPORT_DIR / f"{stem}.html"
    html_path.write_text(build_report(s33, s17, meta), encoding="utf-8")

    print_summary(s33)
    print(f"\nレポート: {html_path}")


if __name__ == "__main__":
    main()
