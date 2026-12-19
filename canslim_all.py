import datetime
import glob
import io
import json
import math
import os
import shutil
import sys
import time
import urllib.request
import urllib.error

import numpy as np
import openpyxl
import pandas as pd
import yfinance as yf
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as CL

# ===================== 設定 =====================
FILE_PATTERN = "NASDAQ100_Earnings_Dashboard*.xlsx"   # フォルダ内で最も新しいファイルを使う
SHEET = "全市場CANSLIM"            # スクリプトが毎回作り直すシート
SOURCE_SHEET = "銘柄別詳細"         # ダッシュボードの銘柄（B列=銘柄、6〜30行目）。必ず判定に含めます
WATCH_SHEET = "CANSLIM監視銘柄"     # 監視銘柄（A列、5行目〜）。必ず判定に含めます
MARKET_SYMBOL = "^NDX"
VIX_SYMBOL = "^VIX"
SMA_DAYS, BUFFER = 200, 0.035      # 市場判断（M）: エントリーサインと同じ

CACHE_DIR = "cache"
BACKUP_DIR = "backup"
FONT = "Meiryo"
PERIOD = "2y"
KEEP_ROWS = 530                    # 保存する営業日数
BATCH = 400                        # 株価の一括取得の1回あたり銘柄数

# --- 手順1: 全銘柄の足切り（株価・出来高だけで判定） ---
MIN_PRICE = 10.0                   # 株価がこれ以上
MIN_DOLLAR_VOL = 10_000_000        # 50日平均の売買代金（ドル）がこれ以上
S1_NEAR = 0.85                     # 52週高値の85%以上
RS_PCT = 80                        # RS順位（流動性のある全銘柄の中で）80以上＝上位20%以内（O'Neilの基準）
MAX_STAGE2 = 300                   # 手順2に進める最大銘柄数（RS順）

# --- CAN SLIM ---
C_MIN = 0.25                       # C: 直近四半期EPSの前年同期比
A_MIN = 0.25                       # A: 年間EPSの年平均成長率
N_NEAR = 0.95                      # N: 52週高値の95%以上
S_MIN = 1.0                        # S: 50日の上昇日出来高÷下落日出来高
I_MIN = 0.20                       # I: 機関投資家の保有率がこれ以上（少なすぎ＝大口が買っていない）
I_MAX = 0.90                       # I: これ以下（多すぎ＝買い手が残っていない）。無料データは保有率の水準のみで、増減は見られません
FUND_TTL_DAYS = 7                  # 決算データを再取得するまでの日数
def _load_ua():
    """SECに送る名乗り。環境変数 SEC_USER_AGENT、なければ同じフォルダの sec_user_agent.txt から読む（メールアドレスをコードに書かないため）。"""
    v = os.environ.get("SEC_USER_AGENT", "").strip()
    if not v and os.path.exists("sec_user_agent.txt"):
        with open("sec_user_agent.txt", "r", encoding="utf-8") as f:
            v = f.read().strip()
    return v or "CANSLIM-Screen personal-use (no-contact)"


SEC_USER_AGENT = _load_ua()
FUND_VERSION = 3                   # 決算データの形式が変わったら上げる（古い保存分は使わない）

# --- ベース・指値・損切り（水平ラインだけを使う） ---
BASE_DAYS = 60                     # ベースの期間（営業日）
BREAK_LOOKBACK = 10                # ブレイク後、この営業日数以内なら「ブレイク日」を探して水準を固定する
NEAR_PIVOT = 0.97                  # ブレイク水準の97%以上なら「ブレイク直前」
ENTRY_OFFSET = 0.001               # 買い指値＝ブレイク水準の+0.1%
CHASE_MAX = 0.05                   # ブレイク水準から+5%を超えたら追わない
VOL_BREAK = 1.4                    # ブレイク日の出来高が50日平均の1.4倍以上なら「出来高OK」
MAX_STOP = 0.08                    # 損切り幅の上限（買い指値から-8%）
SWING_DAYS = 15                    # 損切りに使う直近の水平サポート（直近N日の安値）
TIGHT_RATIO = 0.40                 # 直近10日の値幅がベース全体の40%以下なら「収縮」
MAX_DEPTH = 0.35                   # ベースの深さがこれ以下ならOK
RISK_USD = 100                     # 1銘柄で許容する最大損失（ドル）。株数の目安に使います
RSI_HOT = 70                       # RSIがこの値以上なら「過熱」


# ===================== 共通 =====================
def find_excel():
    files = [f for f in glob.glob(FILE_PATTERN) if not os.path.basename(f).startswith("~$")]
    if not files:
        print(f"{FILE_PATTERN} が見つかりません。bat と同じフォルダに置いてください。")
        sys.exit(1)
    return max(files, key=os.path.getmtime)


def num(v):
    try:
        if v is None or (isinstance(v, float) and np.isnan(v)):
            return None
        return float(v)
    except (TypeError, ValueError):
        return None


def must_include(wb):
    out = []
    if SOURCE_SHEET in wb.sheetnames:
        ws = wb[SOURCE_SHEET]
        for r in range(6, 31):
            t = ws.cell(r, 2).value
            if t and str(t).strip() != "SpaceX":
                out.append(str(t).strip().upper())
    if WATCH_SHEET in wb.sheetnames:
        ws = wb[WATCH_SHEET]
        for r in range(5, ws.max_row + 1):
            t = ws.cell(r, 1).value
            if t and str(t).strip():
                out.append(str(t).strip().upper())
    return list(dict.fromkeys(out))


# ===================== 銘柄リスト（米国全市場） =====================
NASDAQ_URL = "https://www.nasdaqtrader.com/dynamic/SymDir/nasdaqlisted.txt"
OTHER_URL = "https://www.nasdaqtrader.com/dynamic/SymDir/otherlisted.txt"
BAD_WORDS = (" warrant", " right", " unit", "preferred", "depositary", "notes due", " note ", "acquisition corp",
             "acquisition co", " spac", "trust preferred", "subordinated", "% ")


def _read_pipe(url):
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    txt = urllib.request.urlopen(req, timeout=30).read().decode("utf-8", errors="ignore")
    df = pd.read_csv(io.StringIO(txt), sep="|", dtype=str)
    return df[~df.iloc[:, 0].str.startswith("File Creation Time", na=False)].copy()


def fetch_universe():
    path = os.path.join(CACHE_DIR, "universe.csv")
    try:
        a = _read_pipe(NASDAQ_URL)
        a = a[(a["Test Issue"] == "N") & (a["ETF"] == "N") & (a["Financial Status"] == "N")]
        a = a.rename(columns={"Symbol": "sym", "Security Name": "name"})[["sym", "name"]]
        b = _read_pipe(OTHER_URL)
        b = b[(b["Test Issue"] == "N") & (b["ETF"] == "N")]
        b = b.rename(columns={"ACT Symbol": "sym", "Security Name": "name"})[["sym", "name"]]
        df = pd.concat([a, b], ignore_index=True).dropna()
        df = df[~df["sym"].str.contains(r"\$|\^|/", regex=True)]
        low = " " + df["name"].str.lower() + " "
        for w in BAD_WORDS:
            df = df[~low.loc[df.index].str.contains(w, regex=False)]
            low = low.loc[df.index]
        df["sym"] = df["sym"].str.replace(".", "-", regex=False).str.strip().str.upper()
        df = df.drop_duplicates("sym")
        os.makedirs(CACHE_DIR, exist_ok=True)
        df.to_csv(path, index=False)
        print(f"銘柄リストを取得しました（{len(df)}銘柄）")
    except Exception as e:
        if os.path.exists(path):
            print(f"銘柄リストを取得できないため、前回の保存分を使います（{e}）")
            df = pd.read_csv(path, dtype=str)
        else:
            print(f"銘柄リストを取得できませんでした: {e}")
            sys.exit(1)
    return df["sym"].tolist(), dict(zip(df["sym"], df["name"]))


# ===================== 株価の保存と差分更新 =====================
FIELDS = ["Close", "High", "Low", "Volume"]


def _norm_index(df):
    idx = pd.to_datetime(df.index)
    if idx.tz is not None:
        idx = idx.tz_localize(None)
    df.index = pd.DatetimeIndex(idx.normalize())
    return df


def download(tickers, **kw):
    frames = {f: [] for f in FIELDS}
    n = len(tickers)
    for i in range(0, n, BATCH):
        chunk = tickers[i:i + BATCH]
        print(f"  株価取得 {min(i + BATCH, n)}/{n}")
        try:
            raw = yf.download(chunk, interval="1d", auto_adjust=False, progress=False, threads=True,
                              group_by="column", **kw)
        except Exception as e:
            print(f"  取得失敗（スキップ）: {e}")
            continue
        if raw is None or raw.empty:
            continue
        if not isinstance(raw.columns, pd.MultiIndex):
            raw.columns = pd.MultiIndex.from_product([raw.columns, chunk[:1]])
        for f in FIELDS:
            if f in raw.columns.get_level_values(0):
                frames[f].append(_norm_index(raw[f].copy()))
    return {f: (pd.concat(frames[f], axis=1) if frames[f] else pd.DataFrame()) for f in FIELDS}


def update_prices(tickers):
    path = os.path.join(CACHE_DIR, "prices.pkl")
    os.makedirs(CACHE_DIR, exist_ok=True)
    cache = None
    if os.path.exists(path):
        try:
            cache = pd.read_pickle(path)
        except Exception:
            cache = None
    if cache is None or cache["Close"].empty:
        print("初回のため、全期間（2年分）を取得します。時間がかかります…")
        data = download(tickers, period=PERIOD)
    else:
        old_cols = set(cache["Close"].columns)
        last = cache["Close"].index.max()
        start = (last - pd.Timedelta(days=7)).strftime("%Y-%m-%d")
        inc = [t for t in tickers if t in old_cols]
        new = [t for t in tickers if t not in old_cols]
        print(f"保存済みの株価に、{start}以降の差分を追加します（既存{len(inc)}銘柄、新規{len(new)}銘柄）")
        fresh = download(inc, start=start)
        full = download(new, period=PERIOD) if new else {f: pd.DataFrame() for f in FIELDS}
        data = {}
        for f in FIELDS:
            old = cache[f][[c for c in cache[f].columns if c in set(tickers)]]
            upd = fresh[f].combine_first(old) if not fresh[f].empty else old
            if not full[f].empty:
                upd = upd.join(full[f], how="outer")
            data[f] = upd.sort_index()
    for f in FIELDS:
        data[f] = data[f].sort_index().tail(KEEP_ROWS)
    # 長く更新のない銘柄（上場廃止など）を削除
    if not data["Close"].empty:
        latest = data["Close"].index.max()
        lastvalid = data["Close"].apply(lambda s: s.last_valid_index())
        stale = [c for c in data["Close"].columns if pd.isna(lastvalid[c]) or (latest - lastvalid[c]).days > 30]
        for f in FIELDS:
            data[f] = data[f].drop(columns=stale, errors="ignore")
    pd.to_pickle(data, path)
    return data


# ===================== 市場（M） =====================
def market_state(close):
    sma = close.rolling(SMA_DAYS).mean()
    up, lo = sma * (1 + BUFFER), sma * (1 - BUFFER)
    pos = 0
    for i in range(len(close)):
        if np.isnan(up.iloc[i]):
            continue
        if close.iloc[i] > up.iloc[i]:
            pos = 1
        elif close.iloc[i] < lo.iloc[i]:
            pos = 0
    return pos, float(close.iloc[-1]), float(sma.iloc[-1]), float(up.iloc[-1]), float(lo.iloc[-1])


# ===================== 手順1: 全銘柄の足切り =====================
def weighted_perf_df(close):
    c = close.ffill(limit=5)
    if len(c) < 253:
        return pd.Series(dtype=float)
    p = lambda a, b: c.iloc[-1 - a] / c.iloc[-1 - b] - 1
    return 0.4 * p(0, 63) + 0.2 * p(63, 126) + 0.2 * p(126, 189) + 0.2 * p(189, 252)


def stage1(data, ndx_rs, must):
    close = data["Close"].ffill(limit=5)
    high, vol = data["High"], data["Volume"]
    px = close.iloc[-1]
    h52 = high.tail(252).max()
    near = px / h52
    dv50 = (data["Close"] * vol).tail(50).mean()
    perf = weighted_perf_df(data["Close"])
    liquid = (px >= MIN_PRICE) & (dv50 >= MIN_DOLLAR_VOL) & px.notna()
    pool = perf[liquid.reindex(perf.index).fillna(False)].dropna()
    rs_pct = pool.rank(pct=True) * 100
    rs_pct = rs_pct.reindex(perf.index)
    ok = liquid & (near >= S1_NEAR)
    ok = ok & (rs_pct.reindex(ok.index) >= RS_PCT) & (perf.reindex(ok.index) > ndx_rs)
    cand = ok[ok].index.tolist()
    cand.sort(key=lambda t: -rs_pct[t])
    cand = cand[:MAX_STAGE2]
    extra = [t for t in must if t in close.columns and t not in cand]
    return cand + extra, rs_pct, perf, len(pool)


# ===================== 手順2: 決算データ（C・A）とキャッシュ =====================
def row_values(df, names):
    if df is None or df.empty:
        return None
    for n in names:
        if n in df.index:
            s = df.loc[n].dropna()
            if len(s):
                return s.sort_index(ascending=False)
    return None


def eps_series(df):
    """決算表からEPSの系列（新しい順）を返す。EPSの行がなければ 純利益÷株数 で代用。"""
    s = row_values(df, ["Diluted EPS", "Basic EPS", "DilutedEPS", "BasicEPS"])
    if s is not None:
        return s
    ni = row_values(df, ["Net Income Common Stockholders", "Net Income", "NetIncome"])
    sh = row_values(df, ["Diluted Average Shares", "Basic Average Shares", "Ordinary Shares Number"])
    if ni is not None and sh is not None:
        both = pd.concat([ni, sh], axis=1, join="inner").dropna()
        both = both[both.iloc[:, 1] > 0]
        if len(both):
            return (both.iloc[:, 0] / both.iloc[:, 1]).sort_index(ascending=False)
    return None


ERRORS = []


def note_error(where, e):
    msg = f"{where}: {type(e).__name__}: {str(e)[:120]}"
    if msg not in ERRORS and len(ERRORS) < 5:
        ERRORS.append(msg)


def _first_df(tk, attrs):
    """いくつかの取得方法を順に試して、最初に中身のある表を返す。"""
    for a in attrs:
        try:
            v = a(tk)
            if v is not None and not v.empty:
                return v
        except Exception as e:
            note_error("Yahoo決算表", e)
            continue
    return None


# ---- SEC（EDGAR）から通年EPSを取る予備ルート（Yahooで取れないとき用） ----
_SEC_MAP = {}


def _sec_get(url):
    req = urllib.request.Request(url, headers={"User-Agent": SEC_USER_AGENT, "Accept-Encoding": "identity"})
    return json.loads(urllib.request.urlopen(req, timeout=30).read().decode("utf-8"))


def sec_cik(sym):
    global _SEC_MAP
    if not _SEC_MAP:
        path = os.path.join(CACHE_DIR, "sec_tickers.json")
        data = None
        if os.path.exists(path):
            try:
                with open(path, "r", encoding="utf-8") as f:
                    data = json.load(f)
            except Exception:
                data = None
        if data is None:
            data = _sec_get("https://www.sec.gov/files/company_tickers.json")
            os.makedirs(CACHE_DIR, exist_ok=True)
            with open(path, "w", encoding="utf-8") as f:
                json.dump(data, f)
        _SEC_MAP = {v["ticker"].upper().replace(".", "-"): int(v["cik_str"]) for v in data.values()}
    return _SEC_MAP.get(sym.upper())


def sec_annual_eps(sym):
    """SECの10-Kから通年EPS（新しい順のSeries）を返す。取れなければNone。"""
    try:
        cik = sec_cik(sym)
        if cik is None:
            return None
        facts = _sec_get(f"https://data.sec.gov/api/xbrl/companyfacts/CIK{cik:010d}.json")
        time.sleep(0.12)                      # SECの制限（毎秒10件）を守る
        for taxo, tag in (("us-gaap", "EarningsPerShareDiluted"), ("us-gaap", "EarningsPerShareBasic"),
                          ("ifrs-full", "DilutedEarningsLossPerShare"), ("ifrs-full", "BasicEarningsLossPerShare")):
            items = facts.get("facts", {}).get(taxo, {}).get(tag, {}).get("units", {}).get("USD/shares", [])
            best = {}
            for it in items:
                if it.get("form") not in ("10-K", "10-K/A", "20-F", "20-F/A", "40-F") or not it.get("start"):
                    continue
                if it.get("fp") not in (None, "FY"):
                    continue
                dur = (pd.Timestamp(it["end"]) - pd.Timestamp(it["start"])).days
                if not 340 <= dur <= 380:
                    continue
                cur = best.get(it["end"])
                if cur is None or it.get("filed", "") > cur.get("filed", ""):
                    best[it["end"]] = it
            if len(best) >= 2:
                ser = pd.Series({pd.Timestamp(k): float(v["val"]) for k, v in best.items()})
                return ser.sort_index(ascending=False)
    except Exception as e:
        note_error("SEC通年EPS", e)
    return None


def quarterly_eps_growth(t):
    cur = prev = None
    try:
        ed = t.get_earnings_dates(limit=12)
        if ed is not None and not ed.empty and "Reported EPS" in ed.columns:
            rep = ed["Reported EPS"].dropna().sort_index(ascending=False)
            if len(rep) >= 5:
                cur, prev = float(rep.iloc[0]), float(rep.iloc[4])
    except Exception:
        pass
    if cur is None:
        try:
            q = _first_df(t, [lambda x: x.quarterly_income_stmt, lambda x: x.get_income_stmt(freq="quarterly"),
                              lambda x: x.quarterly_financials])
            s = eps_series(q)
            if s is not None and len(s) >= 5:
                cur, prev = float(s.iloc[0]), float(s.iloc[4])
        except Exception:
            pass
    if cur is None:
        return None
    if prev > 0:
        return cur / prev - 1
    return "turn" if cur > 0 else None


def quarterly_sales_growth(t):
    try:
        q = _first_df(t, [lambda x: x.quarterly_income_stmt, lambda x: x.get_income_stmt(freq="quarterly"),
                          lambda x: x.quarterly_financials])
        s = row_values(q, ["Total Revenue", "Operating Revenue", "TotalRevenue"])
        if s is not None and len(s) >= 5 and float(s.iloc[4]) > 0:
            return float(s.iloc[0]) / float(s.iloc[4]) - 1
    except Exception:
        pass
    return None


def cagr_from_series(s):
    """EPS系列（新しい順）から年平均成長率。黒字→黒字のときだけ数値、赤字→黒字は'turn'、それ以外は-1。"""
    if s is None or len(s) < 2:
        return None
    n = min(len(s), 4) - 1
    e0, e1 = float(s.iloc[0]), float(s.iloc[n])
    if e1 > 0 and e0 > 0:
        return (e0 / e1) ** (1 / n) - 1
    if e0 > 0 >= e1:
        return "turn"
    return -1.0


def annual_eps_cagr(t, sym=None):
    """通年EPSの年平均成長率。まずYahoo、だめならSEC。取得できた年数（最大4年）で計算。"""
    try:
        a = _first_df(t, [lambda x: x.income_stmt, lambda x: x.get_income_stmt(freq="yearly"),
                          lambda x: x.financials])
        r = cagr_from_series(eps_series(a))
        if r is not None:
            return r
    except Exception as e:
        note_error("通年EPS", e)
    if sym:
        return cagr_from_series(sec_annual_eps(sym))
    return None


def load_fund():
    path = os.path.join(CACHE_DIR, "fundamentals.json")
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return {}


def save_fund(cache):
    os.makedirs(CACHE_DIR, exist_ok=True)
    with open(os.path.join(CACHE_DIR, "fundamentals.json"), "w", encoding="utf-8") as f:
        json.dump(cache, f, ensure_ascii=False)


def get_fund(sym, cache, names):
    today = datetime.date.today()
    rec = cache.get(sym)
    if rec and rec.get("v") == FUND_VERSION:
        try:
            if (today - datetime.date.fromisoformat(rec["date"])).days <= FUND_TTL_DAYS:
                return rec["d"], False
        except Exception:
            pass
    tk = yf.Ticker(sym)
    d = None
    for attempt in range(2):
        try:
            info = tk.info or {}
        except Exception:
            info = {}
        d = dict(c=quarterly_eps_growth(tk), s=quarterly_sales_growth(tk), a=annual_eps_cagr(tk, sym),
                 inst=num(info.get("heldPercentInstitutions")),
                 name=info.get("shortName") or info.get("longName") or names.get(sym) or sym,
                 sector=info.get("sector") or "-")
        if d["c"] is not None or d["a"] is not None:
            break
        time.sleep(1.5)
    if d["c"] is not None or d["a"] is not None:     # 取得に失敗した結果は保存しない（次回やり直す）
        cache[sym] = {"date": today.isoformat(), "v": FUND_VERSION, "d": d}
    return d, True


# ===================== 個別銘柄の分析（水平ラインだけを使う） =====================
def calc_cmf(d, n=20):
    rng = (d["h"] - d["l"]).replace(0, np.nan)
    mfv = ((d["c"] - d["l"]) - (d["h"] - d["c"])) / rng * d["v"]
    tot = d["v"].tail(n).sum()
    return float(mfv.tail(n).sum() / tot) if tot > 0 else None


def calc_rsi(c, n=14):
    dlt = c.diff()
    up = dlt.clip(lower=0).ewm(alpha=1 / n, adjust=False).mean()
    dn = (-dlt.clip(upper=0)).ewm(alpha=1 / n, adjust=False).mean()
    if dn.iloc[-1] == 0:
        return 100.0
    return float(100 - 100 / (1 + up.iloc[-1] / dn.iloc[-1]))


def find_pivot(d):
    """ブレイク水準を決める。戻り値は (水準, ブレイク日の位置)。
    水準は「ブレイク日より前のBASE_DAYS営業日の高値」。ブレイク後も水準は動かさない（上に逃がさない）。
    ブレイクとは、終値がその水準を上回ったこと。直近BREAK_LOOKBACK営業日以内で、
    その後も終値が水準を上回り続け、今の株価がまだ水準の+CHASE_MAX以内（追いかけ上限の中）にある
    一番古いブレイク日を使う。水準から+CHASE_MAXを超えて離れたブレイクは、次のベースの水準に切り替える。
    どのブレイクも+CHASE_MAXを超えて離れている場合は、一番古いブレイクの水準を使う（「上がりすぎ」になる）。
    ブレイクがなければ今日を除く直前の高値。"""
    n = len(d)
    px = float(d["c"].iloc[-1])
    held = []
    for k in range(BREAK_LOOKBACK, -1, -1):          # k=0は今日。古い日から順に調べる
        idx = n - 1 - k
        if idx < BASE_DAYS:
            continue
        p = float(d["h"].iloc[idx - BASE_DAYS:idx].max())
        if bool((d["c"].iloc[idx:] > p).all()):
            held.append((p, idx))
            if px <= p * (1 + CHASE_MAX):
                return p, idx
    if held:
        return held[0]
    idx = n - 1
    return float(d["h"].iloc[idx - BASE_DAYS:idx].max()), idx


def analyze_price(d):
    """d: 列 h,l,c,v の日足（欠損なし）。出来高・ベース・指値・損切りを計算。"""
    px = float(d["c"].iloc[-1])
    h52 = float(d["h"].tail(252).max())
    d51 = d.tail(51)
    chg = d51["c"].diff()
    upv, dnv = d51.loc[chg > 0, "v"].sum(), d51.loc[chg < 0, "v"].sum()
    ud = float(upv / dnv) if dnv > 0 else None
    avg50 = d51["v"].iloc[:-1].mean()
    vratio = float(d51["v"].iloc[-1] / avg50) if len(d51) > 10 and avg50 > 0 else None

    prev = d.iloc[:-1]
    pivot, bi = find_pivot(d)                        # bi＝ブレイク日（ブレイク前なら今日）の位置
    win = d.iloc[bi - BASE_DAYS:bi]                  # ブレイク日より前のベース
    base_low = float(win["l"].min())
    depth = 1 - base_low / pivot if pivot > 0 else None
    rng_all = pivot - base_low
    last10 = d.iloc[bi - 10:bi]
    tight_ratio = float((last10["h"].max() - last10["l"].min()) / rng_all) if rng_all > 0 else None
    tight = tight_ratio is not None and tight_ratio <= TIGHT_RATIO
    base_ok = depth is not None and depth <= MAX_DEPTH
    # ブレイク日の出来高（直前50日平均比）。ブレイク日が今日なら今日の出来高
    avg_b = d["v"].iloc[max(0, bi - 50):bi].mean() if bi >= 10 else None
    vratio_b = float(d["v"].iloc[bi] / avg_b) if avg_b and avg_b > 0 else None

    entry = round(pivot * (1 + ENTRY_OFFSET), 2)
    chase = round(pivot * (1 + CHASE_MAX), 2)
    swing = float(prev.tail(SWING_DAYS)["l"].min())
    stop = round(max(swing * 0.995, entry * (1 - MAX_STOP)), 2)
    loss = stop / entry - 1
    risk = entry - stop
    shares = int(math.floor(RISK_USD / risk)) if risk > 0 else None

    if px > chase:
        status = "上がりすぎ"
    elif px > pivot:
        status = "ブレイク（出来高OK）" if (vratio_b is not None and vratio_b >= VOL_BREAK) else "ブレイク（出来高不足）"
    elif px >= pivot * NEAR_PIVOT:
        status = "ブレイク直前"
    else:
        status = "ベース形成中"
    cmf = calc_cmf(d)
    rsi = calc_rsi(d["c"]) if len(d) > 30 else None
    dvol = float((d["c"] * d["v"]).tail(50).mean())
    return dict(px=px, near=px / h52, ud=ud, vratio=vratio, vratio_b=vratio_b, pivot=pivot, to_pivot=pivot / px - 1, depth=depth,
                tight=tight, base_ok=base_ok, entry=entry, chase=chase, stop=stop, loss=loss, shares=shares,
                status=status, cmf=cmf, rsi=rsi, dvol=dvol)


def judge(x, f, rs_pct, raw_rs, ndx_rs, m_ok):
    c_g = f.get("c")
    C = c_g == "turn" or (isinstance(c_g, (int, float)) and c_g >= C_MIN)
    a_g = f.get("a")
    A = a_g == "turn" or (isinstance(a_g, (int, float)) and a_g >= A_MIN)
    N = x["near"] >= N_NEAR
    S = x["ud"] is not None and x["ud"] >= S_MIN
    L = rs_pct is not None and rs_pct >= RS_PCT and raw_rs is not None and ndx_rs is not None and raw_rs > ndx_rs
    inst = f.get("inst")
    I = inst is not None and I_MIN <= inst <= I_MAX      # 参考表示のみ（スコア・判定には入れない）
    cansl = sum([C, A, N, S, L])                         # 判定に使うのは C・A・N・S・L
    score = cansl + (1 if m_ok else 0)                   # スコアはMを入れた6点満点
    hot = x["rsi"] is not None and x["rsi"] >= RSI_HOT
    if cansl == 5:
        if not m_ok:
            overall = "候補（市場が弱い）"
        elif x["status"] == "上がりすぎ":
            overall = "追わない（押し目の指値待ち）"
        elif x["status"] in ("ブレイク直前", "ブレイク（出来高OK）"):
            overall = "◎ 買い可（指値）"
        elif x["status"] == "ブレイク（出来高不足）":
            overall = "△ 出来高不足"
        else:
            overall = "○ ベース待ち"
    elif cansl == 4:
        overall = "監視"
    else:
        overall = "見送り"
    return dict(C=C, A=A, N=N, S=S, L=L, I=I, M=m_ok, score=score, cansl=cansl, hot=hot, overall=overall)


ORDER = {"◎ 買い可（指値）": 0, "△ 出来高不足": 1, "○ ベース待ち": 2, "追わない（押し目の指値待ち）": 3,
         "候補（市場が弱い）": 4, "監視": 5, "見送り": 6}


# ===================== メイン =====================
def run_screen(must):
    """全市場のスクリーニング本体。結果を辞書で返す（Excelにもウェブにも使う）。失敗時はNone。"""
    t0 = time.time()
    syms, names = fetch_universe()
    tickers = list(dict.fromkeys(syms + must + [MARKET_SYMBOL, VIX_SYMBOL]))
    data = update_prices(tickers)
    close = data["Close"]
    print(f"株価の準備完了（{close.shape[1]}銘柄、{time.time() - t0:.0f}秒）")

    if MARKET_SYMBOL not in close.columns or close[MARKET_SYMBOL].dropna().shape[0] < SMA_DAYS + 5:
        print("NASDAQ100のデータが足りないため、中止します。")
        return None
    ndx = close[MARKET_SYMBOL].dropna()
    pos, n_close, n_sma, n_up, n_lo = market_state(ndx)
    m_ok = pos == 1
    m_text = "上昇トレンド（買い保有中）" if m_ok else "待ち（買いサインなし）"
    ndx_rs = float(weighted_perf_df(ndx.to_frame("x")).iloc[0]) if len(ndx) >= 253 else None
    vix_now = vix_chg = None
    if VIX_SYMBOL in close.columns and close[VIX_SYMBOL].dropna().shape[0] > 6:
        v = close[VIX_SYMBOL].dropna()
        vix_now, vix_chg = float(v.iloc[-1]), float(v.iloc[-1] - v.iloc[-6])

    data_eq = {f: data[f].drop(columns=[MARKET_SYMBOL, VIX_SYMBOL], errors="ignore") for f in FIELDS}
    cands, rs_pct, perf, pool_n = stage1(data_eq, ndx_rs if ndx_rs is not None else -9, must)
    print(f"手順1: 流動性のある{pool_n}銘柄 → 足切りを通過 {len(cands)}銘柄")

    fund = load_fund()
    rows = []
    fetched = 0
    for i, t in enumerate(cands, 1):
        try:
            d = pd.DataFrame({"h": data_eq["High"][t], "l": data_eq["Low"][t], "c": data_eq["Close"][t],
                              "v": data_eq["Volume"][t]}).dropna()
            if len(d) < BASE_DAYS + 20:
                continue
            x = analyze_price(d)
            f, was_fetched = get_fund(t, fund, names)
            if was_fetched:
                fetched += 1
                time.sleep(0.25)
                if fetched % 25 == 0:
                    save_fund(fund)
            raw = num(perf.get(t))
            rp = num(rs_pct.get(t))
            j = judge(x, f, rp, raw, ndx_rs, m_ok)
            rows.append(dict(t=t, f=f, x=x, j=j, rs=rp, must=t in must))
        except Exception as e:
            print(f"  {t}: スキップ（{e}）")
        if i % 25 == 0:
            print(f"  手順2 {i}/{len(cands)}")
    save_fund(fund)
    rows.sort(key=lambda r: (ORDER[r["j"]["overall"]], -r["j"]["cansl"], -(r["rs"] if r["rs"] is not None else -1)))
    miss_a = sum(1 for r in rows if r["f"].get("a") is None)
    miss_c = sum(1 for r in rows if r["f"].get("c") is None)
    print(f"決算データを取得できなかった銘柄（「?」）: C {miss_c}件 / A {miss_a}件（全{len(rows)}件）")
    for e in ERRORS:
        print("  取得エラーの例:", e)
    return dict(rows=rows, m_ok=m_ok, m_text=m_text, n_close=n_close, n_sma=n_sma, n_up=n_up, n_lo=n_lo,
                vix_now=vix_now, vix_chg=vix_chg, pool_n=pool_n, n_pass=len(cands),
                last_date=str(close.index.max().date()), secs=time.time() - t0)


def main():
    excel_file = find_excel()
    print(f"使用ファイル: {excel_file}")
    wb = openpyxl.load_workbook(excel_file)
    must = must_include(wb)
    res = run_screen(must)
    if res is None:
        return
    rows = res["rows"]

    os.makedirs(BACKUP_DIR, exist_ok=True)
    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    shutil.copy2(excel_file, os.path.join(BACKUP_DIR, f"{stamp}_{os.path.basename(excel_file)}"))
    wb = openpyxl.load_workbook(excel_file)
    if SHEET in wb.sheetnames:
        del wb[SHEET]
    ws = wb.create_sheet(SHEET)
    write_sheet(ws, rows, res["m_ok"], res["m_text"], res["n_close"], res["n_sma"], res["n_up"], res["n_lo"],
                res["vix_now"], res["vix_chg"], res["pool_n"], res["n_pass"])
    try:
        wb.save(excel_file)
    except PermissionError:
        print("保存できません。Excelでファイルを開いたままなら閉じてから、もう一度実行してください。")
        sys.exit(1)
    counts = {}
    for r in rows:
        counts[r["j"]["overall"]] = counts.get(r["j"]["overall"], 0) + 1
    print(f"完了しました！「{SHEET}」シートを確認してください。（{res['secs']:.0f}秒）")
    print(f"市場（M）: {res['m_text']}　総合判定の内訳: {counts}")


def write_sheet(ws, rows, m_ok, m_text, n_close, n_sma, n_up, n_lo, vix_now, vix_chg, pool_n, n_pass):
    bold, base = Font(name=FONT, bold=True), Font(name=FONT)
    ws["A1"] = "全市場 CAN SLIM スクリーニング（米国全銘柄 → 絞り込み）"
    ws["A1"].font = Font(name=FONT, bold=True, size=14)
    ws["A2"] = (f"更新: {datetime.datetime.now():%Y/%m/%d %H:%M}　流動性のある{pool_n}銘柄から足切り通過{n_pass}銘柄を判定。"
                "条件は目安です。発注前に必ずチャートで確認してください。")
    ws["A2"].font = Font(name=FONT, size=9, color="FF595959")
    if not m_ok:
        ws["A3"] = "※市場が「待ち」のため、スコアが高くても新規の買いは控える局面です（CAN SLIMのM）。"
        ws["A3"].font = Font(name=FONT, bold=True, color="FFC00000")
    ws["A4"] = "M（市場の方向）"
    ws["A4"].font = bold
    ws["B4"] = m_text
    ws["B4"].font = Font(name=FONT, bold=True, color="FFFFFFFF")
    ws["B4"].fill = PatternFill("solid", fgColor="FF00712D" if m_ok else "FF757575")
    ws.merge_cells("B4:D4")
    ws["E4"] = f"NASDAQ100 {n_close:,.0f} / SMA{SMA_DAYS} {n_sma:,.0f} / 買いライン {n_up:,.0f} / 売りライン {n_lo:,.0f}"
    ws["E4"].font = Font(name=FONT, size=9, color="FF595959")
    ws["A5"] = "市場の心理（VIX）"
    ws["A5"].font = bold
    ws["B5"] = f"VIX {vix_now:.1f}（5日前比 {vix_chg:+.1f}）" if vix_now is not None else "取得できませんでした"
    ws["B5"].font = base
    counts = {}
    for r in rows:
        counts[r["j"]["overall"]] = counts.get(r["j"]["overall"], 0) + 1
    ws["A6"] = "総合判定の内訳"
    ws["A6"].font = bold
    ws["B6"] = "　".join(f"{k} {counts[k]}" for k in ORDER if k in counts)
    ws["B6"].font = base

    heads = ["銘柄", "社名", "セクター", "現在値", "C", "A", "N", "S", "L", "I(参考)", "M", "スコア(6点満点)", "RS順位", "状態",
             "ブレイク水準(60日高値)", "水準まで", "ベースの深さ", "収縮", "買い指値", "追いかけ上限", "損切り(水平サポート)",
             "損切り幅", f"株数の目安(損失${RISK_USD})", "総合",
             "四半期EPS前年比", "売上前年比(参考)", "年間EPS成長(年率)", "52週高値比", "出来高U/D比(50日)",
             "直近出来高(50日平均比)", "CMF(20日)", "RSI(14)", "平均売買代金(百万$)", "機関投資家保有率", "監視銘柄"]
    n_main = heads.index("総合") + 1
    hr = 8
    for j, h in enumerate(heads, 1):
        c = ws.cell(hr, j, h)
        c.font = Font(name=FONT, bold=True, color="FFFFFFFF")
        c.fill = PatternFill("solid", fgColor="FF2C3E50" if j <= n_main else "FF4A6572")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[hr].height = 46
    col_of = {h: i for i, h in enumerate(heads, 1)}
    L_ = lambda name: CL(col_of[name])

    def put(r, name, v, nf=None, left=False):
        c = ws.cell(r, col_of[name], v if v is not None else "-")
        c.font = base
        if nf and v is not None:
            c.number_format = nf
        c.alignment = Alignment(horizontal="left" if left else "center")
        return c

    for k, rw in enumerate(rows):
        r = hr + 1 + k
        x, f, j = rw["x"], rw["f"], rw["j"]
        put(r, "銘柄", rw["t"]).font = bold
        put(r, "社名", f.get("name"), left=True)
        put(r, "セクター", f.get("sector"), left=True)
        put(r, "現在値", x["px"], "#,##0.00")
        for key in "CANSLIM":
            name = "I(参考)" if key == "I" else key
            miss = ((key == "C" and f.get("c") is None) or (key == "A" and f.get("a") is None)
                    or (key == "I" and f.get("inst") is None))
            put(r, name, "?" if miss else ("○" if j[key] else "×"))
        put(r, "スコア(6点満点)", j["score"], "0").font = bold
        put(r, "RS順位", rw["rs"], "0")
        put(r, "状態", x["status"]).font = bold
        put(r, "ブレイク水準(60日高値)", x["pivot"], "#,##0.00")
        put(r, "水準まで", x["to_pivot"], "+0.0%;-0.0%;0.0%")
        put(r, "ベースの深さ", x["depth"], "0%")
        put(r, "収縮", "○" if x["tight"] else "×")
        put(r, "買い指値", x["entry"], "#,##0.00")
        put(r, "追いかけ上限", x["chase"], "#,##0.00")
        put(r, "損切り(水平サポート)", x["stop"], "#,##0.00")
        put(r, "損切り幅", x["loss"], "0.0%")
        put(r, f"株数の目安(損失${RISK_USD})", x["shares"], "#,##0")
        put(r, "総合", j["overall"]).font = bold
        c_g = f.get("c")
        put(r, "四半期EPS前年比", "黒字転換" if c_g == "turn" else c_g, "+0%;-0%;0%")
        put(r, "売上前年比(参考)", f.get("s"), "+0%;-0%;0%")
        a_g = f.get("a")
        put(r, "年間EPS成長(年率)", "黒字転換" if a_g == "turn" else a_g, "+0%;-0%;0%")
        put(r, "52週高値比", x["near"], "0%")
        put(r, "出来高U/D比(50日)", x["ud"], "0.00")
        put(r, "直近出来高(50日平均比)", x["vratio"], "0.00")
        put(r, "CMF(20日)", x["cmf"], "+0.00;-0.00;0.00")
        put(r, "RSI(14)", x["rsi"], "0")
        put(r, "平均売買代金(百万$)", x["dvol"] / 1e6, "#,##0")
        put(r, "機関投資家保有率", f.get("inst"), "0%")
        put(r, "監視銘柄", "○" if rw["must"] else "")
    last = hr + max(len(rows), 1)

    def cf(rng, text, color):
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=[f'"{text}"'], font=Font(color=color, bold=True)))
    for txt, col in (("○", "FF00712D"), ("×", "FFC00000")):
        cf(f"{L_('C')}{hr + 1}:{L_('M')}{last}", txt, col)
        cf(f"{L_('収縮')}{hr + 1}:{L_('収縮')}{last}", txt, col)
    for txt, col in (("ブレイク（出来高OK）", "FF00712D"), ("ブレイク直前", "FF00712D"), ("ブレイク（出来高不足）", "FFD97706"),
                     ("上がりすぎ", "FFC00000"), ("ベース形成中", "FF757575")):
        cf(f"{L_('状態')}{hr + 1}:{L_('状態')}{last}", txt, col)
    for txt, col in (("◎ 買い可（指値）", "FF00712D"), ("△ 出来高不足", "FFD97706"),
                     ("○ ベース待ち", "FF1F497D"), ("追わない（押し目の指値待ち）", "FFC00000"), ("候補（市場が弱い）", "FFD97706"),
                     ("監視", "FF1F497D"), ("見送り", "FF757575")):
        cf(f"{L_('総合')}{hr + 1}:{L_('総合')}{last}", txt, col)

    notes = [
        "しくみ",
        "CAN SLIMの基本は「ブレイク買い」（ベースの上限を出来高を伴って抜けた所で買う）です。追いかけ上限（水準の+5%）を超えたら買わず、水準まで押してきたら指値で拾います（水準は上抜けると支えになる水平ライン）。",
        f"I（機関投資家）は保有率が{I_MIN * 100:.0f}〜{I_MAX * 100:.0f}%のとき○の参考表示です。無料データでは保有率の水準しか分からず、増減（本来のIの見方）は確認できないため、判定には使いません。"
        "M（市場）はNASDAQ100のSMA200±3.5%のサインで判定し、全銘柄で同じ値です。スコアは C・A・N・S・L・M の6点満点です（Iは参考表示で、スコアと判定には入れていません）。",
        "手順1: 米国の全上場銘柄（ETF・ワラント等を除く）から、株価・出来高だけで足切り。"
        f"株価{MIN_PRICE:.0f}ドル以上、50日平均の売買代金{MIN_DOLLAR_VOL / 1e6:.0f}百万ドル以上、52週高値の{S1_NEAR * 100:.0f}%以上、RSが全体の上位{100 - RS_PCT}%でNASDAQ100より強い銘柄。",
        "手順2: 通過した銘柄（最大" + f"{MAX_STAGE2}" + "）だけ決算（C・A）を取得してCAN SLIMを判定。ダッシュボードの銘柄と監視銘柄は足切りに関係なく必ず判定します。",
        f"RS順位は、流動性のある全銘柄（{pool_n}銘柄）の中での順位です。上場から約1年未満の銘柄はRSを計算できないため対象外です。",
        f"ブレイク水準: ブレイク日より前の{BASE_DAYS}営業日の高値（ブレイク後も動かしません。直近{BREAK_LOOKBACK}営業日以内にブレイクして、終値が水準の上を保ち、株価が水準の+{CHASE_MAX * 100:.0f}%以内ならその水準。水準から+{CHASE_MAX * 100:.0f}%を超えて離れたブレイクは、次のベースの水準に切り替えます。なければ今日を除く直前の高値）。買い指値は水準の+{ENTRY_OFFSET * 100:.1f}%。追いかけ上限は水準の+{CHASE_MAX * 100:.0f}%（これを超えたら「上がりすぎ」）。",
        f"損切り: 直近{SWING_DAYS}営業日の安値のすぐ下（水平サポート）。ただし買い指値から-{MAX_STOP * 100:.0f}%を超えて遠い場合は-{MAX_STOP * 100:.0f}%。移動平均線は使っていません。",
        f"株数の目安: 1銘柄の許容損失 {RISK_USD} ドル ÷（買い指値−損切り）。許容損失はスクリプト冒頭のRISK_USDで変更できます。",
        f"状態: ブレイク水準の{NEAR_PIVOT * 100:.0f}%以上で「ブレイク直前」。水準を上抜けた日の出来高が50日平均の{VOL_BREAK}倍以上なら「出来高OK」。",
        f"ベースの深さと収縮は参考表示で、判定には使いません（収縮の基準は目安です）。",
        f"総合の「◎ 買い可（指値）」: C・A・N・S・Lがすべて○（Lは RS{RS_PCT}以上）、市場（M）が上昇、ブレイク直前またはブレイク直後（出来高OK）。損切りは買い指値から-{MAX_STOP * 100:.0f}%以内に収めてあります。買いを保証するものではありません。",
        "データはYahoo Financeの無料データで、取得できない項目は「-」、決算が取れない項目は「?」です。米国の引け後に実行してください（場中は当日の足が未確定です）。",
    ]
    for i, n in enumerate(notes):
        c = ws.cell(last + 2 + i, 1, n)
        c.font = Font(name=FONT, bold=(i == 0), size=10 if i == 0 else 9, color="FF000000" if i == 0 else "FF595959")
    widths = [9, 26, 16, 11, 4, 4, 4, 4, 4, 4, 4, 9, 8, 20, 14, 9, 9, 6, 11, 11, 14, 9, 14, 26, 12, 12, 12, 9, 12, 14, 9, 8, 12, 12, 8]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[CL(j)].width = w
    ws.freeze_panes = ws.cell(hr + 1, 2)


def debug_ticker(sym):
    """python canslim_all.py NVDA のように実行すると、その銘柄の決算データの取得状況を表示します。"""
    tk = yf.Ticker(sym)
    for label, fn in (("通年", lambda: _first_df(tk, [lambda x: x.income_stmt, lambda x: x.get_income_stmt(freq="yearly"),
                                                      lambda x: x.financials])),
                      ("四半期", lambda: _first_df(tk, [lambda x: x.quarterly_income_stmt,
                                                         lambda x: x.get_income_stmt(freq="quarterly"),
                                                         lambda x: x.quarterly_financials]))):
        df = fn()
        print(f"--- {sym} {label}の決算表:", "取得できませんでした" if df is None else f"{df.shape[1]}期分")
        if df is not None:
            print("EPSの系列:", eps_series(df))
    print("C（四半期EPS前年比）:", quarterly_eps_growth(tk))
    print("A（通年EPSの年率成長）:", annual_eps_cagr(tk, sym))
    print("SECから取った通年EPS:", sec_annual_eps(sym))
    for e in ERRORS:
        print("エラー:", e)
    print("売上前年比:", quarterly_sales_growth(tk))


if __name__ == "__main__":
    if len(sys.argv) > 1:
        for a in sys.argv[1:]:
            debug_ticker(a.upper())
    else:
        main()
