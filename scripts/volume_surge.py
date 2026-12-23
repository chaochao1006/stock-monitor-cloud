"""US daily volume surges. All prices are adjusted to the latest closed session."""
import json
import math
import os
import re
import time
from threading import local
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

import pandas as pd
import pandas_market_calendars as mcal
import requests

if __package__:
    from .super_trend_monitor import complete_latest_session
else:
    from super_trend_monitor import complete_latest_session

_clients = local()

ROOT = Path(os.getenv("REPORT_BASE_DIR", Path(__file__).resolve().parents[1] / "data"))
FILE = ROOT / "volume-surge" / "signals.json"
HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) Chrome/130.0.0.0 Safari/537.36"}
COLS = "name description exchange type typespecs market_cap_basic close change time volume average_volume_30d_calc relative_volume_10d_calc currency country".split()


def universe(snapshot):
    rows = snapshot["data"]
    if snapshot.get("totalCount", len(rows)) > len(rows):
        raise ValueError("美股名单不完整")
    stocks = {}
    for row in rows:
        r = dict(zip(COLS, row["d"]))
        specs = r["typespecs"] or []
        if r["exchange"] not in {"NYSE", "NASDAQ", "AMEX", "CBOE"} or r["currency"] != "USD":
            continue
        if not (r["type"] == "dr" or (r["type"] == "stock" and specs == ["common"])):
            continue
        if "preferred" in specs or re.search(r"\b(Pfd|Preferred|Warrants?|ETF)\b", r["description"] or "", re.I):
            continue
        cap = r["market_cap_basic"] or 0
        if cap >= 5_000_000_000:
            stocks[r["name"].replace(".", "-")] = cap
    return stocks


def load_pool(day):
    for attempt in range(3):
        try:
            response = requests.post("https://scanner.tradingview.com/america/scan",
                                     json={"columns": COLS, "range": [0, 30000]},
                                     headers=HEADERS, timeout=30)
            response.raise_for_status()
            snapshot = response.json()
            stocks = universe(snapshot)
            sessions = [r["d"][8] for r in snapshot["data"] if r["d"][0] in stocks and r["d"][8]]
            stamp = pd.Timestamp(day, tz="America/New_York")
            if len(stocks) < 800 or sum(stamp.timestamp() <= t < (stamp + pd.Timedelta(days=1)).timestamp()
                                         for t in sessions) < len(stocks)*.90:
                raise ValueError("市值快照过期或不完整")
            return stocks
        except Exception:
            if attempt == 2:
                raise
            time.sleep(4)


def bars(ticker, payload, day, schedule=None):
    if payload["meta"]["symbol"].upper() != ticker or payload["meta"]["dataGranularity"] != "1d":
        raise ValueError("行情代码或周期不一致")
    data = payload["indicators"]
    index = pd.to_datetime(payload["timestamp"], unit="s", utc=True).tz_convert("America/New_York").tz_localize(None).normalize()
    a = pd.DataFrame(data["quote"][0], index=index)
    a["adj"] = data["adjclose"][0]["adjclose"]
    a = a.loc[:day].dropna()
    if not a.index.is_unique or not a.index.is_monotonic_increasing or a.empty:
        raise ValueError("日线缺失或日期异常")
    # Repair before normalization so yesterday's adjustment factor stays intact.
    if schedule is not None and a.index[-1] != pd.Timestamp(day):
        prev = schedule.index[schedule.index < pd.Timestamp(day)][-1]
        if a.index[-1] != prev:
            raise ValueError("历史行情缺口超过一个交易日")
        raw = a[["open", "high", "low", "close", "adj", "volume"]].copy()
        raw.columns = ["Open", "High", "Low", "Close", "Adjusted Close", "Volume"]
        hourly = chart(ticker, "5d", "60m")
        if hourly["chart"]["result"][0]["meta"]["symbol"].upper() != ticker:
            raise ValueError("备用行情代码不一致")
        fixed = complete_latest_session(raw, hourly, day, schedule)
        fixed.columns = ["open", "high", "low", "close", "adj", "volume"]
        a = fixed
        a.attrs["recovered"] = True
    scale = a.adj / a.close
    cols = ["open", "high", "low", "close"]
    a[cols] = a[cols].mul(scale/scale.iloc[-1], axis=0)
    return a


def category(position):
    return "低位爆量" if position <= .35 else "中位爆量" if position <= .70 else "高位爆量"


def signal(ticker, cap, a, day, prev):
    if cap < 5e9 or len(a) < 251 or a.index[-1] != pd.Timestamp(day) or a.index[-2] != pd.Timestamp(prev):
        return None
    last = a.iloc[-1]
    change = last.close/a.close.iloc[-2]-1
    if change <= .15 + 1e-12 or (a.volume.iloc[-21:] <= 0).any():
        return None
    ratio = last.volume/a.volume.iloc[-21:-1].mean()
    if ratio < 3:
        return None
    block = a.iloc[-251:]
    if not all(math.isfinite(x) and x > 0 for x in block[["open","high","low","close"]].to_numpy().flat):
        raise ValueError("日线价格异常")
    low, high = block.low.iloc[:-1].min(), block.high.iloc[:-1].max()
    if high <= low:
        return None
    pos = (block.close.iloc[-2]-low)/(high-low)
    return dict(ticker=ticker, data_date=day, category=category(pos), close=round(float(last.close),4),
                change_pct=round(float(change*100),4), volume_multiple20=round(float(ratio),4),
                position_pct=round(float(pos*100),4), cap_usd_yi=round(cap/1e8,2))


def chart(ticker, period, interval):
    if not hasattr(_clients, "session"):
        _clients.session = requests.Session()
    params = {"range": period, "interval": interval, "includePrePost": "false"}
    for host in ("query1", "query2"):
        try:
            url = f"https://{host}.finance.yahoo.com/v8/finance/chart/{ticker}"
            r = _clients.session.get(url, params=params, headers=HEADERS, timeout=12)
            r.raise_for_status()
            result = r.json()
            if not result["chart"]["result"]:
                raise ValueError("缺少行情")
            return result
        except Exception:
            if host == "query2":
                raise
            time.sleep(1)


def below_volume_threshold(block, day, schedule):
    """Only rule out a non-hit when the dated volume and final quote agree."""
    meta = block["meta"]
    dates = schedule.index[schedule.index <= pd.Timestamp(day)][-21:]
    stamps = block.get("timestamp") or []
    if len(dates) != 21 or len(stamps) < 21 or meta.get("dataGranularity") != "1d":
        return False
    if meta.get("exchangeTimezoneName") != "America/New_York":
        return False
    close = schedule.loc[day, "market_close"]
    quoted = pd.Timestamp(meta.get("regularMarketTime", 0), unit="s", tz="UTC")
    if quoted < close - pd.Timedelta(minutes=1) or quoted.tz_convert("America/New_York").date().isoformat() != day:
        return False
    actual = pd.to_datetime(stamps[-21:], unit="s", utc=True).tz_convert("America/New_York").tz_localize(None).normalize()
    volumes = block["indicators"]["quote"][0]["volume"][-21:]
    if len(volumes) != 21 or not actual.equals(dates) or any(not x or x <= 0 for x in volumes):
        return False
    return volumes[-1] == meta.get("regularMarketVolume") and 20*volumes[-1] < 3*sum(volumes[:-1])


def fetch(ticker, day, schedule):
    daily = chart(ticker, "2y", "1d")
    block = daily["chart"]["result"][0]
    if block["meta"]["symbol"].upper() != ticker:
        raise ValueError("行情代码不一致")
    if below_volume_threshold(block, day, schedule):
        return None
    return bars(ticker, block, day, schedule)


def merge(old, updates, cutoff, day, failed):
    records = {(r["data_date"],r["ticker"]):r for r in old if cutoff <= r["data_date"] <= day
               and (r["data_date"] != day or r["ticker"] in failed)}
    records.update({(r["data_date"],r["ticker"]):r for r in updates if cutoff <= r["data_date"] <= day})
    return sorted(records.values(), key=lambda r:(r["data_date"],r["volume_multiple20"]), reverse=True)


def run(snapshot=None, cache=None, now=None, path=FILE):
    now = pd.Timestamp.now(tz="UTC") if now is None else pd.Timestamp(now)
    cutoff = (now.tz_convert("Asia/Shanghai") - pd.DateOffset(months=3)).date().isoformat()
    schedule = mcal.get_calendar("NYSE").schedule(start_date=pd.Timestamp(cutoff)-pd.Timedelta(days=12),end_date=now.date())
    sessions = schedule[schedule.market_close+pd.Timedelta(minutes=15)<=now].index.strftime("%Y-%m-%d").tolist()
    day = sessions[-1]
    stocks = universe(snapshot) if snapshot else load_pool(day)
    prior = json.loads(path.read_text(encoding="utf-8")) if path.exists() else {}
    if prior.get("latest_date","") > day:
        raise ValueError("拒绝覆盖更新的行情")
    start = cutoff if cache else day
    pairs = {d:p for p,d in zip(sessions,sessions[1:]) if d >= start}
    def scan(t):
        try:
            frame = bars(t,json.loads((cache/(t+".json")).read_text()),day) if cache else fetch(t,day,schedule)
            if frame is None:
                return [], None, False, True
            if frame.index[-1] != pd.Timestamp(day):
                raise ValueError("行情未更新")
            if cache:
                mask = (frame.close.pct_change()>.15)&(frame.volume>=3*frame.volume.shift().rolling(20).mean())
                days = [k for k in frame.index[mask].strftime("%Y-%m-%d") if k in pairs]
            else:
                days = [day]
            hits = [signal(t,stocks[t],frame.loc[:k],k,pairs[k]) for k in days]
            return [h for h in hits if h], None, frame.attrs.get('recovered', False), False
        except Exception as exc:
            return [], str(exc)[:120], False, False
    updates, failed, recovered, excluded = [], {}, 0, 0
    with ThreadPoolExecutor(4 if cache else 8) as executor:
        for i,(t,(hits,error,used,below)) in enumerate(zip(stocks,executor.map(scan,stocks)),1):
            excluded += int(below)
            recovered += int(used)
            if i % 200 == 0:
                print(i, '补齐', recovered, '失败', len(failed), flush=True)
            if error:
                failed[t] = error
            updates.extend(hits)
    if not stocks or len(failed) > .05*len(stocks):
        raise RuntimeError(f"数据覆盖不足，保留上次结果。失败 {len(failed)}/{len(stocks)}，示例 {list(failed.items())[:2]}")
    if failed:
        print('未通过校验', list(failed.items())[:10])
    history = merge(prior.get("history",[]),updates,cutoff,day,failed)
    payload = dict(module="volume-surge",latest_date=day,history_start=cutoff,pool_size=len(stocks),
                   run_time_cn=datetime.now(ZoneInfo("Asia/Shanghai")).isoformat(timespec="seconds"),
                   below_volume_count=excluded, recovered_count=recovered, failure_count=len(failed),failed_tickers=sorted(failed),history=history,
                   triggers=[r for r in history if r["data_date"]==day],
                   initial_cap_date=day if cache else prior.get("initial_cap_date"))
    path.parent.mkdir(parents=True,exist_ok=True)
    temp = path.with_suffix(".tmp")
    temp.write_text(json.dumps(payload,ensure_ascii=False,indent=2,allow_nan=False),encoding="utf-8")
    temp.replace(path)
    print(day,len(stocks),len(payload["triggers"]),len(history),len(failed))
    return payload


if __name__=="__main__":
    run()

