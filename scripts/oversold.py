"""Closed US daily WaveTrend signals matching the Wickline ChuckBanger script."""
# Wave Trend With Signals © ChuckBanger, MPL 2.0 https://mozilla.org/MPL/2.0/
# Laguerre smoothing adapted from TheLark via the local Wickline script.
import json
import os
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import numpy as np
import pandas as pd

if __package__:
    from . import super_trend_monitor as st
    from .bullish_ob import ob_status
else:
    import super_trend_monitor as st
    from bullish_ob import ob_status

OUTPUT = Path(os.environ.get("REPORT_BASE_DIR", Path(__file__).resolve().parents[1]/"data"))/"oversold"/"signals.json"
ZONES = ("", "一般超跌", "深度超跌", "极度超跌")


def wave(frame):
    price = (frame.High + frame.Low + frame.Close) / 3
    diff = price - price.ewm(span=10, adjust=False).mean()
    dev = diff.abs().ewm(span=10, adjust=False).mean()
    tci = (diff / (.015 * dev.where(dev > 0))).ewm(span=21, adjust=False).mean()
    wt = np.full(len(frame), np.nan)
    a = b = c = d = 0.
    g = .02
    for i, x in enumerate(tci):
        if not np.isfinite(x):
            continue
        aa = (1-g)*x + g*a
        bb = -g*aa + a + g*b
        cc = -g*bb + b + g*c
        dd = -g*cc + c + g*d
        a,b,c,d = aa,bb,cc,dd
        wt[i] = (a+2*b+2*c+d)/6
    signal = pd.Series(wt).rolling(4).mean().to_numpy()
    delta = wt - signal
    crosses = (wt < -53) & (delta > 0) & (np.roll(delta,1) <= 0)
    return wt, signal, crosses


def bulls(wt, lows):
    """Map confirmation bar to oscillator low, with five bars on each side."""
    found = {}
    prev = None
    for i in range(5, len(wt)-5):
        if wt[i] <= np.min(wt[i-5:i]) and wt[i] < np.min(wt[i+1:i+6]):
            if (prev is not None and 5 <= i-prev-1 <= 60
                    and lows[i] < lows[prev] and wt[i] > wt[prev]):
                found[i+5] = i
            prev = i
    return found


def zone(x):
    return 3 if x <= -70 else 2 if x <= -60 else 1 if x <= -53 else 0


def score(frame, wt, signal, crosses):
    close, volume = frame.Close, frame.Volume
    diff = close.diff()
    def rma(x):
        x = x.copy()
        x.iloc[6] = x.iloc[1:7].mean()
        return x.iloc[6:].ewm(alpha=1/6,adjust=False).mean()
    up, down = rma(diff.clip(lower=0)), rma((-diff).clip(lower=0))
    rsi = 100*up/(up+down)
    ma = close.rolling(20).mean()
    lower = ma-2*close.rolling(20).std(ddof=0)
    macd = close.ewm(span=12,adjust=False).mean()-close.ewm(span=26,adjust=False).mean()
    hist = (macd-macd.ewm(span=9,adjust=False).mean()).to_numpy()
    low = min(wt[-5:])
    checks = [
        (low <= -60,'WT1≤-60',1), (low <= -70,'WT1≤-70',1),
        (rsi.tail(5).min() <= 20,'RSI6≤20',1),
        ((frame.Low <= lower).tail(5).any(),'触及布林下轨',1),
        ((close/ma-1).tail(5).min() <= -.10,'低于MA20至少10%',1),
        (crosses[-3:].any() and wt[-1]>signal[-1],'近3日绿叉且快线在上',2),
        (hist[-3]<hist[-2]<hist[-1]<0,'MACD负柱缩短',1),
        (close.iloc[-1]>frame.High.iloc[-2],'突破昨日高点',1),
        (close.iloc[-1]>close.iloc[-2] and volume.iloc[-1]>=1.5*volume.iloc[-21:-1].mean()>0,'放量上涨',1)]
    points = {label:n for ok,label,n in checks if ok}
    return sum(points.values()), '、'.join(f'{k} +{v}' for k,v in points.items())


def analyze(ticker, frame, day, cutoff):
    frame = frame.loc[:day]
    st.validate_daily(frame)
    if frame.index[-1].date().isoformat()!=day:
        raise ValueError('行情未更新至 '+day)
    if len(frame)<21:
        raise ValueError('不足21根日线')
    wt, sig, crosses = wave(frame)
    if not np.isfinite(sig[-1]):
        raise ValueError('WT2 数据不足')
    bull = bulls(wt, frame.Low.to_numpy())
    dates = frame.index.strftime('%Y-%m-%d')
    close = frame.Close.to_numpy()
    events, current = [], None
    for i in range(max(20,frame.index.searchsorted(pd.Timestamp(cutoff))),len(frame)):
        z = zone(wt[i])
        tags = [ZONES[z]] if z > zone(wt[i-1]) else []
        if crosses[i]:
            tags.append('绿叉')
        if i in bull:
            tags.append('绿Bull')
        if not tags and not (i==len(frame)-1 and z):
            continue
        row = dict(ticker=ticker,data_date=dates[i],close=round(float(close[i]),4),
                   wt1=round(float(wt[i]),4),wt2=round(float(sig[i]),4),
                   zone=ZONES[z] or '区外',signal='、'.join(tags))
        if i in bull:
            row['pivot_date'] = dates[bull[i]]
        if tags:
            events.append(row)
        if i==len(frame)-1 and z:
            points, reasons = score(frame,wt,sig,crosses)
            if wt[i]>sig[i] and crosses[i-2:i+1].any() and close[i]>frame.High.iloc[i-1] and close[i]>close[i-1]:
                state = '反弹确认'
            elif crosses[i]:
                state = '绿叉出现'
            elif wt[i]>sig[i]:
                state = '快线在上'
            elif wt[i]>wt[i-1]:
                state = '拐头向上'
            elif wt[i]<wt[i-1]:
                state = '超跌加深'
            else:
                state = '等待金叉'
            current = dict(row,score=points,score_reason=reasons,state=state+(' · 绿Bull确认' if i in bull else ''))
            current.update(ob_status(frame))
    return events,current


def history_start(day):
    return (pd.Timestamp(day) - pd.DateOffset(months=6)).date().isoformat()


def build(fetch=st.fetch_daily):
    day = st.session_dates()[0]
    cutoff = history_start(day)
    pool = list(dict.fromkeys(st.STOCK_POOL))
    old = json.loads(OUTPUT.read_text(encoding='utf8')) if OUTPUT.exists() else {}
    if old.get('latest_date','') > day:
        raise ValueError('拒绝覆盖较新的行情')
    history = {(r['data_date'],r['ticker']):r for r in old.get('history',[]) if cutoff<=r['data_date']<day}
    current, failures = [], []
    def scan(ticker):
        try:
            frame,_,error = fetch(ticker)
            if frame.empty:
                raise ValueError(error or '行情为空')
            return analyze(ticker,frame,day,cutoff)
        except Exception as exc:
            return None,str(exc)[:150]
    with ThreadPoolExecutor(max_workers=5) as workers:
        for ticker,(events,row) in zip(pool,workers.map(scan,pool)):
            if events is None:
                failures.append(dict(ticker=ticker,error=row))
                continue
            for event in events:
                history[event['data_date'],ticker] = event
            if row:
                current.append(row)
    records = sorted(history.values(),key=lambda r:(r['data_date'],r['ticker']),reverse=True)
    return dict(module='oversold',schema_version=1,latest_date=day,history_start=cutoff,
                generated_at_cn=pd.Timestamp.now(tz='Asia/Shanghai').isoformat(),
                pool_size=len(pool),stock_pool_count=len(pool),success_count=len(pool)-len(failures),
                failure_count=len(failures),failures=failures,history=records,
                triggers=[r for r in records if r['data_date']==day],
                records=sorted(current,key=lambda r:(-r['score'],r['wt1'],r['ticker'])))


def main():
    data=build()
    print('超跌',data['latest_date'],data['success_count'],'正常',len(data['triggers']),'触发',len(data['records']),'处于超跌')
    if st.snapshot_exit_code(data,'超跌'):
        return 1
    OUTPUT.parent.mkdir(parents=True,exist_ok=True)
    temp=OUTPUT.with_suffix('.tmp')
    temp.write_text(json.dumps(data,ensure_ascii=False,allow_nan=False,indent=2),encoding='utf8')
    temp.replace(OUTPUT)
    return 0


if __name__=='__main__':
    raise SystemExit(main())
