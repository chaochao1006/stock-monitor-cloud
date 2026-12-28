"""US daily bullish OB retests. History is windowed only AFTER lifecycle replay."""
import json
import os
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor
import numpy as np
import pandas as pd

if __package__:
    from . import super_trend_monitor as st
    from .bullish_ob import active_blocks
else:
    import super_trend_monitor as st
    from bullish_ob import active_blocks

OUTPUT = Path(os.environ.get('REPORT_BASE_DIR', Path(__file__).resolve().parents[1]/'data'))/'bullish-ob'/'signals.json'
PRIORITY = ['结构转强','扫荡后反弹确认','扫荡完成','未扫荡直接反弹','进入需求区','区间震荡','跌破前低未收回']


def equal_lows(high, low, timeline):
    leg, previous = 0, np.nan
    for i in range(3,len(low)):
        j = i-3
        if high[j] > max(high[j+1:i+1]):
            leg = 0
        elif low[j] < min(low[j+1:i+1]) and leg == 0:
            leg = 1
            if abs(previous-low[j]) < .1*timeline['atr'][i]:
                timeline['lows'][i].append(('EQL',min(previous,low[j])))
            previous = low[j]


def fmt(price):
    return f'{price:.4f}'.rstrip('0').rstrip('.')


def replay(ticker, frame, timeline, cutoff):
    dates = frame.index.strftime('%Y-%m-%d')
    levels, active, closed = {}, {}, []
    bars = frame[['Open','High','Low','Close']].to_numpy(dtype=float)
    for i,(op,hi,lo,c) in enumerate(bars):
        day = dates[i]
        # Only levels known before the session can be swept. Consume each on its first breach.
        breached = [(name,p) for name,p in levels if lo < p]
        for key in breached:
            del levels[key]
        levels.update(dict.fromkeys(timeline['lows'][i]))
        if not i:
            continue
        # Use yesterday's visible blocks for entries, but never drop a tracked zone
        # merely because newer blocks have displaced it on the chart.
        touches = set()
        for kind,b in timeline['visible'][i-1]:
            bottom,top = sorted((b.low,b.high))
            if bottom <= lo <= top and lo >= b.low:
                key = kind,bottom,top
                touches.add(key)
                if key not in active:
                    active[key] = dict(ticker=ticker,kind=kind,lower=bottom,upper=top,
                        formed=dates[b.created],entry=day,base=c,days=0,events=[],
                        best=0.,worst=0.,swept=False,overlap=False)
        for key,t in list(active.items()):
            kind,bottom,top = key
            t['days'] += 1
            t['close'] = c
            t['as_of'] = day
            if t['days']>1:
                t['best'] = max(t['best'],(hi/t['base']-1)*100)
                t['worst'] = min(t['worst'],(lo/t['base']-1)*100)
            signals = []
            if lo < bottom:
                t.update(exit_date=day,reason='跌破下沿')
            else:
                overlap = key in touches and any(other[0]!=kind for other in touches)
                if t['days']==1:
                    signals.append(kind+' OB回踩')
                if overlap and not t['overlap']:
                    signals.append('双重OB共振')
                t['overlap'] = overlap
                nearby = [(name,p) for name,p in breached if bottom<=p<=top*1.01 and op>=p]
                reclaimed = [(name,p) for name,p in nearby if c>p]
                if reclaimed:
                    name,p = max(reclaimed,key=lambda pair:(pair[1],pair[0]=='EQL'))
                    t.update(swept=True,sweep_date=day,sweep_high=hi,reference=name+' '+fmt(p),
                             confirm_date='',structure='',pending=None)
                    signals.append('扫荡完成')
                else:
                    if t.get('pending') is not None and c>t['pending']:
                        t['pending']=None
                    if nearby:
                        name,p=max(nearby,key=lambda pair:pair[1])
                        t.update(pending=p,reference=name+' '+fmt(p))
                    if t['swept'] and not t.get('pending'):
                        if not t['confirm_date'] and c>t['sweep_high']:
                            t['confirm_date']=day
                            signals.append('扫荡后反弹确认')
                        if not t['structure'] and i in timeline['breaks']:
                            t['structure']=timeline['breaks'][i]
                            signals.append('结构转强')
                if t.get('pending'):
                    t['state']='跌破前低未收回'
                elif t.get('structure'):
                    t['state']='结构转强'
                elif t.get('confirm_date'):
                    t['state']='扫荡后反弹确认'
                elif t['swept']:
                    t['state']='扫荡完成'
                elif c>top:
                    t['state']='未扫荡直接反弹'
                else:
                    t['state']='进入需求区' if t['days']==1 else '区间震荡'
                if c >= top*1.10 or np.isclose(c,top*1.10,rtol=0,atol=1e-10):
                    t.update(exit_date=day,reason='反弹达标')
            if signals and day>=cutoff:
                t['events'].append(dict(data_date=day,signal='、'.join(signals),close=c,
                                        reference=t.get('reference',''),overlap=t['overlap']))
            if 'reason' in t:
                t['state']=t['reason']
                closed.append(active.pop(key))

    rows,history=[],[]
    for t in [*closed,*active.values()]:
        base = {k:t.get(k,'') for k in ('ticker','kind','formed','entry','sweep_date','confirm_date',
                                         'exit_date','reason','days','state','structure','as_of')}
        base.update(ob_range=fmt(t['lower'])+'–'+fmt(t['upper']),target=round(t['upper']*1.1,4),
                    best=round(t['best'],2),worst=round(t['worst'],2))
        if 'reason' not in t:
            rows.append(dict(base,close=t['close'],overlap=t['overlap'],reference=t.get('reference',''),
                             distance_low=round((t['close']/t['lower']-1)*100,2),
                             distance_high=round((t['close']/t['upper']-1)*100,2)))
        for e in t['events']:
            history.append(dict(base,**e))
        if t.get('exit_date','')>=cutoff and not t['events']:
            history.append(dict(base,data_date=t['exit_date'],signal='退出跟踪',close=t['close']))
    return rows,history


def analyze(ticker,frame,day,cutoff):
    frame=frame.loc[:day]
    st.validate_daily(frame)
    if str(frame.index[-1].date())!=day:
        raise ValueError('未更新至 '+day)
    timeline={}
    active_blocks(frame,timeline=timeline)
    equal_lows(frame.High.to_numpy(),frame.Low.to_numpy(),timeline)
    return replay(ticker,frame,timeline,cutoff)


def build(fetch=st.fetch_daily):
    day=st.session_dates()[0]
    cutoff=(pd.Timestamp(day)-pd.DateOffset(months=6)).date().isoformat()
    pool=list(dict.fromkeys(st.STOCK_POOL))
    old=json.loads(OUTPUT.read_text(encoding='utf8')) if OUTPUT.exists() else {}
    if old.get('latest_date','')>day:
        raise ValueError('不能覆盖较新数据')
    def scan(symbol):
        try:
            df,_,err=fetch(symbol)
            if df.empty:
                raise ValueError(err or '无行情')
            return analyze(symbol,df,day,cutoff)
        except Exception as exc:
            return None,str(exc)[:150]
    rows,history,failures=[],[],[]
    with ThreadPoolExecutor(max_workers=5) as pool_threads:
        for symbol,(tracks,events) in zip(pool,pool_threads.map(scan,pool)):
            if tracks is None:
                failures.append(dict(ticker=symbol,error=events))
                rows.extend(dict(r,stale=True) for r in old.get('records',[]) if r['ticker']==symbol)
                history.extend(r for r in old.get('history',[]) if r['ticker']==symbol and r['data_date']>=cutoff)
            else:
                rows.extend(tracks)
                history.extend(events)
    rows.sort(key=lambda r:(r.get('stale',False),3.5 if r['overlap'] and r['state'] in PRIORITY[4:6]
                            else PRIORITY.index(r['state']),r['ticker'],r['kind']))
    history.sort(key=lambda r:r['data_date'],reverse=True)
    failed={r['ticker'] for r in failures}
    triggers=[r for r in history if r['data_date']==day and r['ticker'] not in failed and r['signal']!='退出跟踪']
    return dict(module='bullish-ob',schema_version=1,latest_date=day,history_start=cutoff,
                generated_at_cn=pd.Timestamp.now(tz='Asia/Shanghai').isoformat(),
                pool_size=len(pool),stock_pool_count=len(pool),success_count=len(pool)-len(failures),
                failure_count=len(failures),failures=failures,triggers=triggers,records=rows,history=history)


def main():
    data=build()
    print('多头订单块',data['latest_date'],data['success_count'],'正常',len(data['triggers']),'触发',len(data['records']),'跟踪')
    if st.snapshot_exit_code(data,'多头订单块'):
        return 1
    OUTPUT.parent.mkdir(parents=True,exist_ok=True)
    temp=OUTPUT.with_suffix('.tmp')
    temp.write_text(json.dumps(data,ensure_ascii=False,allow_nan=False,indent=2),encoding='utf8')
    temp.replace(OUTPUT)
    return 0


if __name__=='__main__':
    raise SystemExit(main())
