"""Faithful, read-only Python translation of MQL5 Analyze().

Input candles are chronological: up to 2,000 closed daily bars followed by the
currently forming daily candle. The forming candle is used only as the next-bar
OPEN entry reference and is never used for closed-bar indicator calculations.
At least 200 closed bars are required for coverage; 203 are required before the
current EMA(200)-based signal warm-up permits signal evaluation.
"""
from __future__ import annotations
from dataclasses import dataclass, asdict
from typing import Optional

CATEGORY_NAMES = [
    "Ichi Buy", "Ichi Sell", "Kijun Buy", "Kijun Sell",
    "STBnc Buy", "STBnc Sell", "Tenkan Buy", "Tenkan Sell",
    "EmaPB Buy", "EmaPB Sell", "Reclaim Buy", "Reclaim Sell",
    "PullBk Buy", "PullBk Sell", "RSI Buy", "RSI Sell",
    "Engulf Buy", "Engulf Sell", "Pin Buy", "Pin Sell",
    "Maru Buy", "Maru Sell", "Fakey Buy", "Fakey Sell",
    "InsBrk Buy", "InsBrk Sell", "NR7 Buy", "NR7 Sell",
]
CATEGORY_SHORT = [
    "ICHI-BUY", "ICHI-SELL", "KIJUN-BUY", "KIJUN-SELL",
    "STBNC-BUY", "STBNC-SELL", "TENKAN-BUY", "TENKAN-SELL",
    "EMAPB-BUY", "EMAPB-SELL", "RECLAIM-BUY", "RECLAIM-SELL",
    "PULLBK-BUY", "PULLBK-SELL", "RSI-BUY", "RSI-SELL",
    "ENG-BUY", "ENG-SELL", "PIN-BUY", "PIN-SELL",
    "MARU-BUY", "MARU-SELL", "FAKEY-BUY", "FAKEY-SELL",
    "INSBRK-BUY", "INSBRK-SELL", "NR7-BUY", "NR7-SELL",
]

@dataclass(frozen=True)
class Candle:
    open_time: int
    open: float
    high: float
    low: float
    close: float
    volume: float = 0.0
    close_time: int = 0

@dataclass
class Signal:
    symbol: str
    category_index: int
    category: str
    short_name: str
    direction: str
    signal_index: int
    signal_time: int
    bars_ago: int
    entry_time: int
    entry: float
    stop_loss: float
    take_profit: float
    result: int                 # +1 TP, -1 SL, 0 still open
    result_index: Optional[int]
    traded: bool
    rr: float

def _ema(values: list[float], period: int) -> list[Optional[float]]:
    out: list[Optional[float]] = [None] * len(values)
    if len(values) <= period:
        return out
    out[period - 1] = sum(values[:period]) / period
    alpha = 2.0 / (period + 1.0)
    for i in range(period, len(values)):
        out[i] = alpha * values[i] + (1.0 - alpha) * out[i - 1]
    return out

def _true_ranges(h, l, c):
    out=[]
    for i in range(len(c)):
        tr=h[i]-l[i]
        if i>0:
            tr=max(tr,abs(h[i]-c[i-1]),abs(l[i]-c[i-1]))
        out.append(tr)
    return out

def _wilder_atr(h, l, c, period):
    tr=_true_ranges(h,l,c); out=[0.0]*len(c); running=0.0
    for i,v in enumerate(tr):
        if i<period-1: running+=v
        elif i==period-1:
            running+=v; out[i]=running/period
        else: out[i]=(out[i-1]*(period-1)+v)/period
    return out

def _rsi(c, period=14):
    out=[-1.0]*len(c); avg_g=avg_l=0.0
    for i in range(len(c)):
        if i==0: continue
        change=c[i]-c[i-1]; gain=max(change,0.0); loss=max(-change,0.0)
        if i<period:
            avg_g+=gain; avg_l+=loss; continue
        if i==period:
            avg_g=(avg_g+gain)/period; avg_l=(avg_l+loss)/period
        else:
            avg_g=(avg_g*(period-1)+gain)/period
            avg_l=(avg_l*(period-1)+loss)/period
        out[i]=100.0 if avg_l==0 else 100.0-100.0/(1.0+avg_g/avg_l)
    return out

def _mid(high, low, i, period):
    if i<period-1: return None
    return (max(high[i-period+1:i+1])+min(low[i-period+1:i+1]))/2.0

def _supertrend(h,l,c,period=10,factor=3.0):
    atr=_wilder_atr(h,l,c,period); n=len(c)
    low_b=[0.0]*n; up_b=[0.0]*n; direction=[1]*n
    st_up=[None]*n; st_dn=[None]*n
    for i in range(n):
        if atr[i]<=0: continue
        hl2=(h[i]+l[i])/2.0
        ub=hl2+factor*atr[i]; lb=hl2-factor*atr[i]
        has_prev=i>0 and atr[i-1]>0
        if has_prev:
            prev_l,prev_u=low_b[i-1],up_b[i-1]
            lb=lb if (lb>prev_l or c[i-1]<prev_l) else prev_l
            ub=ub if (ub<prev_u or c[i-1]>prev_u) else prev_u
        low_b[i]=lb; up_b[i]=ub
        if not has_prev: d=1
        elif direction[i-1]==1: d=-1 if c[i]>ub else 1
        else: d=1 if c[i]<lb else -1
        direction[i]=d
        if d==-1: st_up[i]=lb
        else: st_dn[i]=ub
    return atr,direction,st_up,st_dn

def _resolve(entry_idx, direction, sl, tp, candles):
    # MQL5 Resolve(): j <= total-2, so the still-forming last candle is excluded.
    for j in range(entry_idx, len(candles)-1):
        bar=candles[j]
        if direction=="BUY":
            hit_sl=bar.low<=sl; hit_tp=bar.high>=tp
        else:
            hit_sl=bar.high>=sl; hit_tp=bar.low<=tp
        if hit_sl: return -1,j       # SL wins a same-bar tie, exactly as source
        if hit_tp: return 1,j
    return 0,None

def _stats_for(seq, stats_n=100):
    closed=[x for x in reversed(seq) if x.result!=0][:stats_n]
    wins=sum(x.result==1 for x in closed)
    return {"closed":len(closed),"wins":wins,"losses":len(closed)-wins,
            "open":sum(x.result==0 for x in seq),
            "win_rate":(100.0*wins/len(closed) if closed else None),
            "gross_r":sum((x.rr if x.result==1 else -1.0) for x in closed)}

def _stats_as_of(seq, signal_index, entry_index, stats_n=100):
    # Only outcomes fully known before this signal's entry candle are eligible.
    past=[x for x in seq if x.signal_index<signal_index]
    closed=[x for x in past if x.result!=0 and x.result_index is not None
            and x.result_index<entry_index]
    closed=closed[-stats_n:]
    wins=sum(x.result==1 for x in closed)
    open_count=sum(1 for x in past if x.result==0 or x.result_index is None
                   or x.result_index>=entry_index)
    return {"closed":len(closed),"wins":wins,"losses":len(closed)-wins,
            "open":open_count,
            "win_rate":(100.0*wins/len(closed) if closed else None),
            "gross_r":sum((x.rr if x.result==1 else -1.0) for x in closed)}

def analyze_symbol(symbol: str, candles: list[Candle], min_wr: float=40.0,
                   stats_n: int=100, fresh_bars: int=2,
                   max_closed_bars: int=2000) -> dict:
    if len(candles)<201:
        raise ValueError(f"{symbol}: at least 200 closed daily bars plus current bar are required; got {max(0,len(candles)-1)} closed")
    if max_closed_bars < 200:
        raise ValueError("max_closed_bars must be at least 200")
    if len(candles)>max_closed_bars+1:
        raise ValueError(f"{symbol}: at most {max_closed_bars:,} closed bars plus current bar are supported")
    if any(candles[i].open_time>=candles[i+1].open_time for i in range(len(candles)-1)):
        raise ValueError(f"{symbol}: candles must be strictly chronological")
    closed_count=len(candles)-1
    if closed_count<200:
        return {"symbol":symbol,"data_status":"BELOW_MIN_HISTORY",
                "closed_bars_available":closed_count,"closed_bars_used":0,
                "history_capped_at_2000":False,"history_capped_at_requested_limit":False,"current_bar_available":True,
                "total_signal_events":0,"qualified_count":0,"categories":[],"signals":[]}
    if closed_count<203:
        empty_stats={"closed":0,"wins":0,"losses":0,"open":0,"win_rate":None,"gross_r":0.0}
        categories=[{"category_index":i,"category":name,"short_name":CATEGORY_SHORT[i],
                    "direction":"BUY" if i%2==0 else "SELL",
                    "all_stats":dict(empty_stats),"traded_stats":dict(empty_stats),
                    "latest_traded_signal":None,"qualified":False}
                   for i,name in enumerate(CATEGORY_NAMES)]
        return {"symbol":symbol,"data_status":"WARMUP_ONLY",
                "closed_bars_available":closed_count,"closed_bars_used":closed_count,
                "history_capped_at_2000":False,"current_bar_available":True,
                "closed_bars":closed_count,"total_signal_events":0,"qualified_count":0,
                "categories":categories,"signals":[]}
    o=[x.open for x in candles]; h=[x.high for x in candles]
    l=[x.low for x in candles]; c=[x.close for x in candles]
    n=len(c); last=n-2
    # Defaults copied from the supplied MQL5 source.
    atr=_wilder_atr(h,l,c,14)
    atr_s,st_dir,st_up,st_dn=_supertrend(h,l,c,10,3.0)
    ema_f=_ema(c,100); ema_s=_ema(c,200)
    ten=[_mid(h,l,i,9) for i in range(n)]
    kij=[_mid(h,l,i,26) for i in range(n)]
    sen_a=[(ten[i]+kij[i])/2.0 if ten[i] is not None and kij[i] is not None else None for i in range(n)]
    sen_b=[_mid(h,l,i,52) for i in range(n)]
    rsi=_rsi(c,14)
    first=max(52+26+2,14+2,10+2,200+2,max(14,7)+3)
    records=[]; latest_traded={}; busy_end=-1
    for i in range(first,last+1):
        if ten[i] is None or kij[i] is None or ten[i-1] is None or kij[i-1] is None: continue
        if atr[i]<=0 or atr_s[i]<=0: continue
        cloud_i=i-26
        ca,cb=sen_a[cloud_i],sen_b[cloud_i]
        if ca is None or cb is None: continue
        top=max(ca,cb); bottom=min(ca,cb)
        if ema_f[i] is None or ema_s[i] is None: continue
        allow_buy=ema_f[i]>ema_s[i]
        allow_sell=ema_f[i]<ema_s[i]
        if not allow_buy and not allow_sell: continue

        sig=[False]*28
        cross_up=ten[i-1]<=kij[i-1] and ten[i]>kij[i]
        cross_dn=ten[i-1]>=kij[i-1] and ten[i]<kij[i]
        # Ichi cross is independent from sync zone, but uses cloud filter.
        sig[0]=allow_buy and cross_up and c[i]>top
        sig[1]=allow_sell and cross_dn and c[i]<bottom

        ichi_bull=ten[i]>kij[i] and c[i]>top
        ichi_bear=ten[i]<kij[i] and c[i]<bottom
        st_bull=st_dir[i]<0; st_bear=st_dir[i]>0
        sync_bull=ichi_bull and st_bull
        sync_bear=ichi_bear and st_bear

        rng=h[i]-l[i]; body=abs(c[i]-o[i])
        up_w=h[i]-max(o[i],c[i]); low_w=min(o[i],c[i])-l[i]
        bull=c[i]>o[i]; bear=c[i]<o[i]

        # Family conditions exactly follow the source defaults.
        kj=kij[i]; tenk=ten[i]; ef=ema_f[i]
        kij_bull=l[i]<=kj and c[i]>kj and bull
        kij_bear=h[i]>=kj and c[i]<kj and bear
        ten_bull=l[i]<=tenk and c[i]>tenk and bull
        ten_bear=h[i]>=tenk and c[i]<tenk and bear
        st_bnc_bull=st_bull and st_up[i] is not None and l[i]<=st_up[i] and c[i]>st_up[i] and bull
        st_bnc_bear=st_bear and st_dn[i] is not None and h[i]>=st_dn[i] and c[i]<st_dn[i] and bear
        ema_bull=l[i]<=ef and c[i]>ef and bull
        ema_bear=h[i]>=ef and c[i]<ef and bear
        reclaim_bull=c[i-1]<kij[i-1] and c[i]>kj and bull
        reclaim_bear=c[i-1]>kij[i-1] and c[i]<kj and bear
        bear_run=0
        for q in range(i-1,i-5,-1):
            if c[q]<o[q]: bear_run+=1
            else: break
        bull_run=0
        for q in range(i-1,i-5,-1):
            if c[q]>o[q]: bull_run+=1
            else: break
        pb_bull=1<=bear_run<=3 and bull and c[i]>h[i-1]
        pb_bear=1<=bull_run<=3 and bear and c[i]<l[i-1]
        rsi_ok=rsi[i]>=0 and rsi[i-1]>=0
        rsi_bull=rsi_ok and rsi[i-1]<=40.0 and rsi[i]>40.0
        rsi_bear=rsi_ok and rsi[i-1]>=60.0 and rsi[i]<60.0
        outside=h[i]>h[i-1] and l[i]<l[i-1]
        eng_bull=outside and bull; eng_bear=outside and bear
        pin_bull=rng>0 and low_w/rng>=0.60 and body/rng<=0.30
        pin_bear=rng>0 and up_w/rng>=0.60 and body/rng<=0.30
        maru=rng>0 and body/rng>=0.80 and body>=1.0*atr[i]
        maru_bull=maru and bull; maru_bear=maru and bear
        prev_inside=h[i-1]<h[i-2] and l[i-1]>l[i-2]
        mother=h[i-2]-l[i-2]
        mom_ok=True  # InpInsMinMom=0.0
        fakey_bull=prev_inside and mom_ok and l[i]<l[i-2] and c[i]>l[i-2] and bull
        fakey_bear=prev_inside and mom_ok and h[i]>h[i-2] and c[i]<h[i-2] and bear
        inside_up=c[i]>h[i-2]
        inside_dn=c[i]<l[i-2]
        ins_bull=prev_inside and mom_ok and inside_up and not (l[i]<l[i-2])
        ins_bear=prev_inside and mom_ok and inside_dn and not (h[i]>h[i-2])
        is_nr=False
        r1=h[i-1]-l[i-1]
        if r1>0:
            is_nr=all((h[i-k]-l[i-k])>r1 for k in range(2,8))
        nr_bull=is_nr and c[i]>h[i-1]
        nr_bear=is_nr and c[i]<l[i-1]

        pairs=[
            (kij_bull,kij_bear), (st_bnc_bull,st_bnc_bear),
            (ten_bull,ten_bear), (ema_bull,ema_bear),
            (reclaim_bull,reclaim_bear), (pb_bull,pb_bear),
            (rsi_bull,rsi_bear), (eng_bull,eng_bear),
            (pin_bull,pin_bear), (maru_bull,maru_bear),
            (fakey_bull,fakey_bear), (ins_bull,ins_bear),
            (nr_bull,nr_bear),
        ]
        for p,(buy_condition,sell_condition) in enumerate(pairs):
            sig[2+2*p]=allow_buy and sync_bull and buy_condition
            sig[3+2*p]=allow_sell and sync_bear and sell_condition

        # Source loops categories in this exact order and shares one busyEnd across all 28.
        for cat,active in enumerate(sig):
            if not active: continue
            direction="BUY" if cat%2==0 else "SELL"
            entry_idx=i+1
            entry=o[entry_idx]
            risk=1.5*atr[i]
            if risk<=0: continue
            reward=2.0*risk
            sl=entry-risk if direction=="BUY" else entry+risk
            tp=entry+reward if direction=="BUY" else entry-reward
            result,result_idx=_resolve(entry_idx,direction,sl,tp,candles)
            taken=entry_idx>busy_end
            if taken:
                busy_end=(2**31-1 if result==0 else result_idx)
                latest_traded[cat]=(i,entry_idx,entry,sl,tp,result,result_idx)
            records.append(Signal(symbol,cat,CATEGORY_NAMES[cat],CATEGORY_SHORT[cat],
                                  direction,i,candles[i].open_time,last-i,
                                  candles[entry_idx].open_time,entry,sl,tp,result,
                                  result_idx,taken,2.0))

    category_rows=[]
    for cat,name in enumerate(CATEGORY_NAMES):
        all_seq=[x for x in records if x.category_index==cat]
        traded_seq=[x for x in all_seq if x.traded]
        latest=latest_traded.get(cat)
        if latest:
            latest_signal_index,latest_entry_index=latest[0],latest[1]
            all_stats=_stats_as_of(all_seq,latest_signal_index,latest_entry_index,stats_n)
            traded_stats=_stats_as_of(traded_seq,latest_signal_index,latest_entry_index,stats_n)
        else:
            all_stats=_stats_for(all_seq,stats_n)
            traded_stats=_stats_for(traded_seq,stats_n)
        latest_obj=None
        if latest:
            ix,eix,entry,sl,tp,res,residx=latest
            state=("ENTER" if ix==last else ("OPEN" if res==0 else ("TP" if res>0 else "SL")))
            latest_obj={"signal_index":ix,"signal_time":candles[ix].open_time,
                        "bars_ago":last-ix,"entry_time":candles[eix].open_time,
                        "entry":entry,"stop_loss":sl,"take_profit":tp,
                        "state":state,"result":res}
        # InpWRBasis=WR_ALL, InpMinClosed=0, InpOnlyFresh=true, InpMinWR=40.
        qualified=(latest_obj is not None and latest_obj["bars_ago"]<=fresh_bars
                   and all_stats["closed"]>0 and all_stats["win_rate"]>=min_wr)
        category_rows.append({"category_index":cat,"category":name,
                              "short_name":CATEGORY_SHORT[cat],"direction":"BUY" if cat%2==0 else "SELL",
                              "all_stats":all_stats,"traded_stats":traded_stats,
                              "latest_traded_signal":latest_obj,"qualified":qualified})
    category_rows.sort(key=lambda x:(
        not x["qualified"],
        -(x["all_stats"]["win_rate"] if x["all_stats"]["win_rate"] is not None else 0.0),
        -x["all_stats"]["closed"],
        (x["latest_traded_signal"] or {}).get("bars_ago",9999),
        x["category_index"]))
    return {"symbol":symbol,"data_status":"ANALYZED",
            "closed_bars":closed_count,"closed_bars_available":closed_count,
            "closed_bars_used":closed_count,"history_capped_at_2000":(max_closed_bars==2000 and closed_count>=2000),
            "history_capped_at_requested_limit":closed_count>=max_closed_bars,
            "current_bar_available":True,
            "total_signal_events":len(records),"qualified_count":sum(x["qualified"] for x in category_rows),
            "categories":category_rows,"signals":[asdict(x) for x in records]}
