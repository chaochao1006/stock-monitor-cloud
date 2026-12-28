"""Daily bullish order blocks adapted from the supplied Wickline SMC script.
Original Smart Money Concepts © LuxAlgo, CC BY-NC-SA 4.0.
https://creativecommons.org/licenses/by-nc-sa/4.0/
Python adaptation: fixed ATR / High-Low defaults, no drawings, current status.
"""
from typing import NamedTuple

import numpy as np


class Block(NamedTuple):
    high: float
    low: float
    direction: int
    created: int


def active_blocks(frame, *, timeline=None):
    high, low, close = (frame[k].to_numpy(dtype=float) for k in ('High', 'Low', 'Close'))
    previous = np.r_[close[0], close[:-1]]
    tr = np.maximum(high-low, np.maximum(abs(high-previous), abs(low-previous)))
    atr = np.full(len(frame), np.nan)
    if len(frame) >= 200:
        atr[199] = sum(tr[:200])/200
        for i in range(200, len(frame)):
            atr[i] = .005*tr[i] + .995*atr[i-1]
    wide = high-low >= 2*atr
    parsed_high = np.where(wide, low, high)
    parsed_low = np.where(wide, high, low)

    if timeline is not None:
        timeline.update(visible=[[] for _ in high], lows=[[] for _ in high], breaks={}, atr=atr)

    def structure(length, swing=None):
        kind = 'Swing' if swing is None else 'Internal'
        levels = {1: np.nan, -1: np.nan}
        origins, crossed = {}, set()
        leg = 0
        blocks = []
        trace = []
        bias = 0
        for i in range(len(frame)):
            old = levels.copy()
            start = i-length
            if start >= 0:
                new_leg = leg
                if high[start] > high[start+1:i+1].max():
                    new_leg = 0
                elif low[start] < low[start+1:i+1].min():
                    new_leg = 1
                if new_leg != leg:
                    leg = new_leg
                    side = -1 if leg else 1
                    levels[side] = low[start] if leg else high[start]
                    origins[side] = start
                    crossed.discard(side)
                    if timeline is not None and side == -1:
                        timeline['lows'][i].append((kind+' Low',low[start]))
            trace.append(levels.copy())
            for side in (1, -1):
                if side in crossed or not (side*close[i] > side*levels[side]
                                           and side*close[i-1] <= side*old[side]):
                    continue
                if swing is not None:
                    outer = swing[i][side]
                    if not np.isfinite(outer) or levels[side] == outer:
                        continue
                crossed.add(side)
                if timeline is not None and swing is not None and side == 1:
                    timeline['breaks'][i] = 'CHoCH' if bias == -1 else 'BOS'
                bias = side
                j = origins[side]
                j += int(np.argmin(parsed_low[j:i]) if side==1 else np.argmax(parsed_high[j:i]))
                blocks.insert(0, Block(parsed_high[j], parsed_low[j], side, i))
                del blocks[100:]
            blocks = [b for b in blocks if (low[i]>=b.low if b.direction==1 else high[i]<=b.high)]
            if timeline is not None:
                timeline['visible'][i].extend((kind,b) for b in blocks[:5] if b.direction==1)
        # Wickline applies the display limit before separating bullish and bearish blocks.
        return trace, blocks[:5]

    trace, swing = structure(50)
    _, internal = structure(5, trace)
    return swing, internal


def status(blocks, index, low, high, close):
    bullish = [b for b in blocks if b.direction==1 and low>=b.low]
    def describe(label, b):
        bounds = [f'{p:.4f}'.rstrip('0').rstrip('.') for p in sorted((b.low,b.high))]
        return label + ' ' + '–'.join(bounds)
    for b in bullish:
        if min(b.low,b.high) <= close <= max(b.low,b.high):
            return describe('收盘在区内', b)
    for b in bullish:
        # An intraday retest needs a zone already known before today's session.
        if b.created < index and low <= max(b.low,b.high) and high >= min(b.low,b.high):
            return describe('触及后收回上方', b)
    if not bullish:
        return '无有效多头区'
    nearest = min(bullish, key=lambda b: min(abs(close-b.low), abs(close-b.high)))
    return describe('未触及', nearest)


def ob_status(frame):
    swing, internal = active_blocks(frame)
    last = frame.iloc[-1]
    args = (len(frame)-1, last.Low, last.High, last.Close)
    return {'swing_ob': status(swing,*args), 'internal_ob': status(internal,*args)}
