import ast
import io
import math
import re
import traceback
from contextlib import redirect_stdout, redirect_stderr

import numpy as np
import pandas as pd
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import streamlit as st

st.set_page_config(page_title="Python 通用互動回測與 K 線視覺化平台", layout="wide")

# =========================================================================
# 1. 內建指標與 Backtester 引擎（與原平台語法 100% 相容）
# =========================================================================
def SMA(series, n):
    s = pd.Series(series) if not isinstance(series, pd.Series) else series
    return s.rolling(int(n)).mean()

def EMA(series, n):
    s = pd.Series(series) if not isinstance(series, pd.Series) else series
    return s.ewm(span=int(n), adjust=False).mean()

def ATR(df_or_high, low=None, close=None, n=20, mode="ema"):
    if isinstance(df_or_high, pd.DataFrame):
        h, l, c = df_or_high["high"], df_or_high["low"], df_or_high["close"]
        period = int(low) if low is not None else int(n)
    else:
        h, l, c = pd.Series(df_or_high), pd.Series(low), pd.Series(close)
        period = int(n)
    prev_c = c.shift(1)
    tr = pd.concat([(h - l), (h - prev_c).abs(), (l - prev_c).abs()], axis=1).max(axis=1)
    return tr.rolling(period).mean() if str(mode).lower() == "sma" else tr.ewm(span=period, adjust=False).mean()

def NATR(df, n=20, mode="ema"):
    prev_c = df["close"].shift(1)
    tr = pd.concat([(df["high"] - df["low"]), (df["high"] - prev_c).abs(), (df["low"] - prev_c).abs()], axis=1).max(axis=1)
    tr_pct = (tr / prev_c.replace(0, np.nan)) * 100.0
    return tr_pct.rolling(int(n)).mean() if str(mode).lower() == "sma" else tr_pct.ewm(span=int(n), adjust=False).mean()

def CROSSOVER(a, b):
    sa = pd.Series(a) if not isinstance(a, pd.Series) else a
    sb = pd.Series(b) if not isinstance(b, pd.Series) else b
    return (sa > sb) & (sa.shift(1) <= sb.shift(1))

def CROSSUNDER(a, b):
    sa = pd.Series(a) if not isinstance(a, pd.Series) else a
    sb = pd.Series(b) if not isinstance(b, pd.Series) else b
    return (sa < sb) & (sa.shift(1) >= sb.shift(1))


class Backtester:
    def __init__(self, df, params):
        self._df = df
        self._params = params
        self._dates = df["date"].astype(str).tolist()
        self._closes = df["close"].astype(float).tolist()
        self._start = str(params.get("StartDate", ""))
        self._end = str(params.get("EndDate", "9999-12-31"))
        self._default_qty = float(params.get("OrderQty", 1) or 1)
        self.position = 0
        self.entry_price = 0.0
        self.entry_date = ""
        self.entry_bar = -1
        self.entry_label = ""
        self.entry_extra = {}
        self.qty = self._default_qty
        self.last_exit_bar = -9999
        self.regime = 0
        self._cur_bar = 0
        self._trades = []
        self._overlays = {}

    def _in_window(self, d):
        return (not self._start or d >= self._start) and (not self._end or d <= self._end)

    @property
    def hold_bars(self):
        return max(0, self._cur_bar - self.entry_bar) if self.position != 0 and self.entry_bar >= 0 else 0

    def plot(self, name, series, color=None, dash=False):
        if isinstance(series, (pd.Series, np.ndarray, list)):
            vals = [None if (v is None or (isinstance(v, float) and math.isnan(v))) else float(v) for v in pd.Series(series).tolist()]
        elif isinstance(series, dict):
            vals = {str(k): (None if (v is None or (isinstance(v, float) and math.isnan(v))) else float(v)) for k, v in series.items()}
        else:
            return
        self._overlays[str(name)] = {"values": vals, "color": color, "dash": bool(dash)}

    def close(self, i, price=None, label="平倉", extra=None):
        i = int(i)
        xd = self._dates[i]
        if self._end and xd > self._end:
            return
        self._cur_bar = i
        if self.position == 0:
            return
        xp = float(price) if price is not None else float(self._closes[i])
        side = "多" if self.position > 0 else "空"
        merged = dict(self.entry_extra)
        if isinstance(extra, dict):
            merged.update(extra)
        if self._in_window(self.entry_date) and self._in_window(xd):
            self._trades.append({
                "dir": side, "entry_date": self.entry_date, "entry_price": self.entry_price,
                "entry_label": self.entry_label or ("買進" if side == "多" else "放空"),
                "exit_date": xd, "exit_price": xp, "exit_label": str(label or "平倉"),
                "qty": self.qty, "extra": merged
            })
        self.position, self.entry_price, self.entry_date, self.entry_bar = 0, 0.0, "", -1
        self.entry_label, self.entry_extra, self.last_exit_bar, self.regime = "", {}, i, 0

    def buy(self, i, price=None, qty=None, label="買進", extra=None):
        i = int(i)
        ed = self._dates[i]
        if (self._end and ed > self._end) or (self._start and ed < self._start):
            return
        self._cur_bar = i
        ep = float(price) if price is not None else float(self._closes[i])
        if self.position < 0:
            self.close(i, price=ep, label=label, extra=extra)
        if self.position == 0:
            self.position, self.entry_price, self.entry_date, self.entry_bar = 1, ep, ed, i
            self.entry_label = str(label or "買進")
            self.entry_extra = dict(extra) if isinstance(extra, dict) else {}
            self.qty = float(qty) if qty is not None else self._default_qty

    def short(self, i, price=None, qty=None, label="放空", extra=None):
        i = int(i)
        ed = self._dates[i]
        if (self._end and ed > self._end) or (self._start and ed < self._start):
            return
        self._cur_bar = i
        ep = float(price) if price is not None else float(self._closes[i])
        if self.position > 0:
            self.close(i, price=ep, label=label, extra=extra)
        if self.position == 0:
            self.position, self.entry_price, self.entry_date, self.entry_bar = -1, ep, ed, i
            self.entry_label = str(label or "放空")
            self.entry_extra = dict(extra) if isinstance(extra, dict) else {}
            self.qty = float(qty) if qty is not None else self._default_qty

    def finalize(self):
        open_pos = None
        if self.position != 0 and self._in_window(self.entry_date):
            open_pos = {
                "dir": "多" if self.position > 0 else "空", "entry_date": self.entry_date,
                "entry_price": self.entry_price, "entry_label": self.entry_label,
                "qty": self.qty, "extra": self.entry_extra
            }
        return {"trades": self._trades, "open_position": open_pos, "overlays": self._overlays}


DEFAULT_PY_CODE = '''PARAMS = {
    "Fast_MA": {"value": 5, "label": "短均線期數", "min": 2, "max": 60, "step": 1},
    "Slow_MA": {"value": 20, "label": "長均線期數", "min": 3, "max": 240, "step": 1},
    "StopLoss_Pct": {"value": 5.0, "label": "硬停損 % (0=關閉)", "min": 0.0, "max": 30.0, "step": 0.5},
    "Allow_Short": {"value": False, "label": "死叉反手做空"}
}

def strategy(bt, df, index_df, params):
    fast = SMA(df["close"], params["Fast_MA"])
    slow = SMA(df["close"], params["Slow_MA"])
    gc = CROSSOVER(fast, slow)
    dc = CROSSUNDER(fast, slow)
    sl_pct = float(params["StopLoss_Pct"])

    bt.plot(f"{int(params['Fast_MA'])}MA", fast, color="#f59e0b")
    bt.plot(f"{int(params['Slow_MA'])}MA", slow, color="#3b82f6")

    for i in range(1, len(df)):
        o = float(df["open"].iloc[i])
        h = float(df["high"].iloc[i])
        l = float(df["low"].iloc[i])

        if bt.position > 0 and sl_pct > 0:
            sl_px = bt.entry_price * (1 - sl_pct / 100.0)
            if l <= sl_px:
                bt.close(i, price=min(o, sl_px), label="多單硬停損")
                continue
        elif bt.position < 0 and sl_pct > 0:
            sl_px = bt.entry_price * (1 + sl_pct / 100.0)
            if h >= sl_px:
                bt.close(i, price=max(o, sl_px), label="空單硬停損")
                continue

        if gc.iloc[i - 1]:
            bt.buy(i, price=o, label="均線黃金交叉")
        elif dc.iloc[i - 1]:
            if params["Allow_Short"]:
                bt.short(i, price=o, label="均線死亡交叉反手空")
            elif bt.position > 0:
                bt.close(i, price=o, label="均線死亡交叉平倉")
'''

# =========================================================================
# 2. 資料解析輔助函式（支援 XQ / TEJ / UTF-8 / Big5 / 多工作表）
# =========================================================================
def _norm_col(k):
    return re.sub(r"[\s()（）]", "", str(k or "")).lower()

def _find_col(cols, cands):
    norm_map = {_norm_col(c): c for c in cols}
    for cand in cands:
        t = _norm_col(cand)
        if t in norm_map:
            return norm_map[t]
    for cand in cands:
        t = _norm_col(cand)
        for nk, orig in norm_map.items():
            if t in nk:
                return orig
    return None

def _parse_date_series(s):
    def _conv(v):
        if pd.isna(v):
            return ""
        if isinstance(v, (pd.Timestamp, np.datetime64)):
            return pd.Timestamp(v).strftime("%Y-%m-%d")
        txt = str(v).strip().replace("/", "-").replace(".", "-")
        if re.match(r"^\d{8}$", txt):
            return f"{txt[:4]}-{txt[4:6]}-{txt[6:8]}"
        m = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})", txt)
        if m:
            return f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
        try:
            return pd.to_datetime(v).strftime("%Y-%m-%d")
        except Exception:
            return ""
    return s.map(_conv)

def _extract_df_grouped(df, fallback_name):
    if df is None or df.empty:
        return {}
    cols = list(df.columns)
    c_date = _find_col(cols, ["時間", "年月日", "交易日期", "日期", "date", "datetime"])
    c_open = _find_col(cols, ["開盤價元", "開盤價", "開盤", "open"])
    c_high = _find_col(cols, ["最高價元", "最高價", "最高", "high"])
    c_low = _find_col(cols, ["最低價元", "最低價", "最低", "low"])
    c_close = _find_col(cols, ["收盤價元", "收盤價", "收盤", "close"])
    c_vol = _find_col(cols, ["成交量張", "成交量", "成交股數", "總量", "volume"])
    c_sym = _find_col(cols, ["證券代碼", "股票代碼", "商品代碼", "代碼", "symbol", "ticker"])
    c_name = _find_col(cols, ["簡稱", "證券名稱", "商品名稱", "名稱", "name"])
    if not c_date or not c_close:
        return {}

    out = pd.DataFrame()
    out["date"] = _parse_date_series(df[c_date])
    out["close"] = pd.to_numeric(df[c_close].astype(str).str.replace(",", "", regex=False), errors="coerce")
    out["open"] = pd.to_numeric(df[c_open].astype(str).str.replace(",", "", regex=False), errors="coerce") if c_open else out["close"]
    out["high"] = pd.to_numeric(df[c_high].astype(str).str.replace(",", "", regex=False), errors="coerce") if c_high else out[["open", "close"]].max(axis=1)
    out["low"] = pd.to_numeric(df[c_low].astype(str).str.replace(",", "", regex=False), errors="coerce") if c_low else out[["open", "close"]].min(axis=1)
    out["volume"] = pd.to_numeric(df[c_vol].astype(str).str.replace(",", "", regex=False), errors="coerce").fillna(0) if c_vol else 0.0

    if c_sym:
        sym_s = df[c_sym].fillna("").astype(str).str.strip()
        if c_name:
            nm_s = df[c_name].fillna("").astype(str).str.strip()
            out["_sym"] = [f"{a} {b}".strip() if (a and b and b not in a) else (a or fallback_name) for a, b in zip(sym_s, nm_s)]
        else:
            out["_sym"] = [a if a else fallback_name for a in sym_s]
    else:
        out["_sym"] = fallback_name

    out = out[(out["date"] != "") & (out["close"] > 0)].dropna(subset=["close"])
    out["open"] = out["open"].fillna(out["close"])
    out["high"] = out["high"].fillna(out[["open", "close"]].max(axis=1))
    out["low"] = out["low"].fillna(out[["open", "close"]].min(axis=1))

    grouped = {}
    for sym, grp in out.groupby("_sym"):
        g = grp.drop(columns=["_sym"]).drop_duplicates(subset=["date"], keep="last").sort_values("date").reset_index(drop=True)
        grouped[str(sym)] = g
    return grouped

def read_uploaded_files(files):
    merged = {}
    for f in files:
        raw_bytes = f.getvalue()
        base = re.sub(r"\.[^.]+$", "", f.name)
        if re.search(r"\.(csv|txt)$", f.name, re.I):
            df = None
            for enc in ("utf-8-sig", "utf-8", "cp950", "big5"):
                try:
                    df = pd.read_csv(io.BytesIO(raw_bytes), encoding=enc)
                    break
                except Exception:
                    continue
            if df is not None:
                for sym, g in _extract_df_grouped(df, base).items():
                    merged[sym] = pd.concat([merged.get(sym), g]).drop_duplicates("date", keep="last").sort_values("date").reset_index(drop=True)
        else:
            xls = pd.ExcelFile(io.BytesIO(raw_bytes))
            for sn in xls.sheet_names:
                df = xls.parse(sn)
                fb = sn if (len(xls.sheet_names) > 1 or (sn and sn != "Sheet1")) else base
                for sym, g in _extract_df_grouped(df, fb).items():
                    merged[sym] = pd.concat([merged.get(sym), g]).drop_duplicates("date", keep="last").sort_values("date").reset_index(drop=True)
    return merged

# =========================================================================
# 3. 策略執行與 19 項 KPI 報表建構
# =========================================================================
def parse_params_ast(code_str):
    try:
        tree = ast.parse(code_str)
        for node in tree.body:
            if isinstance(node, ast.Assign):
                for tgt in node.targets:
                    if isinstance(tgt, ast.Name) and tgt.id == "PARAMS":
                        val = ast.literal_eval(node.value)
                        if isinstance(val, dict):
                            return val, None
        return {}, None
    except Exception as e:
        return {}, str(e)

def exec_strategy_code(code_str, df, index_df, params):
    ns = {
        "__builtins__": __builtins__, "pd": pd, "np": np, "math": math,
        "SMA": SMA, "EMA": EMA, "ATR": ATR, "NATR": NATR,
        "CROSSOVER": CROSSOVER, "CROSSUNDER": CROSSUNDER, "Backtester": Backtester,
    }
    buf = io.StringIO()
    with redirect_stdout(buf), redirect_stderr(buf):
        exec(code_str, ns)
        if "strategy" in ns and callable(ns["strategy"]):
            bt = Backtester(df, params)
            ns["strategy"](bt, df, index_df, params)
            res = bt.finalize()
        elif "run_strategy" in ns and callable(ns["run_strategy"]):
            raw = ns["run_strategy"](df, index_df, params)
            if isinstance(raw, list):
                res = {"trades": raw, "open_position": None, "overlays": {}}
            else:
                res = {
                    "trades": raw.get("trades", []),
                    "open_position": raw.get("open_position"),
                    "overlays": raw.get("overlays", {}),
                }
        else:
            raise ValueError("找不到入口函式：請定義 def strategy(bt, df, index_df, params): 或 def run_strategy(df, index_df, params):")
    return res, buf.getvalue()

def _calc_leg_fee(amt, rate, min20):
    if rate <= 0 or amt <= 0:
        return 0.0
    return max(20.0, amt * rate) if min20 else amt * rate

def build_report(raw_res, full_df, params, run_id):
    start, end = params["StartDate"], params["EndDate"]
    sub = full_df[(full_df["date"] >= start) & (full_df["date"] <= end)].copy().reset_index(drop=True)
    if len(sub) < 2:
        raise ValueError("所選回測區間內有效 K 線不足 2 根。")

    full_date_to_idx = {d: i for i, d in enumerate(full_df["date"].tolist())}
    sub_date_to_idx = {d: i for i, d in enumerate(sub["date"].tolist())}

    is_zero = params["AssetType"] == "zero"
    fee_rate = 0.0 if is_zero else 0.001425 * (params["FeeDiscount"] / 10.0)
    base_tax = 0.0 if is_zero else params["TaxPct"] / 100.0
    dt_tax = 0.0 if is_zero else params["DaytradeTaxPct"] / 100.0
    borrow_rate = 0.0008 if (not is_zero and params["ShortBorrowFee"]) else 0.0

    valid_trades = []
    inferred_open = None
    for rt in raw_res.get("trades", []):
        ed = str(rt.get("entry_date", ""))[:10]
        xd = str(rt.get("exit_date", ""))[:10]
        side = "空" if rt.get("dir") in ("空", "short", "sell", "S", -1, "-1") else "多"
        ep, xp = float(rt.get("entry_price", 0)), float(rt.get("exit_price", 0))
        qty = float(rt.get("qty") or params["OrderQty"])

        if ed in sub_date_to_idx and xd > end and ep > 0:
            inferred_open = {"dir": side, "entry_date": ed, "entry_price": ep, "entry_label": rt.get("entry_label"), "qty": qty, "extra": rt.get("extra")}
            continue
        if ed not in sub_date_to_idx or xd not in sub_date_to_idx:
            continue
        e_idx, x_idx = sub_date_to_idx[ed], sub_date_to_idx[xd]
        if x_idx < e_idx or ep <= 0 or xp <= 0:
            continue

        shares = qty * 1000.0
        entry_amt, exit_amt = ep * shares, xp * shares
        use_dt = (not is_zero) and params["AutoDaytradeTax"] and (params["AssetType"] != "etf") and (ed == xd)
        tax_rate = dt_tax if use_dt else base_tax

        if side == "多":
            e_fee = _calc_leg_fee(entry_amt, fee_rate, params["MinFee20"])
            x_fee = _calc_leg_fee(exit_amt, fee_rate, params["MinFee20"])
            tax_ntd = exit_amt * tax_rate
            gross = exit_amt - entry_amt
        else:
            e_fee = _calc_leg_fee(entry_amt, fee_rate, params["MinFee20"]) + entry_amt * borrow_rate
            x_fee = _calc_leg_fee(exit_amt, fee_rate, params["MinFee20"])
            tax_ntd = entry_amt * tax_rate
            gross = entry_amt - exit_amt

        cost_ntd = e_fee + x_fee + tax_ntd
        net_pnl = gross - cost_ntd
        valid_trades.append({
            "no": 0, "dir": side, "entryDate": ed, "entryPrice": ep,
            "entryLabel": str(rt.get("entry_label") or ("多單進場" if side == "多" else "空單進場")),
            "exitDate": xd, "exitPrice": xp,
            "exitLabel": str(rt.get("exit_label") or ("多單出場" if side == "多" else "空單回補")),
            "entryIdx": e_idx, "exitIdx": x_idx, "holdBars": max(1, x_idx - e_idx),
            "qty": qty, "costNtd": cost_ntd, "retPct": (net_pnl / entry_amt) * 100.0,
            "pnlNtd": net_pnl, "cumEq": 1.0,
            "extra": rt.get("extra") if isinstance(rt.get("extra"), dict) else {},
        })

    valid_trades.sort(key=lambda t: (t["exitIdx"], t["entryIdx"]))
    eq_acc = 1.0
    for idx, t in enumerate(valid_trades, 1):
        t["no"] = idx
        eq_acc *= (1.0 + t["retPct"] / 100.0)
        t["cumEq"] = eq_acc

    open_pos = None
    raw_open = raw_res.get("open_position") or inferred_open
    if isinstance(raw_open, dict):
        ed = str(raw_open.get("entry_date", ""))[:10]
        ep = float(raw_open.get("entry_price", 0))
        if ed in sub_date_to_idx and ep > 0:
            side = "空" if raw_open.get("dir") in ("空", "short", "sell", "S", -1, "-1") else "多"
            last_row = sub.iloc[-1]
            qty = float(raw_open.get("qty") or params["OrderQty"])
            e_amt, l_amt = ep * qty * 1000.0, float(last_row["close"]) * qty * 1000.0
            est_cost = _calc_leg_fee(e_amt, fee_rate, params["MinFee20"]) + _calc_leg_fee(l_amt, fee_rate, params["MinFee20"]) + ((l_amt if side == "多" else e_amt) * base_tax)
            un_pnl = ((l_amt - e_amt) if side == "多" else (e_amt - l_amt)) - est_cost
            open_pos = {
                "dir": side, "entryDate": ed, "entryPrice": ep,
                "entryLabel": str(raw_open.get("entry_label") or ("多單持有中" if side == "多" else "空單持有中")),
                "entryIdx": sub_date_to_idx[ed], "lastDate": last_row["date"],
                "lastPrice": float(last_row["close"]), "qty": qty,
                "unRet": (un_pnl / e_amt) * 100.0, "unPnl": un_pnl,
            }

    # 逐日 MTM 淨值與回撤
    realized_eq, tr_ptr, peak_eq, peak_bh = 1.0, 0, 1.0, 1.0
    long_days, short_days = 0, 0
    first_c = float(sub["close"].iloc[0])
    eq_list, bh_list, dd_list, bh_dd_list = [], [], [], []

    for i in range(len(sub)):
        c_px = float(sub["close"].iloc[i])
        while tr_ptr < len(valid_trades) and valid_trades[tr_ptr]["exitIdx"] <= i:
            realized_eq *= (1.0 + valid_trades[tr_ptr]["retPct"] / 100.0)
            tr_ptr += 1
        act = None
        if tr_ptr < len(valid_trades) and valid_trades[tr_ptr]["entryIdx"] <= i < valid_trades[tr_ptr]["exitIdx"]:
            act = valid_trades[tr_ptr]
        elif open_pos and open_pos["entryIdx"] <= i:
            act = open_pos

        mtm_eq = realized_eq
        if act:
            if act["dir"] == "多":
                mtm_eq = realized_eq * (c_px / act["entryPrice"])
                long_days += 1
            else:
                mtm_eq = realized_eq * (1.0 + (act["entryPrice"] - c_px) / act["entryPrice"])
                short_days += 1

        bh_eq = c_px / first_c
        peak_eq, peak_bh = max(peak_eq, mtm_eq), max(peak_bh, bh_eq)
        eq_list.append(mtm_eq)
        bh_list.append(bh_eq)
        dd_list.append((mtm_eq / peak_eq - 1.0) * 100.0)
        bh_dd_list.append((bh_eq / peak_bh - 1.0) * 100.0)

    sub["eq"] = eq_list
    sub["bhEq"] = bh_list
    sub["dd"] = dd_list
    sub["bhDd"] = bh_dd_list
    sub["fullIdx"] = [full_date_to_idx[d] for d in sub["date"]]

    # 對齊疊加線
    aligned_ov = {}
    for nm, ov in (raw_res.get("overlays") or {}).items():
        vals = ov.get("values") if isinstance(ov, dict) else ov
        color = ov.get("color") if isinstance(ov, dict) else None
        dash = bool(ov.get("dash")) if isinstance(ov, dict) else False
        mapped = []
        if isinstance(vals, (list, pd.Series, np.ndarray)):
            v_list = list(vals)
            for fi in sub["fullIdx"]:
                mapped.append(float(v_list[fi]) if 0 <= fi < len(v_list) and v_list[fi] is not None and not pd.isna(v_list[fi]) else None)
        elif isinstance(vals, dict):
            for d in sub["date"]:
                v = vals.get(d)
                mapped.append(float(v) if v is not None and not pd.isna(v) else None)
        if mapped:
            aligned_ov[nm] = {"values": mapped, "color": color, "dash": dash}

    # 19 項 KPI
    n = len(valid_trades)
    rets = [t["retPct"] for t in valid_trades]
    wins = [r for r in rets if r > 0]
    losses = [r for r in rets if r <= 0]
    sum_win, sum_loss = sum(wins), abs(sum(losses))
    end_eq, end_bh = eq_list[-1], bh_list[-1]
    yrs = max(1 / 252.0, len(sub) / 252.0)
    total_ret = (end_eq - 1.0) * 100.0
    cagr = (max(1e-6, end_eq) ** (1.0 / yrs) - 1.0) * 100.0
    mdd = min(0.0, min(dd_list))
    bh_ret = (end_bh - 1.0) * 100.0
    bh_cagr = (max(1e-6, end_bh) ** (1.0 / yrs) - 1.0) * 100.0
    bh_mdd = min(0.0, min(bh_dd_list))

    d_rets = np.diff(eq_list) / np.array(eq_list[:-1])
    mean_dr = float(np.mean(d_rets)) if len(d_rets) else 0.0
    std_dr = float(np.std(d_rets, ddof=1)) if len(d_rets) > 1 else 0.0
    down_dev = float(np.sqrt(np.mean(np.minimum(0.0, d_rets) ** 2))) if len(d_rets) else 0.0
    pos_dr = float(np.sum(d_rets[d_rets > 0])) if len(d_rets) else 0.0
    neg_dr = float(abs(np.sum(d_rets[d_rets < 0]))) if len(d_rets) else 0.0

    max_cw = max_cl = cw = cl = 0
    for r in rets:
        if r > 0:
            cw += 1; cl = 0; max_cw = max(max_cw, cw)
        else:
            cl += 1; cw = 0; max_cl = max(max_cl, cl)

    metrics = {
        "交易次數": f"{n} 筆 (多{sum(t['dir']=='多' for t in valid_trades)}/空{sum(t['dir']=='空' for t in valid_trades)})",
        "平均單筆淨報酬": f"{(np.mean(rets) if n else 0.0):+.2f}%",
        "逐日複利總報酬率": f"{total_ret:+.2f}%",
        "複利年報酬率 (CAGR)": f"{cagr:+.2f}%",
        "逐日最大回撤 (MDD)": f"{mdd:.2f}%",
        "勝率": f"{(len(wins)/n*100 if n else 0.0):.2f}% ({len(wins)}勝/{len(losses)}敗)",
        "均勝 / 均敗": f"{(sum_win/len(wins) if wins else 0.0):+.2f}% / {(sum(losses)/len(losses) if losses else 0.0):+.2f}%",
        "賺賠比 (Payoff)": f"{((sum_win/len(wins))/(sum_loss/len(losses)) if wins and losses and sum_loss>0 else 0.0):.2f}",
        "獲利因子 (PF)": f"{(sum_win/sum_loss if sum_loss>0 else (99.99 if sum_win>0 else 0.0)):.2f}",
        "Sharpe Ratio": f"{(mean_dr/std_dr*math.sqrt(252) if std_dr>0 else 0.0):.2f}",
        "Sortino Ratio": f"{(mean_dr/down_dev*math.sqrt(252) if down_dev>0 else 0.0):.2f}",
        "Calmar Ratio": f"{(cagr/abs(mdd) if mdd<0 else 0.0):.2f}",
        "Omega Ratio": f"{(pos_dr/neg_dr if neg_dr>0 else 0.0):.2f}",
        "平均持有交易日": f"{(np.mean([t['holdBars'] for t in valid_trades]) if n else 0.0):.1f} 日",
        "累計交易稅費 (元)": f"{round(sum(t['costNtd'] for t in valid_trades)):,} 元",
        "累計淨損益 (元)": f"{round(sum(t['pnlNtd'] for t in valid_trades)):+,} 元",
        "最大連勝 / 連敗": f"{max_cw} 連勝 / {max_cl} 連敗",
        "多空曝險佔比": f"{(long_days+short_days)/len(sub)*100:.1f}% (多{long_days/len(sub)*100:.1f}%/空{short_days/len(sub)*100:.1f}%)",
        "Buy & Hold 對照": f"{bh_ret:+.2f}% (CAGR {bh_cagr:+.2f}% / MDD {bh_mdd:.2f}%)",
    }

    return {
        "runId": run_id, "params": params, "sub": sub, "trades": valid_trades,
        "openPos": open_pos, "overlays": aligned_ov, "metrics": metrics,
        "rawNum": {"totalRet": total_ret, "cagr": cagr, "mdd": mdd, "bhRet": bh_ret, "bhMdd": bh_mdd},
    }

# =========================================================================
# 4. Session State 初始化
# =========================================================================
for k, v in {
    "stocks": {}, "index_df": pd.DataFrame(columns=["date", "open", "high", "low", "close", "volume"]),
    "strategy_code": DEFAULT_PY_CODE, "current_res": None, "prev_res": None,
    "pinned": False, "run_history": [], "custom_mas": [], "last_stdout": "",
}.items():
    if k not in st.session_state:
        st.session_state[k] = v

st.title("📈 Python 原生互動回測與 K 線視覺化平台")
st.caption("純伺服器原生 Python 運算（零載入等待）｜支援 Backtester / run_strategy 雙模式、台股法定稅費、自訂均線、前方案比較與 Excel 匯出")

# =========================================================================
# STEP 01: 上傳資料
# =========================================================================
with st.expander("STEP 01｜上傳歷史行情資料（Excel / CSV）", expanded=not bool(st.session_state.stocks)):
    c1, c2 = st.columns([1.3, 1])
    with c1:
        stock_files = st.file_uploader("📂 上傳股票 / ETF 歷史日線檔（可多檔）", type=["xlsx", "xls", "csv"], accept_multiple_files=True)
        if stock_files:
            parsed = read_uploaded_files(stock_files)
            st.session_state.stocks.update(parsed)
            st.success(f"已載入 {len(st.session_state.stocks)} 檔標的：{', '.join(sorted(st.session_state.stocks.keys()))}")
    with c2:
        idx_file = st.file_uploader("📈 上傳大盤加權指數檔（選填・供 index_df 濾網用）", type=["xlsx", "xls", "csv"])
        if idx_file:
            idx_parsed = read_uploaded_files([idx_file])
            if idx_parsed:
                st.session_state.index_df = next(iter(idx_parsed.values()))
                st.success(f"大盤指數已載入（{len(st.session_state.index_df)} 日）")

# =========================================================================
# STEP 02: Python 策略編輯器
# =========================================================================
with st.expander("STEP 02｜Python 策略程式碼", expanded=False):
    col_n, col_up = st.columns([1, 1])
    strategy_name = col_n.text_input("策略名稱", value="通用雙均線範例")
    py_up = col_up.file_uploader("匯入 .py 策略檔", type=["py", "txt"])
    if py_up:
        st.session_state.strategy_code = py_up.getvalue().decode("utf-8", errors="ignore")
    st.session_state.strategy_code = st.text_area("策略程式碼", value=st.session_state.strategy_code, height=320)

# =========================================================================
# STEP 03 & STEP 04: 稅費、標的、日期與動態 PARAMS
# =========================================================================
st.subheader("STEP 03 & 04｜交易成本、標的區間與策略參數")
if not st.session_state.stocks:
    st.info("請先於 STEP 01 上傳至少一份股票 / ETF 行情檔。")
    st.stop()

sym_list = sorted(st.session_state.stocks.keys())
t1, t2, t3 = st.columns([1.5, 1, 1])
selected_sym = t1.selectbox("選擇回測標的", sym_list)
full_df = st.session_state.stocks[selected_sym]
min_d, max_d = full_df["date"].iloc[0], full_df["date"].iloc[-1]
start_date = t2.date_input("開始日期", value=pd.to_datetime(min_d).date(), min_value=pd.to_datetime(min_d).date(), max_value=pd.to_datetime(max_d).date())
end_date = t3.date_input("結束日期", value=pd.to_datetime(max_d).date(), min_value=pd.to_datetime(min_d).date(), max_value=pd.to_datetime(max_d).date())

# 自動偵測 ETF / 一般股稅率
is_etf_default = bool(re.match(r"^00\d+", selected_sym) or re.search(r"(ETF|正2|反1)", selected_sym, re.I))
c_q, c_m, c_f, c_t, c_dt = st.columns(5)
order_qty = c_q.number_input("進場張數", min_value=0.1, value=1.0, step=0.5)
asset_mode = c_m.selectbox("稅率規則", ["etf", "stock", "custom", "zero"], index=0 if is_etf_default else 1,
                           format_func=lambda x: {"etf": "ETF (0.10%)", "stock": "一般股 (0.30%)", "custom": "自訂固定", "zero": "0 成本"}[x])
fee_disc = c_f.number_input("手續費折數 (10=0.1425%)", min_value=0.0, max_value=10.0, value=0.0 if asset_mode == "zero" else 10.0, step=0.5)
tax_pct = c_t.number_input("波段證交稅 (%)", min_value=0.0, max_value=5.0, value={"etf": 0.10, "stock": 0.30, "custom": 0.30, "zero": 0.0}[asset_mode], step=0.05)
dt_tax_pct = c_dt.number_input("當沖證交稅 (%)", min_value=0.0, max_value=5.0, value={"etf": 0.10, "stock": 0.15, "custom": 0.15, "zero": 0.0}[asset_mode], step=0.05)

chk1, chk2, chk3 = st.columns(3)
auto_dt = chk1.checkbox("一般股同日當沖減半", value=(asset_mode == "stock"))
short_borrow = chk2.checkbox("空單加計融券費 (0.08%)", value=False)
min_fee20 = chk3.checkbox("單邊最低手續費 20 元", value=False)

# 動態解析 PARAMS
schema, ast_err = parse_params_ast(st.session_state.strategy_code)
if ast_err:
    st.error(f"PARAMS 解析錯誤：{ast_err}")
custom_params = {}
if schema:
    p_cols = st.columns(min(4, len(schema)))
    for idx, (k, raw_cfg) in enumerate(schema.items()):
        cfg = raw_cfg if isinstance(raw_cfg, dict) else {"value": raw_cfg}
        lbl = f"{cfg.get('label', k)} ({k})"
        val = cfg.get("value")
        with p_cols[idx % len(p_cols)]:
            if isinstance(cfg.get("options"), list):
                opts = cfg["options"]
                custom_params[k] = st.selectbox(lbl, opts, index=opts.index(val) if val in opts else 0)
            elif isinstance(val, bool):
                custom_params[k] = st.checkbox(lbl, value=val)
            elif isinstance(val, int):
                custom_params[k] = st.number_input(lbl, value=int(val), min_value=int(cfg.get("min", -999999)), max_value=int(cfg.get("max", 999999)), step=int(cfg.get("step", 1)))
            elif isinstance(val, float):
                custom_params[k] = st.number_input(lbl, value=float(val), min_value=float(cfg.get("min", -1e9)), max_value=float(cfg.get("max", 1e9)), step=float(cfg.get("step", 0.1)))
            else:
                custom_params[k] = st.text_input(lbl, value=str(val or ""))

run_col, pin_col = st.columns([1, 1])
if run_col.button("▶ 執行回測", type="primary", use_container_width=True):
    run_params = {
        **custom_params,
        "StrategyName": strategy_name, "Symbol": selected_sym,
        "StartDate": str(start_date), "EndDate": str(end_date),
        "OrderQty": order_qty, "AssetType": asset_mode, "FeeDiscount": fee_disc,
        "TaxPct": tax_pct, "DaytradeTaxPct": dt_tax_pct,
        "AutoDaytradeTax": auto_dt, "ShortBorrowFee": short_borrow, "MinFee20": min_fee20,
    }
    try:
        raw_res, stdout_txt = exec_strategy_code(st.session_state.strategy_code, full_df, st.session_state.index_df, run_params)
        report = build_report(raw_res, full_df, run_params, len(st.session_state.run_history) + 1)
        if st.session_state.current_res and not st.session_state.pinned:
            st.session_state.prev_res = st.session_state.current_res
        st.session_state.current_res = report
        st.session_state.run_history.append(report)
        st.session_state.last_stdout = stdout_txt
    except Exception:
        st.error("策略執行失敗：")
        st.code(traceback.format_exc())

if pin_col.button("📌 取消釘選基準" if st.session_state.pinned else "📌 釘選目前為比較基準", use_container_width=True, disabled=st.session_state.current_res is None):
    if not st.session_state.pinned:
        st.session_state.prev_res = st.session_state.current_res
        st.session_state.pinned = True
    else:
        st.session_state.pinned = False
    st.rerun()

if st.session_state.last_stdout:
    with st.expander("Python print 輸出紀錄"):
        st.code(st.session_state.last_stdout)

res = st.session_state.current_res
if not res:
    st.stop()

# =========================================================================
# STEP 05: 19 項 KPI 與前一方案比較
# =========================================================================
st.divider()
st.subheader(f"STEP 05｜績效統計面板（方案 #{res['runId']}）與前方案對照")
m_items = list(res["metrics"].items())
for i in range(0, len(m_items), 4):
    cols = st.columns(4)
    for j, (k, v) in enumerate(m_items[i:i+4]):
        cols[j].metric(k, v)

prev = st.session_state.prev_res
if prev and prev["runId"] != res["runId"]:
    with st.expander(f"📊 並排比較：目前方案 #{res['runId']} vs 基準方案 #{prev['runId']}", expanded=True):
        cmp_df = pd.DataFrame([
            {"指標": k, f"基準 #{prev['runId']}": prev["metrics"][k], f"目前 #{res['runId']}": res["metrics"][k]}
            for k in res["metrics"].keys()
        ])
        st.dataframe(cmp_df, use_container_width=True, hide_index=True)

# =========================================================================
# STEP 06: 互動 K 線圖（含自訂均線與 🔥/❄️ 進出場）
# =========================================================================
st.divider()
st.subheader("STEP 06｜互動 K 線進出場檢視（🔥 多單 / ❄️ 空單・自訂均線）")
ma_c1, ma_c2, ma_c3 = st.columns([1, 1, 2])
ma_type = ma_c1.selectbox("均線類型", ["SMA", "EMA"])
ma_periods = ma_c2.multiselect("快速疊加均線期數", [5, 10, 20, 60, 120, 240], default=[5, 20])
show_strat_ov = ma_c3.checkbox("顯示策略 bt.plot() 疊加線", value=True)

sub = res["sub"]
fig_k = make_subplots(rows=2, cols=1, shared_xaxes=True, vertical_spacing=0.03, row_heights=[0.8, 0.2])
fig_k.add_trace(go.Candlestick(
    x=sub["date"], open=sub["open"], high=sub["high"], low=sub["low"], close=sub["close"],
    increasing_line_color="#ef4444", decreasing_line_color="#22c55e", name=selected_sym
), row=1, col=1)
fig_k.add_trace(go.Bar(
    x=sub["date"], y=sub["volume"],
    marker_color=["rgba(239,68,68,0.45)" if c >= o else "rgba(34,197,94,0.45)" for o, c in zip(sub["open"], sub["close"])],
    name="成交量"
), row=2, col=1)

if show_strat_ov:
    for nm, ov in res["overlays"].items():
        fig_k.add_trace(go.Scatter(
            x=sub["date"], y=ov["values"], mode="lines", name=nm,
            line=dict(color=ov.get("color"), width=1.5, dash="dash" if ov.get("dash") else "solid")
        ), row=1, col=1)

for p in ma_periods:
    s_full = SMA(full_df["close"], p) if ma_type == "SMA" else EMA(full_df["close"], p)
    s_sub = [s_full.iloc[fi] for fi in sub["fullIdx"]]
    fig_k.add_trace(go.Scatter(x=sub["date"], y=s_sub, mode="lines", name=f"{ma_type}{p}", line=dict(width=1.4)), row=1, col=1)

# 進出場標記
for side, sym_in, sym_out, col_m, icon in [("多", "triangle-up", "triangle-down", "#ef4444", "🔥"), ("空", "triangle-down", "triangle-up", "#38bdf8", "❄️")]:
    ts = [t for t in res["trades"] if t["dir"] == side]
    if ts:
        fig_k.add_trace(go.Scatter(
            x=[t["entryDate"] for t in ts], y=[t["entryPrice"] for t in ts], mode="markers",
            marker=dict(symbol=sym_in, size=11, color=col_m, line=dict(color="white", width=1)),
            text=[f"{icon} #{t['no']} {side}單進場 @ {t['entryPrice']:.2f}<br>{t['entryLabel']}" for t in ts],
            hoverinfo="text+x", name=f"{icon} {side}單進場"
        ), row=1, col=1)
        fig_k.add_trace(go.Scatter(
            x=[t["exitDate"] for t in ts], y=[t["exitPrice"] for t in ts], mode="markers",
            marker=dict(symbol=sym_out, size=10, color="rgba(0,0,0,0)", line=dict(color=col_m, width=2)),
            text=[f"{icon} #{t['no']} {side}單出場 @ {t['exitPrice']:.2f}<br>{t['exitLabel']}<br>淨報酬：{t['retPct']:+.2f}%" for t in ts],
            hoverinfo="text+x", name=f"{icon} {side}單出場"
        ), row=1, col=1)

fig_k.update_layout(height=600, template="plotly_dark", xaxis_rangeslider_visible=False, margin=dict(l=10, r=10, t=30, b=10))
st.plotly_chart(fig_k, use_container_width=True)

# =========================================================================
# STEP 07: 逐筆交易紀錄與 Excel / CSV 匯出（依需求移至淨值圖前面）
# =========================================================================
st.divider()
st.subheader(f"STEP 07｜逐筆交易紀錄（共 {len(res['trades'])} 筆）")
if res["openPos"]:
    op = res["openPos"]
    st.warning(f"期末尚有未平倉部位：{op['dir']}單（{op['entryLabel']}）｜進場 {op['entryDate']} @ {op['entryPrice']:.2f} → 截至 {op['lastDate']} @ {op['lastPrice']:.2f}，未實現淨報酬 {op['unRet']:+.2f}%（{round(op['unPnl']):+,} 元）")

if res["trades"]:
    t_df = pd.DataFrame([{
        "序號": t["no"], "方向": t["dir"], "進場日": t["entryDate"], "進場價": round(t["entryPrice"], 2),
        "進場訊息": t["entryLabel"], "出場日": t["exitDate"], "出場價": round(t["exitPrice"], 2),
        "出場訊息": t["exitLabel"], "持有日": t["holdBars"], "稅費(元)": round(t["costNtd"]),
        "淨報酬%": round(t["retPct"], 2), "淨損益(元)": round(t["pnlNtd"]), "累積淨值": round(t["cumEq"], 3),
        **t["extra"],
    } for t in res["trades"]])

    f_col, dl1, dl2 = st.columns([2, 1, 1])
    filt = f_col.radio("篩選", ["全部", "僅多單", "僅空單", "僅獲利", "僅虧損"], horizontal=True)
    view_df = t_df.copy()
    if filt == "僅多單": view_df = view_df[view_df["方向"] == "多"]
    elif filt == "僅空單": view_df = view_df[view_df["方向"] == "空"]
    elif filt == "僅獲利": view_df = view_df[view_df["淨報酬%"] > 0]
    elif filt == "僅虧損": view_df = view_df[view_df["淨報酬%"] <= 0]

    dl1.download_button("下載明細 CSV", data=view_df.to_csv(index=False).encode("utf-8-sig"),
                        file_name=f"{selected_sym}_{strategy_name}_交易明細.csv", mime="text/csv", use_container_width=True)
    xl_buf = io.BytesIO()
    with pd.ExcelWriter(xl_buf, engine="openpyxl") as writer:
        t_df.to_excel(writer, index=False, sheet_name="目前方案_交易明細")
        pd.DataFrame([{"指標": k, "數值": v} for k, v in res["metrics"].items()]).to_excel(writer, index=False, sheet_name="統計指標")
        pd.DataFrame([{"參數": k, "值": str(v)} for k, v in res["params"].items()]).to_excel(writer, index=False, sheet_name="回測參數")
    dl2.download_button("一鍵匯出 Excel (.xlsx)", data=xl_buf.getvalue(),
                        file_name=f"{selected_sym}_{strategy_name}_回測報表.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)

    st.dataframe(view_df, use_container_width=True, hide_index=True)
else:
    st.info("此區間與參數下無已平倉交易紀錄。")

# =========================================================================
# STEP 08: 逐日 MTM 複利淨值與回撤曲線（移至最後面）
# =========================================================================
st.divider()
st.subheader("STEP 08｜逐日 MTM 複利淨值與回撤對照（目前方案 vs 前一方案 vs Buy & Hold）")
log_scale = st.checkbox("淨值對數座標", value=True)

ec1, ec2 = st.columns([1.35, 1])
fig_eq = go.Figure()
fig_eq.add_trace(go.Scatter(x=sub["date"], y=sub["eq"], name=f"目前 #{res['runId']} ({res['rawNum']['totalRet']:+.2f}%)", line=dict(color="#f97316", width=2.2)))
if prev and prev["runId"] != res["runId"]:
    fig_eq.add_trace(go.Scatter(x=prev["sub"]["date"], y=prev["sub"]["eq"], name=f"基準 #{prev['runId']} ({prev['rawNum']['totalRet']:+.2f}%)", line=dict(color="#38bdf8", width=1.6, dash="dash")))
fig_eq.add_trace(go.Scatter(x=sub["date"], y=sub["bhEq"], name=f"Buy & Hold ({res['rawNum']['bhRet']:+.2f}%)", line=dict(color="#94a3b8", width=1.2, dash="dot")))
fig_eq.update_layout(height=360, template="plotly_dark", yaxis_type="log" if log_scale else "linear", margin=dict(l=10, r=10, t=30, b=10), legend=dict(orientation="h", y=1.12))
ec1.plotly_chart(fig_eq, use_container_width=True)

fig_dd = go.Figure()
fig_dd.add_trace(go.Scatter(x=sub["date"], y=sub["dd"], name=f"目前 MDD ({res['rawNum']['mdd']:.2f}%)", fill="tozeroy", line=dict(color="#ef4444", width=1.5)))
if prev and prev["runId"] != res["runId"]:
    fig_dd.add_trace(go.Scatter(x=prev["sub"]["date"], y=prev["sub"]["dd"], name=f"基準 MDD ({prev['rawNum']['mdd']:.2f}%)", line=dict(color="#38bdf8", width=1.4, dash="dash")))
fig_dd.add_trace(go.Scatter(x=sub["date"], y=sub["bhDd"], name=f"B&H MDD ({res['rawNum']['bhMdd']:.2f}%)", line=dict(color="#64748b", width=1.1)))
fig_dd.update_layout(height=360, template="plotly_dark", margin=dict(l=10, r=10, t=30, b=10), legend=dict(orientation="h", y=1.12))
ec2.plotly_chart(fig_dd, use_container_width=True)
