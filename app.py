import ast
from datetime import date, datetime
import io
import math
import re
import numpy as np
import pandas as pd
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import streamlit as st

st.set_page_config(
    page_title="Python 通用互動回測與 K 線視覺化平台",
    page_icon="📈",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.markdown(
    """
<style>
.stApp {
  background: radial-gradient(900px 420px at 8% -5%, rgba(59,130,246,0.14), transparent 60%),
              radial-gradient(760px 380px at 92% 0%, rgba(249,115,22,0.10), transparent 55%), #070d19;
  color: #edf2fb;
}
.block-container { max-width: 1480px; padding-top: 1.2rem; padding-bottom: 4rem; }
.hero-box {
  padding: 18px 24px; border-radius: 16px; margin-bottom: 16px;
  background: linear-gradient(135deg, rgba(17,30,56,0.96), rgba(23,41,74,0.94));
  border: 1px solid rgba(59,130,246,0.32); box-shadow: 0 12px 32px rgba(0,0,0,0.34);
}
.hero-title { font-size: 1.38rem; font-weight: 800; margin: 0 0 6px; color: #edf2fb; }
.hero-sub { font-size: 0.84rem; color: #8ea3c7; margin: 0; }
.step-header {
  display: flex; align-items: center; gap: 10px; padding: 6px 0 8px; margin: 2px 0 12px;
  border-bottom: 1px solid #223457; font-size: 1.02rem; font-weight: 800; color: #edf2fb;
}
.step-pill {
  font-size: 0.72rem; font-weight: 800; letter-spacing: 0.8px; padding: 3px 9px; border-radius: 6px;
  background: linear-gradient(135deg, rgba(59,130,246,0.28), rgba(249,115,22,0.24));
  border: 1px solid rgba(96,165,250,0.45); color: #dbeafe;
}
.sub-pill {
  font-size: 0.72rem; font-weight: 800; padding: 3px 9px; border-radius: 6px;
  background: rgba(20,184,166,0.20); border: 1px solid rgba(45,212,191,0.45); color: #99f6e4;
}
.credit-pill {
  font-size: 0.72rem; font-weight: 800; padding: 3px 9px; border-radius: 6px;
  background: rgba(245,158,11,0.20); border: 1px solid rgba(251,191,36,0.45); color: #fde68a;
}
.kpi-card {
  background: linear-gradient(180deg, rgba(16,27,49,0.96), rgba(11,19,36,0.96));
  border: 1px solid #223457; border-left: 4px solid #3b82f6;
  border-radius: 11px; padding: 11px 14px; margin-bottom: 10px;
}
.kpi-card.up { border-left-color: #ef4444; }
.kpi-card.down { border-left-color: #22c55e; }
.kpi-card.accent { border-left-color: #f97316; }
.kpi-label { font-size: 0.75rem; color: #8ea3c7; }
.kpi-val { font-size: 1.24rem; font-weight: 800; margin: 2px 0; color: #edf2fb; font-variant-numeric: tabular-nums; }
.kpi-sub { font-size: 0.72rem; color: #8ea3c7; }
.delta-good { display:inline-block; margin-top:4px; padding:1px 7px; border-radius:5px; font-size:0.73rem; font-weight:700; background:rgba(239,68,68,0.18); color:#fca5a5; }
.delta-bad  { display:inline-block; margin-top:4px; padding:1px 7px; border-radius:5px; font-size:0.73rem; font-weight:700; background:rgba(34,197,94,0.16); color:#86efac; }
.delta-flat { display:inline-block; margin-top:4px; padding:1px 7px; border-radius:5px; font-size:0.73rem; font-weight:700; background:rgba(148,163,184,0.16); color:#cbd5e1; }
.cost-bar { padding: 10px 14px; border-radius: 9px; margin-top: 8px; background: rgba(59,130,246,0.10); border: 1px solid rgba(59,130,246,0.30); font-size: 0.82rem; color: #bfdbfe; }
.credit-bar { padding: 10px 14px; border-radius: 9px; margin-top: 8px; background: rgba(245,158,11,0.10); border: 1px solid rgba(245,158,11,0.32); font-size: 0.82rem; color: #fde68a; }
.diff-pill { display:inline-block; margin:2px 6px 4px 0; padding:3px 9px; border-radius:6px; background:rgba(249,115,22,0.15); border:1px solid rgba(249,115,22,0.45); color:#fed7aa; font-family:ui-monospace,Menlo,Consolas,monospace; font-size:0.76rem; }
div[data-testid="stVerticalBlockBorderWrapper"] { background: rgba(15,24,43,0.88); border: 1px solid #223457 !important; border-radius: 14px !important; padding: 12px 16px !important; margin-bottom: 12px; }
textarea { font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace !important; font-size: 0.83rem !important; }
</style>
""",
    unsafe_allow_html=True,
)


# =========================================================================
# 1. 內建技術指標函式、Backtester 與 IndicatorBuilder 引擎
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
    period = int(low if low is not None else n)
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


def RSI(series, n=14):
  s = pd.Series(series) if not isinstance(series, pd.Series) else series
  diff = s.diff()
  ag = diff.clip(lower=0.0).ewm(alpha=1.0 / int(n), min_periods=int(n), adjust=False).mean()
  al = (-diff).clip(lower=0.0).ewm(alpha=1.0 / int(n), min_periods=int(n), adjust=False).mean()
  return 100.0 - (100.0 / (1.0 + ag / al.replace(0, np.nan)))


def MACD(series, fast=12, slow=26, signal=9):
  s = pd.Series(series) if not isinstance(series, pd.Series) else series
  dif = EMA(s, int(fast)) - EMA(s, int(slow))
  dea = EMA(dif, int(signal))
  return dif, dea, dif - dea


def KD(df, n=9, k_smooth=3, d_smooth=3):
  low_n = df["low"].rolling(int(n)).min()
  high_n = df["high"].rolling(int(n)).max()
  rsv = ((df["close"] - low_n) / (high_n - low_n).replace(0, np.nan)) * 100.0
  k = rsv.ewm(alpha=1.0 / int(k_smooth), adjust=False).mean()
  d = k.ewm(alpha=1.0 / int(d_smooth), adjust=False).mean()
  return k, d


def CROSSOVER(a, b):
  sa = pd.Series(a) if not isinstance(a, pd.Series) else a
  sb = pd.Series(b) if not isinstance(b, pd.Series) else b
  return (sa > sb) & (sa.shift(1) <= sb.shift(1))


def CROSSUNDER(a, b):
  sa = pd.Series(a) if not isinstance(a, pd.Series) else a
  sb = pd.Series(b) if not isinstance(b, pd.Series) else b
  return (sa < sb) & (sa.shift(1) >= sb.shift(1))


def _clean_vals(series):
  if isinstance(series, (pd.Series, np.ndarray, list)):
    return [
        None if (v is None or (isinstance(v, float) and (math.isnan(v) or math.isinf(v)))) else float(v)
        for v in pd.Series(series).tolist()
    ]
  if isinstance(series, dict):
    return {
        str(k): (None if (v is None or (isinstance(v, float) and (math.isnan(v) or math.isinf(v)))) else float(v))
        for k, v in series.items()
    }
  return []


class Backtester:

  def __init__(self, df, params):
    self._df, self._params = df, params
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
    self._overlays[str(name)] = {"values": _clean_vals(series), "color": color, "dash": bool(dash)}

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
          "qty": self.qty, "extra": merged,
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
          "dir": "多" if self.position > 0 else "空",
          "entry_date": self.entry_date, "entry_price": self.entry_price,
          "entry_label": self.entry_label, "qty": self.qty, "extra": self.entry_extra,
      }
    return {"trades": self._trades, "open_position": open_pos, "overlays": self._overlays}


class IndicatorBuilder:

  def __init__(self, df):
    self._df, self._panes = df, {}

  def _get(self, pane):
    p = str(pane)
    if p not in self._panes:
      self._panes[p] = {"id": p, "title": "", "series": [], "hlines": []}
    return self._panes[p]

  def pane_title(self, title, pane=0):
    self._get(pane)["title"] = str(title)

  def line(self, name, series, color=None, width=1.6, dash=False, pane=0):
    self._get(pane)["series"].append({
        "type": "line", "name": str(name), "values": _clean_vals(series),
        "color": color, "width": float(width), "dash": bool(dash),
    })

  def hist(self, name, series, up_color="#ef4444", down_color="#22c55e", pane=0):
    self._get(pane)["series"].append({
        "type": "hist", "name": str(name), "values": _clean_vals(series),
        "up_color": up_color, "down_color": down_color,
    })

  def hline(self, value, color="#64748b", dash=True, label="", pane=0):
    self._get(pane)["hlines"].append({
        "value": float(value), "color": color, "dash": bool(dash), "label": str(label),
    })

  def finalize(self):
    return {"panes": list(self._panes.values())}


def parse_params_ast(code_str):
  try:
    for node in ast.parse(code_str).body:
      if isinstance(node, ast.Assign) and any(isinstance(t, ast.Name) and t.id == "PARAMS" for t in node.targets):
        val = ast.literal_eval(node.value)
        if isinstance(val, dict):
          return val, None
    return {}, None
  except Exception as e:
    return {}, str(e)


def _base_ns(logs):
  return {
      "__builtins__": __builtins__,
      "print": lambda *a, **kw: logs.append(" ".join(str(x) for x in a)),
      "pd": pd, "np": np, "math": math,
      "SMA": SMA, "EMA": EMA, "ATR": ATR, "NATR": NATR,
      "RSI": RSI, "MACD": MACD, "KD": KD,
      "CROSSOVER": CROSSOVER, "CROSSUNDER": CROSSUNDER,
      "Backtester": Backtester, "IndicatorBuilder": IndicatorBuilder,
  }


def exec_user_strategy(code_str, df, index_df, params):
  logs = []
  ns = _base_ns(logs)
  exec(code_str, ns)
  if callable(ns.get("strategy")):
    bt = Backtester(df, params)
    ns["strategy"](bt, df, index_df, params)
    return bt.finalize(), "\n".join(logs)
  if callable(ns.get("run_strategy")):
    raw = ns["run_strategy"](df, index_df, params)
    if isinstance(raw, list):
      return {"trades": raw, "open_position": None, "overlays": {}}, "\n".join(logs)
    norm_ov = {
        str(k): (v if (isinstance(v, dict) and "values" in v) else {"values": _clean_vals(v), "color": None, "dash": False})
        for k, v in (raw.get("overlays") or {}).items()
    }
    return {"trades": raw.get("trades", []), "open_position": raw.get("open_position"), "overlays": norm_ov}, "\n".join(logs)
  raise ValueError("找不到入口函式：請定義 def strategy(bt, df, index_df, params): 或 def run_strategy(df, index_df, params):")


def exec_user_indicator(code_str, df, index_df, params):
  logs = []
  ns = _base_ns(logs)
  exec(code_str, ns)
  if callable(ns.get("indicator")):
    ind = IndicatorBuilder(df)
    ns["indicator"](ind, df, index_df, params)
    return ind.finalize(), "\n".join(logs)
  if callable(ns.get("calc_indicator")):
    raw = ns["calc_indicator"](df, index_df, params)
    if isinstance(raw, dict) and "panes" in raw:
      return raw, "\n".join(logs)
    ind = IndicatorBuilder(df)
    if isinstance(raw, dict):
      for k, v in raw.items():
        ind.line(k, v)
    return ind.finalize(), "\n".join(logs)
  raise ValueError("找不到指標入口函式：請定義 def indicator(ind, df, index_df, params): 或 def calc_indicator(df, index_df, params):")


# =========================================================================
# 2. 行情檔案解析（XQ / TEJ、UTF-8 / Big5、多檔多工作表分股、時區安全）
# =========================================================================
_norm_col = lambda s: re.sub(r"[\s()（）]", "", str(s or "")).lower()


def _find_col(cols, cands):
  for c in cands:
    t = _norm_col(c)
    for k in cols:
      if _norm_col(k) == t:
        return k
  for c in cands:
    t = _norm_col(c)
    for k in cols:
      if t in _norm_col(k):
        return k
  return None


def _parse_dates(s):
  out = []
  for v in s:
    if pd.isna(v) or v == "":
      out.append("")
      continue
    if isinstance(v, (pd.Timestamp, datetime, date)):
      out.append(f"{v.year:04d}-{v.month:02d}-{v.day:02d}")
      continue
    if isinstance(v, (int, float, np.integer, np.floating)):
      iv = int(round(float(v)))
      if 19000101 <= iv <= 21001231:
        sv = str(iv)
        out.append(f"{sv[:4]}-{sv[4:6]}-{sv[6:8]}")
        continue
    txt = str(v).strip().replace("/", "-").replace(".", "-")
    if re.fullmatch(r"\d{8}", txt):
      out.append(f"{txt[:4]}-{txt[4:6]}-{txt[6:8]}")
    else:
      m = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})", txt)
      out.append(f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}" if m else "")
  return out


_to_flt = lambda s: pd.to_numeric(s.astype(str).str.replace(",", "", regex=False).str.strip(), errors="coerce")


def parse_uploaded_file(uploaded_file, is_index=False):
  name, raw_bytes = uploaded_file.name, uploaded_file.getvalue()
  sheets = {}
  if name.lower().endswith((".csv", ".txt")):
    text = None
    for enc in ("utf-8-sig", "utf-8", "cp950", "big5"):
      try:
        text = raw_bytes.decode(enc)
        break
      except Exception:
        pass
    sheets[re.sub(r"\.[^.]+$", "", name)] = pd.read_csv(io.StringIO(text or raw_bytes.decode("utf-8", errors="replace")))
  else:
    xls = pd.ExcelFile(io.BytesIO(raw_bytes))
    base = re.sub(r"\.[^.]+$", "", name)
    for sn in xls.sheet_names:
      fb = sn if (len(xls.sheet_names) > 1 or sn != "Sheet1") else base
      sheets[fb] = pd.read_excel(xls, sheet_name=sn)

  grouped = {}
  for fb_sym, raw_df in sheets.items():
    if raw_df is None or raw_df.empty:
      continue
    cols = list(raw_df.columns)
    c_date = _find_col(cols, ["時間", "年月日", "交易日期", "日期", "date", "datetime"])
    c_open = _find_col(cols, ["開盤價元", "開盤價", "開盤", "open"])
    c_high = _find_col(cols, ["最高價元", "最高價", "最高", "high"])
    c_low = _find_col(cols, ["最低價元", "最低價", "最低", "low"])
    c_close = _find_col(cols, ["收盤價元", "收盤價", "收盤", "close"])
    c_vol = _find_col(cols, ["成交量張", "成交量", "成交股數", "總量", "volume"])
    c_sym = _find_col(cols, ["證券代碼", "股票代碼", "商品代碼", "代碼", "symbol", "ticker"])
    c_name = _find_col(cols, ["簡稱", "證券名稱", "商品名稱", "名稱", "name"])
    if not c_date or not c_close:
      raise ValueError(f"檔案 {name} 找不到必要欄位（日期/時間 與 收盤價）。")

    out = pd.DataFrame()
    out["date"] = _parse_dates(raw_df[c_date])
    out["close"] = _to_flt(raw_df[c_close])
    out["open"] = _to_flt(raw_df[c_open]).fillna(out["close"]) if c_open else out["close"]
    out["high"] = _to_flt(raw_df[c_high]).fillna(np.maximum(out["open"], out["close"])) if c_high else np.maximum(out["open"], out["close"])
    out["low"] = _to_flt(raw_df[c_low]).fillna(np.minimum(out["open"], out["close"])) if c_low else np.minimum(out["open"], out["close"])
    out["volume"] = _to_flt(raw_df[c_vol]).fillna(0.0) if c_vol else 0.0

    for k in cols:
      if k not in {c_date, c_open, c_high, c_low, c_close, c_vol, c_sym, c_name} and re.match(r"^(sma|ema|ma|atr|rsi|macd|均線)", _norm_col(k)):
        out[k] = _to_flt(raw_df[k])

    if is_index:
      out["__sym__"] = "TSE"
    elif c_sym:
      syms = raw_df[c_sym].fillna("").astype(str).str.strip()
      nms = raw_df[c_name].fillna("").astype(str).str.strip() if c_name else [""] * len(syms)
      out["__sym__"] = [f"{a} {b}".strip() if (a and b and b not in a) else (a or fb_sym) for a, b in zip(syms, nms)]
    else:
      out["__sym__"] = fb_sym

    out = out[(out["date"] != "") & out["close"].notna() & (out["close"] > 0)]
    for sym, grp in out.groupby("__sym__", sort=False):
      g = grp.drop(columns=["__sym__"]).copy()
      grouped[sym] = pd.concat([grouped[sym], g], ignore_index=True) if sym in grouped else g

  for sym in list(grouped.keys()):
    grouped[sym] = grouped[sym].drop_duplicates(subset=["date"], keep="last").sort_values("date").reset_index(drop=True)
  return grouped


# =========================================================================
# 3. 台股法定成本、信用交易（融資／融券）、逐日 MTM 與 20 項 KPI
# =========================================================================
METRIC_DEFS = [
    ("totalTrades",    "交易次數",               "core",  True,  None),
    ("avgRet",         "平均獲利 (單筆淨報酬)",    "core",  True,  True),
    ("totalRet",       "逐日複利總報酬率",         "core",  True,  True),
    ("cagr",           "複利年報酬率 (CAGR)",      "core",  True,  True),
    ("mdd",            "真實逐日最大回撤 (MDD)",   "core",  True,  True),
    ("winRate",        "勝率 (勝 / 敗)",          "core",  True,  True),
    ("avgWinLoss",     "均勝 / 均敗",             "quant", True,  True),
    ("payoff",         "賺賠比 (Payoff)",         "quant", True,  True),
    ("profitFactor",   "獲利因子 (PF)",           "quant", True,  True),
    ("sharpe",         "Sharpe Ratio",           "quant", True,  True),
    ("sortino",        "Sortino Ratio",          "quant", False, True),
    ("calmar",         "Calmar Ratio",           "quant", False, True),
    ("omega",          "Omega Ratio (vs 0)",     "quant", False, True),
    ("avgHold",        "平均持有交易日",          "core",  True,  None),
    ("totalCostNtd",   "累計交易稅費 (元)",        "quant", False, False),
    ("totalCreditNtd", "累計信用息費 (元)",        "quant", False, False),
    ("totalPnlNtd",    "累計淨損益 (元)",          "core",  True,  True),
    ("consec",         "最大連勝 / 連敗",         "quant", False, None),
    ("exposure",       "多空曝險時間佔比",         "quant", False, None),
    ("bhCompare",      "標的 Buy & Hold 對照",    "core",  True,  None),
]

fmt_pct = lambda v, sign=True: "—" if (v is None or (isinstance(v, float) and math.isnan(v))) else ("∞" if not math.isfinite(v) else f"{'+' if (sign and v > 0) else ''}{v:.2f}%")
fmt_ntd = lambda v: "—" if (v is None or (isinstance(v, float) and math.isnan(v))) else f"{'+' if v > 0 else ''}{round(v):,}"
_leg_fee = lambda amt, rate, min20: 0.0 if (rate <= 0 or amt <= 0) else (max(20.0, amt * rate) if min20 else amt * rate)


def _cal_days(d1, d2):
  try:
    return max(0, (datetime.strptime(d2, "%Y-%m-%d") - datetime.strptime(d1, "%Y-%m-%d")).days)
  except Exception:
    return 0


def build_backtest_report(full_df, raw_py, params, run_id):
  start, end = params["StartDate"], params["EndDate"]
  sub = full_df[(full_df["date"] >= start) & (full_df["date"] <= end)].copy().reset_index(drop=True)
  if len(sub) < 2:
    raise ValueError("選取的回測區間內有效 K 線不足 2 根。")

  full_d2i = {d: i for i, d in enumerate(full_df["date"].tolist())}
  loc_d2i = {d: i for i, d in enumerate(sub["date"].tolist())}

  # STEP 03 一般成本
  is_zero = params["AssetType"] == "zero"
  fee_r = 0.0 if is_zero else 0.001425 * (params["FeeDiscount"] / 10.0)
  base_tax = 0.0 if is_zero else params["TaxPct"] / 100.0
  dt_tax = 0.0 if is_zero else params["DaytradeTaxPct"] / 100.0

  # STEP 04 信用交易設定（融資／融券）
  use_margin_long = bool(params.get("UseMarginLong", False))
  margin_ratio = min(0.95, max(0.0, float(params.get("MarginRatioPct", 60.0)) / 100.0))
  margin_rate = max(0.0, float(params.get("MarginRatePct", 6.5)) / 100.0)
  own_long_ratio = (1.0 - margin_ratio) if use_margin_long else 1.0

  use_short_margin = bool(params.get("UseShortMargin", False))
  short_fee_r = max(0.0, float(params.get("ShortFeePct", 0.08)) / 100.0) if use_short_margin else 0.0
  short_margin_ratio = min(1.0, max(0.1, float(params.get("ShortMarginPct", 90.0)) / 100.0)) if use_short_margin else 1.0
  short_int_rate = max(0.0, float(params.get("ShortInterestPct", 0.20)) / 100.0) if use_short_margin else 0.0

  valid_trades, inferred_open = [], None
  for rt in raw_py.get("trades") or []:
    ed = str(rt.get("entry_date", ""))[:10]
    xd = str(rt.get("exit_date", ""))[:10]
    side = "空" if rt.get("dir") in ("空", "short", "sell", "S", -1, "-1") else "多"
    ep = float(rt.get("entry_price") or 0)
    xp = float(rt.get("exit_price") or 0)
    qty = float(rt.get("qty") or params["OrderQty"])
    if ed in loc_d2i and xd > end and ep > 0:
      inferred_open = {"dir": side, "entry_date": ed, "entry_price": ep, "entry_label": rt.get("entry_label"), "qty": qty, "extra": rt.get("extra")}
      continue
    if ed not in loc_d2i or xd not in loc_d2i:
      continue
    ei, xi = loc_d2i[ed], loc_d2i[xd]
    if xi < ei or ep <= 0 or xp <= 0:
      continue

    sh = qty * 1000.0
    e_amt, x_amt = ep * sh, xp * sh
    cal_days = _cal_days(ed, xd)
    tax_r = dt_tax if ((not is_zero) and params["AutoDaytradeTax"] and (params["AssetType"] != "etf") and (ed == xd)) else base_tax

    e_fee = _leg_fee(e_amt, fee_r, params["MinFee20"])
    x_fee = _leg_fee(x_amt, fee_r, params["MinFee20"])

    credit_cost = 0.0
    min_maint_pct = None
    if side == "多":
      tax_ntd = x_amt * tax_r
      gross = x_amt - e_amt
      own_cap = e_amt * own_long_ratio
      if use_margin_long and margin_ratio > 0:
        loan_amt = e_amt * margin_ratio
        credit_cost = loan_amt * margin_rate * (cal_days / 365.0)
        min_low = float(sub["low"].iloc[ei : xi + 1].min())
        min_maint_pct = (min_low / (ep * margin_ratio)) * 100.0
    else:
      tax_ntd = e_amt * tax_r
      gross = e_amt - x_amt
      own_cap = e_amt * short_margin_ratio
      if use_short_margin:
        borrow_fee = e_amt * short_fee_r
        collateral = max(0.0, e_amt - e_fee - tax_ntd - borrow_fee)
        short_rebate = (own_cap + collateral) * short_int_rate * (cal_days / 365.0)
        credit_cost = borrow_fee - short_rebate
        max_high = float(sub["high"].iloc[ei : xi + 1].max())
        min_maint_pct = ((ep * (1.0 + short_margin_ratio)) / max_high) * 100.0 if max_high > 0 else None

    fee_tax_ntd = e_fee + x_fee + tax_ntd
    total_cost = fee_tax_ntd + credit_cost
    net_pnl = gross - total_cost
    ret_pct = (net_pnl / own_cap) * 100.0 if own_cap > 0 else 0.0

    valid_trades.append({
        "no": 0, "dir": side,
        "tradeMode": ("融資多" if use_margin_long else "現股多") if side == "多" else ("融券空" if use_short_margin else "一般空"),
        "entryDate": ed, "entryPrice": ep,
        "entryLabel": str(rt.get("entry_label") or ("多單進場" if side == "多" else "空單進場")),
        "exitDate": xd, "exitPrice": xp,
        "exitLabel": str(rt.get("exit_label") or ("多單出場" if side == "多" else "空單回補")),
        "entryIdx": ei, "exitIdx": xi, "holdBars": max(1, xi - ei), "calDays": cal_days,
        "qty": qty, "ownCap": own_cap, "costNtd": fee_tax_ntd, "creditNtd": credit_cost,
        "totalCostNtd": total_cost, "minMaintPct": min_maint_pct,
        "retPct": ret_pct, "pnlNtd": net_pnl, "cumEq": 1.0,
        "extra": rt.get("extra") if isinstance(rt.get("extra"), dict) else {},
    })

  valid_trades.sort(key=lambda t: (t["exitIdx"], t["entryIdx"]))
  eq_acc = 1.0
  for idx, t in enumerate(valid_trades, 1):
    t["no"] = idx
    eq_acc *= max(0.0, 1.0 + t["retPct"] / 100.0)
    t["cumEq"] = eq_acc

  # 期末未平倉部位
  open_pos = None
  raw_open = raw_py.get("open_position") if isinstance(raw_py.get("open_position"), dict) else inferred_open
  if raw_open:
    ed, ep = str(raw_open.get("entry_date", ""))[:10], float(raw_open.get("entry_price") or 0)
    if ed in loc_d2i and ep > 0:
      side = "空" if raw_open.get("dir") in ("空", "short", "sell", "S", -1, "-1") else "多"
      lr = sub.iloc[-1]
      last_d, last_c = str(lr["date"]), float(lr["close"])
      qty = float(raw_open.get("qty") or params["OrderQty"])
      e_amt, l_amt = ep * qty * 1000.0, last_c * qty * 1000.0
      cdays = _cal_days(ed, last_d)
      ef = _leg_fee(e_amt, fee_r, params["MinFee20"])
      xf = _leg_fee(l_amt, fee_r, params["MinFee20"])
      if side == "多":
        tax_est = l_amt * base_tax
        own_c = e_amt * own_long_ratio
        cred_est = (e_amt * margin_ratio * margin_rate * (cdays / 365.0)) if (use_margin_long and margin_ratio > 0) else 0.0
        un_pnl = (l_amt - e_amt) - (ef + xf + tax_est + cred_est)
      else:
        tax_est = e_amt * base_tax
        own_c = e_amt * short_margin_ratio
        if use_short_margin:
          bf = e_amt * short_fee_r
          coll = max(0.0, e_amt - ef - tax_est - bf)
          cred_est = bf - (own_c + coll) * short_int_rate * (cdays / 365.0)
        else:
          cred_est = 0.0
        un_pnl = (e_amt - l_amt) - (ef + xf + tax_est + cred_est)
      open_pos = {
          "dir": side, "entryDate": ed, "entryPrice": ep,
          "entryLabel": str(raw_open.get("entry_label") or ("多單持有中" if side == "多" else "空單持有中")),
          "entryIdx": loc_d2i[ed], "lastDate": last_d, "lastPrice": last_c,
          "qty": qty, "ownCap": own_c, "unRet": (un_pnl / own_c) * 100.0 if own_c > 0 else 0.0,
          "unPnl": un_pnl, "extra": raw_open.get("extra") if isinstance(raw_open.get("extra"), dict) else {},
      }

  # 逐日真實 MTM 淨值（含融資槓桿與累息拖累 / 融券保證金槓桿）
  realized, tr_ptr, pk_eq, pk_bh, l_days, s_days = 1.0, 0, 1.0, 1.0, 0, 0
  first_c = float(sub["close"].iloc[0])
  eq_l, bh_l, dd_l, bh_dd_l, full_idxs = [], [], [], [], []
  for i in range(len(sub)):
    d_str, c_val = str(sub["date"].iloc[i]), float(sub["close"].iloc[i])
    full_idxs.append(full_d2i[d_str])
    while tr_ptr < len(valid_trades) and valid_trades[tr_ptr]["exitIdx"] <= i:
      realized *= max(0.0, 1.0 + valid_trades[tr_ptr]["retPct"] / 100.0)
      tr_ptr += 1
    act = (
        valid_trades[tr_ptr]
        if (tr_ptr < len(valid_trades) and valid_trades[tr_ptr]["entryIdx"] <= i < valid_trades[tr_ptr]["exitIdx"])
        else (open_pos if (open_pos and open_pos["entryIdx"] <= i) else None)
    )
    mtm = realized
    if act:
      ep_a = act["entryPrice"]
      if act["dir"] == "多":
        raw_r = (c_val / ep_a) - 1.0
        if use_margin_long and own_long_ratio > 0:
          cd_so_far = _cal_days(act["entryDate"], d_str)
          int_drag = (margin_ratio / own_long_ratio) * margin_rate * (cd_so_far / 365.0)
          mtm = realized * max(0.0, 1.0 + (raw_r / own_long_ratio) - int_drag)
        else:
          mtm = realized * (c_val / ep_a)
        l_days += 1
      else:
        raw_sr = (ep_a - c_val) / ep_a
        if use_short_margin and short_margin_ratio > 0:
          mtm = realized * max(0.0, 1.0 + (raw_sr / short_margin_ratio))
        else:
          mtm = realized * max(0.0, 1.0 + raw_sr)
        s_days += 1
    bh = c_val / first_c
    pk_eq = max(pk_eq, mtm)
    pk_bh = max(pk_bh, bh)
    eq_l.append(mtm)
    bh_l.append(bh)
    dd_l.append((mtm / pk_eq - 1.0) * 100.0 if pk_eq > 0 else 0.0)
    bh_dd_l.append((bh / pk_bh - 1.0) * 100.0)

  sub["full_idx"], sub["eq"], sub["bh_eq"], sub["dd"], sub["bh_dd"] = full_idxs, eq_l, bh_l, dd_l, bh_dd_l

  aligned_ov = {}
  for nm, ov in (raw_py.get("overlays") or {}).items():
    vals = ov.get("values")
    mapped = (
        [vals[fi] if (0 <= fi < len(vals)) else None for fi in full_idxs]
        if isinstance(vals, list)
        else ([vals.get(d) for d in sub["date"].tolist()] if isinstance(vals, dict) else [])
    )
    aligned_ov[nm] = {"values": mapped, "color": ov.get("color"), "dash": bool(ov.get("dash"))}

  n, rets = len(valid_trades), [t["retPct"] for t in valid_trades]
  wins, losses = [r for r in rets if r > 0], [r for r in rets if r <= 0]
  sw, sl = sum(wins), abs(sum(losses))
  yrs = max(1.0 / 252.0, len(sub) / 252.0)
  t_ret = (eq_l[-1] - 1.0) * 100.0
  cagr = (math.pow(max(1e-6, eq_l[-1]), 1.0 / yrs) - 1.0) * 100.0
  mdd = min([0.0] + dd_l)
  bh_ret = (bh_l[-1] - 1.0) * 100.0
  bh_cagr = (math.pow(max(1e-6, bh_l[-1]), 1.0 / yrs) - 1.0) * 100.0
  bh_mdd = min([0.0] + bh_dd_l)

  dr = [(eq_l[i] / eq_l[i - 1] - 1.0) if eq_l[i - 1] > 0 else 0.0 for i in range(1, len(eq_l))]
  mdr = float(np.mean(dr)) if dr else 0.0
  sdr = float(np.std(dr, ddof=1)) if len(dr) > 1 else 0.0
  ddev = math.sqrt(float(np.mean([min(0.0, r) ** 2 for r in dr]))) if dr else 0.0
  pdr, ndr = sum(r for r in dr if r > 0), abs(sum(r for r in dr if r < 0))
  mcw = mcl = cw = cl = 0
  for r in rets:
    if r > 0:
      cw += 1; cl = 0; mcw = max(mcw, cw)
    else:
      cl += 1; cw = 0; mcl = max(mcl, cl)

  maint_vals = [t["minMaintPct"] for t in valid_trades if t["minMaintPct"] is not None]
  margin_call_cnt = sum(1 for v in maint_vals if v < 130.0)

  metrics = {
      "totalTrades": n,
      "longCount": sum(1 for t in valid_trades if t["dir"] == "多"),
      "shortCount": sum(1 for t in valid_trades if t["dir"] == "空"),
      "avgRet": float(np.mean(rets)) if n else 0.0,
      "totalRet": t_ret, "cagr": cagr, "mdd": mdd,
      "winRate": (len(wins) / n * 100.0) if n else 0.0,
      "wins": len(wins), "losses": len(losses),
      "avgWin": (sw / len(wins)) if wins else 0.0,
      "avgLoss": (sum(losses) / len(losses)) if losses else 0.0,
      "payoff": ((sw / len(wins)) / (sl / len(losses))) if (wins and losses and sl > 0) else (float("inf") if wins else 0.0),
      "profitFactor": (sw / sl) if sl > 0 else (float("inf") if sw > 0 else 0.0),
      "sharpe": (mdr / sdr * math.sqrt(252)) if sdr > 0 else 0.0,
      "sortino": (mdr / ddev * math.sqrt(252)) if ddev > 0 else (float("inf") if mdr > 0 else 0.0),
      "calmar": (cagr / abs(mdd)) if mdd < 0 else (float("inf") if cagr > 0 else 0.0),
      "omega": (pdr / ndr) if ndr > 0 else (float("inf") if pdr > 0 else 0.0),
      "avgHold": float(np.mean([t["holdBars"] for t in valid_trades])) if n else 0.0,
      "totalCostNtd": sum(t["costNtd"] for t in valid_trades),
      "totalCreditNtd": sum(t["creditNtd"] for t in valid_trades),
      "marginCallCnt": margin_call_cnt,
      "minMaintPct": min(maint_vals) if maint_vals else None,
      "totalPnlNtd": sum(t["pnlNtd"] for t in valid_trades),
      "maxCW": mcw, "maxCL": mcl,
      "longExp": l_days / len(sub) * 100.0, "shortExp": s_days / len(sub) * 100.0,
      "bhRet": bh_ret, "bhCagr": bh_cagr, "bhMdd": bh_mdd,
  }
  return {
      "runId": run_id, "timestamp": datetime.now().strftime("%H:%M:%S"),
      "params": dict(params), "bars": sub, "trades": valid_trades,
      "openPos": open_pos, "overlays": aligned_ov, "metrics": metrics,
  }


def align_indicator_panes(raw_ind, bars_df):
  if not raw_ind or not raw_ind.get("panes"):
    return []
  fis, dates, out = bars_df["full_idx"].tolist(), bars_df["date"].tolist(), []
  for pn in raw_ind["panes"]:
    s_out = []
    for s in pn.get("series", []):
      v = s.get("values")
      mapped = [v[fi] if (0 <= fi < len(v)) else None for fi in fis] if isinstance(v, list) else ([v.get(d) for d in dates] if isinstance(v, dict) else [])
      s_out.append({**s, "values": mapped})
    out.append({"id": pn.get("id", "0"), "title": pn.get("title", ""), "series": s_out, "hlines": pn.get("hlines", [])})
  return out


def metric_card_dict(res):
  m, p = res["metrics"], res["params"]
  has_credit = bool(p.get("UseMarginLong") or p.get("UseShortMargin"))
  credit_sub = (
      f"最低維持率 {m['minMaintPct']:.1f}%（追繳<130%：{m['marginCallCnt']}次）"
      if (has_credit and m["minMaintPct"] is not None)
      else ("未啟用信用交易" if not has_credit else "無信用交易紀錄")
  )
  return {
      "totalTrades":    {"cls": "accent", "raw": m["totalTrades"], "fmt": "int", "unit": "筆", "val": f"{m['totalTrades']} 筆", "sub": f"🔥 多 {m['longCount']} 筆｜❄️ 空 {m['shortCount']} 筆"},
      "avgRet":         {"cls": "up" if m["avgRet"] >= 0 else "down", "raw": m["avgRet"], "fmt": "pct", "val": fmt_pct(m["avgRet"]), "sub": "自備款報酬率（已扣稅費與息費）" if has_credit else "已扣法定手續費與證交稅"},
      "totalRet":       {"cls": "up" if m["totalRet"] >= 0 else "down", "raw": m["totalRet"], "fmt": "pct", "val": fmt_pct(m["totalRet"]), "sub": f"期末複利淨值 {1 + m['totalRet']/100:.2f}x"},
      "cagr":           {"cls": "up" if m["cagr"] >= 0 else "down", "raw": m["cagr"], "fmt": "pct", "val": fmt_pct(m["cagr"]), "sub": f"B&H 年化：{fmt_pct(m['bhCagr'])}"},
      "mdd":            {"cls": "down", "raw": m["mdd"], "fmt": "pct", "val": fmt_pct(m["mdd"], False), "sub": f"B&H MDD：{fmt_pct(m['bhMdd'], False)}"},
      "winRate":        {"cls": "", "raw": m["winRate"], "fmt": "pct", "val": f"{m['winRate']:.2f}%", "sub": f"{m['wins']} 勝 / {m['losses']} 敗"},
      "avgWinLoss":     {"cls": "", "raw": m["avgWin"], "fmt": "pct", "val": fmt_pct(m["avgWin"]), "sub": f"均虧：{fmt_pct(m['avgLoss'])}"},
      "payoff":         {"cls": "", "raw": m["payoff"], "fmt": "num", "val": f"{m['payoff']:.2f}" if math.isfinite(m["payoff"]) else "∞", "sub": "均勝 ÷ |均敗|"},
      "profitFactor":   {"cls": "", "raw": m["profitFactor"], "fmt": "num", "val": f"{m['profitFactor']:.2f}" if math.isfinite(m["profitFactor"]) else "∞", "sub": "總獲利 ÷ |總虧損|"},
      "sharpe":         {"cls": "", "raw": m["sharpe"], "fmt": "num", "val": f"{m['sharpe']:.2f}", "sub": "年化風險調整報酬"},
      "sortino":        {"cls": "", "raw": m["sortino"], "fmt": "num", "val": f"{m['sortino']:.2f}" if math.isfinite(m["sortino"]) else "∞", "sub": "僅懲罰下行波動"},
      "calmar":         {"cls": "", "raw": m["calmar"], "fmt": "num", "val": f"{m['calmar']:.2f}" if math.isfinite(m["calmar"]) else "∞", "sub": "CAGR ÷ |MDD|"},
      "omega":          {"cls": "", "raw": m["omega"], "fmt": "num", "val": f"{m['omega']:.2f}" if math.isfinite(m["omega"]) else "∞", "sub": "正日報酬 ÷ |負日報酬|"},
      "avgHold":        {"cls": "", "raw": m["avgHold"], "fmt": "num", "unit": "日", "val": f"{m['avgHold']:.1f} 日", "sub": "單筆平均持倉交易日"},
      "totalCostNtd":   {"cls": "", "raw": m["totalCostNtd"], "fmt": "ntd", "val": f"{round(m['totalCostNtd']):,} 元", "sub": "0成本模式" if p["AssetType"] == "zero" else "手續費 + 賣出證交稅"},
      "totalCreditNtd": {"cls": "", "raw": m["totalCreditNtd"], "fmt": "ntd", "val": f"{round(m['totalCreditNtd']):,} 元", "sub": credit_sub},
      "totalPnlNtd":    {"cls": "up" if m["totalPnlNtd"] >= 0 else "down", "raw": m["totalPnlNtd"], "fmt": "ntd", "val": f"{fmt_ntd(m['totalPnlNtd'])} 元", "sub": f"基準 {p['OrderQty']} 張累計淨損益"},
      "consec":         {"cls": "", "raw": None, "fmt": "none", "val": f"{m['maxCW']} 連勝", "sub": f"最大連續虧損：{m['maxCL']} 筆"},
      "exposure":       {"cls": "", "raw": m["longExp"] + m["shortExp"], "fmt": "pct", "val": f"{m['longExp'] + m['shortExp']:.1f}%", "sub": f"多 {m['longExp']:.1f}%｜空 {m['shortExp']:.1f}%"},
      "bhCompare":      {"cls": "", "raw": None, "fmt": "none", "val": fmt_pct(m["bhRet"]), "sub": f"CAGR {fmt_pct(m['bhCagr'])}｜MDD {fmt_pct(m['bhMdd'], False)}"},
  }


def eval_delta(hb, cur_i, prev_i):
  if not prev_i or cur_i["raw"] is None or prev_i["raw"] is None or not (math.isfinite(cur_i["raw"]) and math.isfinite(prev_i["raw"])):
    return "—", "delta-flat", "—"
  d = cur_i["raw"] - prev_i["raw"]
  if abs(d) < 1e-6:
    return "持平 0", "delta-flat", "持平"
  ar, f, u = ("▲" if d > 0 else "▼"), cur_i["fmt"], cur_i.get("unit", "")
  if f == "pct":
    txt = f"{ar} {'+' if d>0 else ''}{d:.2f}%"
  elif f == "ntd":
    txt = f"{ar} {fmt_ntd(d)} 元"
  elif f == "int":
    txt = f"{ar} {'+' if d>0 else ''}{round(d)} {u}".strip()
  else:
    txt = f"{ar} {'+' if d>0 else ''}{d:.2f}{(' ' + u) if u else ''}"
  if hb is True:
    cls, judge = ("delta-good", "較優 ▲") if d > 0 else ("delta-bad", "較弱 ▼")
  elif hb is False:
    cls, judge = ("delta-good", "較優 ▲") if d < 0 else ("delta-bad", "較弱 ▼")
  else:
    cls, judge = "delta-flat", "參考"
  return txt, cls, judge


BASE_TRADE_COLS = [
    "序號", "方向", "交易別", "張數", "進場日", "進場價", "進場訊息",
    "出場日", "出場價", "出場訊息", "持有日", "日曆天", "自備本金(元)",
    "稅費(元)", "信用息費(元)", "最低維持率(%)", "淨報酬率(%)", "淨損益(元)", "累積淨值",
]


def trades_to_df(trades_list):
  if not trades_list:
    return pd.DataFrame(columns=BASE_TRADE_COLS)
  ex_cols = list(dict.fromkeys(k for t in trades_list for k in (t.get("extra") or {}).keys()))
  rows = []
  for t in trades_list:
    mm = t.get("minMaintPct")
    r = {
        "序號": t["no"], "方向": t["dir"], "交易別": t.get("tradeMode", ""),
        "張數": t["qty"], "進場日": t["entryDate"], "進場價": round(t["entryPrice"], 4), "進場訊息": t["entryLabel"],
        "出場日": t["exitDate"], "出場價": round(t["exitPrice"], 4), "出場訊息": t["exitLabel"],
        "持有日": t["holdBars"], "日曆天": t.get("calDays", 0), "自備本金(元)": round(t.get("ownCap", 0)),
        "稅費(元)": round(t["costNtd"]), "信用息費(元)": round(t.get("creditNtd", 0)),
        "最低維持率(%)": (round(mm, 1) if mm is not None else "—"),
        "淨報酬率(%)": round(t["retPct"], 4), "淨損益(元)": round(t["pnlNtd"]), "累積淨值": round(t["cumEq"], 6),
    }
    for ek in ex_cols:
      r[ek] = (t.get("extra") or {}).get(ek, "")
    rows.append(r)
  return pd.DataFrame(rows)


def build_excel_bytes(cur_res, prev_res, history, sel_ids):
  buf, cur_d = io.BytesIO(), metric_card_dict(cur_res)
  has_prev = prev_res is not None and prev_res["runId"] != cur_res["runId"]
  with pd.ExcelWriter(buf, engine="openpyxl") as w:
    if has_prev:
      prev_d = metric_card_dict(prev_res)
      cmp_r = [
          {"類別": "方案資訊", "項目": "方案編號與時間", "前一方案/基準": f"#{prev_res['runId']} ({prev_res['timestamp']})", "目前方案": f"#{cur_res['runId']} ({cur_res['timestamp']})", "變動差值(新-舊)": "", "優劣判定": ""},
          {"類別": "方案資訊", "項目": "策略名稱", "前一方案/基準": prev_res["params"]["StrategyName"], "目前方案": cur_res["params"]["StrategyName"], "變動差值(新-舊)": "", "優劣判定": ""},
          {"類別": "方案資訊", "項目": "回測標的與區間", "前一方案/基準": f"{prev_res['params']['Symbol']} ({prev_res['params']['StartDate']}~{prev_res['params']['EndDate']})", "目前方案": f"{cur_res['params']['Symbol']} ({cur_res['params']['StartDate']}~{cur_res['params']['EndDate']})", "變動差值(新-舊)": "", "優劣判定": ""},
      ]
      for mid, ml, _, _, hb in METRIC_DEFS:
        if mid in sel_ids:
          txt, _, jg = eval_delta(hb, cur_d[mid], prev_d[mid])
          cmp_r.append({"類別": "KPI 績效", "項目": ml, "前一方案/基準": prev_d[mid]["val"], "目前方案": cur_d[mid]["val"], "變動差值(新-舊)": txt, "優劣判定": jg})
      for pk in dict.fromkeys(list(prev_res["params"].keys()) + list(cur_res["params"].keys())):
        va, vb = prev_res["params"].get(pk, "—"), cur_res["params"].get(pk, "—")
        chg = str(va) != str(vb)
        cmp_r.append({"類別": "參數設定", "項目": pk, "前一方案/基準": str(va), "目前方案": str(vb), "變動差值(新-舊)": "已變更" if chg else "相同", "優劣判定": "★ 變動參數" if chg else ""})
      pd.DataFrame(cmp_r).to_excel(w, sheet_name="績效比較整理表", index=False)

    pd.DataFrame([
        {
            "次序": f"#{r['runId']}", "時間": r["timestamp"], "策略名稱": r["params"]["StrategyName"], "標的": r["params"]["Symbol"],
            "區間": f"{r['params']['StartDate']}~{r['params']['EndDate']}",
            "融資多": "開" if r["params"].get("UseMarginLong") else "關",
            "融券空": "開" if r["params"].get("UseShortMargin") else "關",
            "交易次數": r["metrics"]["totalTrades"], "總報酬(%)": round(r["metrics"]["totalRet"], 2),
            "年化CAGR(%)": round(r["metrics"]["cagr"], 2), "逐日MDD(%)": round(r["metrics"]["mdd"], 2),
            "Sharpe": round(r["metrics"]["sharpe"], 2), "勝率(%)": round(r["metrics"]["winRate"], 2),
            "累計信用息費(元)": round(r["metrics"]["totalCreditNtd"]),
            "累計淨損益(元)": round(r["metrics"]["totalPnlNtd"]),
        }
        for r in history
    ]).to_excel(w, sheet_name="歷次測試總覽", index=False)

    trades_to_df(cur_res["trades"]).to_excel(w, sheet_name="目前方案_交易明細", index=False)
    pd.DataFrame(
        [{"分類": "自選統計指標", "項目": ml, "數值": cur_d[mid]["val"], "備註": cur_d[mid]["sub"]} for mid, ml, _, _, _ in METRIC_DEFS if mid in sel_ids]
        + [{"分類": "回測參數", "項目": k, "數值": str(v), "備註": ""} for k, v in cur_res["params"].items()]
    ).to_excel(w, sheet_name="目前方案_統計與參數", index=False)

    if has_prev:
      trades_to_df(prev_res["trades"]).to_excel(w, sheet_name="前一方案_交易明細", index=False)
  return buf.getvalue()


# =========================================================================
# 4. Plotly 視覺化（K 線 + 🔥/❄️ + 自訂均線 + 多副圖技術指標 + 淨值回撤）
# =========================================================================
LINE_PALETTE = ["#f59e0b", "#3b82f6", "#a855f7", "#10b981", "#ec4899", "#14b8a6"]


def compute_custom_ma(full_df, bars_df, ma_type, period):
  p = max(2, min(500, int(period)))
  closes = full_df["close"].astype(float)
  if ma_type == "SMA":
    s = closes.rolling(p).mean()
    if f"SMA{p}" in full_df.columns:
      s = s.fillna(full_df[f"SMA{p}"])
  else:
    s = closes.ewm(span=p, adjust=False).mean()
  vals = s.tolist()
  return [None if (v is None or pd.isna(v)) else float(v) for v in (vals[fi] if 0 <= fi < len(vals) else None for fi in bars_df["full_idx"].tolist())]


def build_kline_figure(full_df, res, custom_mas, active_ov_names, ind_panes, light=False, focus_no=None):
  bars, dates, n_ind = res["bars"], res["bars"]["date"].tolist(), len(ind_panes)
  total_rows = 2 + n_ind
  if n_ind == 0:
    row_heights, fig_h = [0.80, 0.20], 590
  else:
    ind_each = min(0.18, 0.42 / n_ind)
    row_heights = [max(0.42, 0.88 - ind_each * n_ind), 0.12] + [ind_each] * n_ind
    fig_h = 560 + 165 * n_ind

  titles = [f"{res['params']['Symbol']} 日 K 線與進出場訊號", "成交量"] + [(pn["title"] or f"技術指標 #{i+1}") for i, pn in enumerate(ind_panes)]
  fig = make_subplots(rows=total_rows, cols=1, shared_xaxes=True, vertical_spacing=0.032, row_heights=row_heights, subplot_titles=titles)
  bg, fg, grid = ("#ffffff", "#111827", "#e5e7eb") if light else ("#0b1220", "#e2e8f0", "rgba(148,163,184,0.12)")

  fig.add_trace(
      go.Candlestick(
          x=dates, open=bars["open"], high=bars["high"], low=bars["low"], close=bars["close"], name="K線",
          increasing_line_color="#ef4444", increasing_fillcolor="#ef4444",
          decreasing_line_color="#22c55e", decreasing_fillcolor="#22c55e",
      ),
      row=1, col=1,
  )

  for i, (nm, ov) in enumerate(res["overlays"].items()):
    if nm not in active_ov_names:
      continue
    fig.add_trace(go.Scatter(x=dates, y=ov["values"], mode="lines", name=nm, line=dict(color=ov.get("color") or LINE_PALETTE[i % len(LINE_PALETTE)], width=1.6, dash="dash" if ov.get("dash") else "solid")), row=1, col=1)

  for m in custom_mas:
    if m.get("visible", True):
      fig.add_trace(go.Scatter(x=dates, y=compute_custom_ma(full_df, bars, m["type"], m["period"]), mode="lines", name=f"{m['type']}{m['period']}", line=dict(color=m["color"], width=1.6, dash="dash" if m.get("dash") else "solid")), row=1, col=1)

  le, lx, se, sx = ([], [], [], []), ([], [], [], []), ([], [], [], []), ([], [], [], [])
  for t in res["trades"]:
    tag = f"#{t['no']:02d}"
    ex = "".join(f"<br>{k}：{v}" for k, v in (t.get("extra") or {}).items())
    maint_txt = f"｜最低維持率：{t['minMaintPct']:.1f}%" if t.get("minMaintPct") is not None else ""
    card = (
        f"<b>{'🔥' if t['dir']=='多' else '❄️'} {t.get('tradeMode', t['dir']+'單')} {tag}</b>（{t['qty']}張｜自備 {round(t.get('ownCap',0)):,}元）<br>"
        f"進場：{t['entryDate']} @ {t['entryPrice']:.2f}（{t['entryLabel']}）<br>"
        f"出場：{t['exitDate']} @ {t['exitPrice']:.2f}（{t['exitLabel']}）<br>"
        f"淨報酬：<b>{fmt_pct(t['retPct'])}</b>｜淨損益：{fmt_ntd(t['pnlNtd'])}元<br>"
        f"稅費：{round(t['costNtd']):,}元｜信用息費：{round(t.get('creditNtd',0)):,}元｜持有：{t['holdBars']}日{maint_txt}{ex}"
    )
    if t["dir"] == "多":
      le[0].append(t["entryDate"]); le[1].append(float(bars["low"].iloc[t["entryIdx"]]) * 0.988); le[2].append(f"🔥{tag}"); le[3].append(card)
      lx[0].append(t["exitDate"]);  lx[1].append(float(bars["high"].iloc[t["exitIdx"]]) * 1.012); lx[2].append(f"🔥{tag}"); lx[3].append(card)
    else:
      se[0].append(t["entryDate"]); se[1].append(float(bars["high"].iloc[t["entryIdx"]]) * 1.012); se[2].append(f"❄️{tag}"); se[3].append(card)
      sx[0].append(t["exitDate"]);  sx[1].append(float(bars["low"].iloc[t["exitIdx"]]) * 0.988); sx[2].append(f"❄️{tag}"); sx[3].append(card)

  if res.get("openPos"):
    op = res["openPos"]
    card = f"<b>{'🔥' if op['dir']=='多' else '❄️'} 期末未平倉｜{op['dir']}單</b><br>進場：{op['entryDate']} @ {op['entryPrice']:.2f}（{op['entryLabel']}）<br>最新：{op['lastDate']} @ {op['lastPrice']:.2f}（{fmt_pct(op['unRet'])}）"
    tgt = le if op["dir"] == "多" else se
    tgt[0].append(op["entryDate"]); tgt[1].append(float(bars["low" if op["dir"] == "多" else "high"].iloc[op["entryIdx"]]) * (0.988 if op["dir"] == "多" else 1.012)); tgt[2].append(f"{'🔥' if op['dir']=='多' else '❄️'}持倉"); tgt[3].append(card)

  for nm, grp, sym, col, lcol, pos in [
      ("🔥 多進", le, "triangle-up", "#dc2626", "#ffffff", "bottom center"),
      ("🔥 多出", lx, "triangle-down-open", "#dc2626", "#dc2626", "top center"),
      ("❄️ 空進", se, "triangle-down", "#0284c7", "#ffffff", "top center"),
      ("❄️ 空補", sx, "triangle-up-open", "#0284c7", "#0284c7", "bottom center"),
  ]:
    if grp[0]:
      fig.add_trace(go.Scatter(x=grp[0], y=grp[1], mode="markers+text", name=nm, text=grp[2], textposition=pos, textfont=dict(size=10, color=col), marker=dict(symbol=sym, size=11, color=col, line=dict(width=1.6, color=lcol)), hovertext=grp[3], hoverinfo="text"), row=1, col=1)

  x_range = None
  if focus_no:
    ft = next((t for t in res["trades"] if t["no"] == focus_no), None)
    if ft:
      lcol = "#dc2626" if ft["dir"] == "多" else "#0284c7"
      fig.add_trace(go.Scatter(x=[ft["entryDate"], ft["exitDate"]], y=[ft["entryPrice"], ft["exitPrice"]], mode="lines+markers", name=f"定位 #{ft['no']:02d}", line=dict(color=lcol, width=2.5, dash="dot"), marker=dict(size=8, color=lcol), hoverinfo="skip"), row=1, col=1)
      pad = max(25, (ft["exitIdx"] - ft["entryIdx"]) // 2 + 20)
      x_range = [dates[max(0, ft["entryIdx"] - pad)], dates[min(len(dates) - 1, ft["exitIdx"] + pad)]]

  v_cols = ["rgba(239,68,68,0.55)" if c >= o else "rgba(34,197,94,0.55)" for o, c in zip(bars["open"], bars["close"])]
  fig.add_trace(go.Bar(x=dates, y=bars["volume"], name="成交量", marker_color=v_cols, showlegend=False), row=2, col=1)

  for p_idx, pn in enumerate(ind_panes):
    r_idx = 3 + p_idx
    for hl in pn.get("hlines", []):
      hl_kw = dict(y=hl["value"], row=r_idx, col=1, line_color=hl.get("color", "#64748b"), line_dash="dash" if hl.get("dash", True) else "solid", line_width=1)
      if hl.get("label"):
        hl_kw["annotation_text"] = hl["label"]
        hl_kw["annotation_position"] = "right"
      fig.add_hline(**hl_kw)
    for s_idx, s in enumerate(pn.get("series", [])):
      if s["type"] == "hist":
        hc = [s.get("up_color", "#ef4444") if (v is not None and v >= 0) else s.get("down_color", "#22c55e") for v in s["values"]]
        fig.add_trace(go.Bar(x=dates, y=s["values"], name=s["name"], marker_color=hc, opacity=0.72), row=r_idx, col=1)
      else:
        fig.add_trace(go.Scatter(x=dates, y=s["values"], mode="lines", name=s["name"], line=dict(color=s.get("color") or LINE_PALETTE[s_idx % len(LINE_PALETTE)], width=s.get("width", 1.7), dash="dash" if s.get("dash") else "solid")), row=r_idx, col=1)

  fig.update_layout(height=fig_h, paper_bgcolor=bg, plot_bgcolor=bg, font=dict(color=fg, size=12), hovermode="x unified", xaxis_rangeslider_visible=False, legend=dict(orientation="h", yanchor="bottom", y=1.02, x=0, font=dict(size=11)), margin=dict(l=12, r=56, t=48, b=24))
  for r in range(1, total_rows + 1):
    fig.update_xaxes(type="category", nticks=10, gridcolor=grid, showspikes=True, spikemode="across", row=r, col=1)
    fig.update_yaxes(side="right", gridcolor=grid, zerolinecolor=grid, row=r, col=1)
  if x_range:
    fig.update_xaxes(range=x_range)
  return fig


def build_eq_dd_figs(cur_res, prev_res, is_pinned, log_scale=True):
  bars, dates = cur_res["bars"], cur_res["bars"]["date"].tolist()
  has_prev = prev_res is not None and prev_res["runId"] != cur_res["runId"]
  ptag = "釘選基準" if is_pinned else "前一方案"
  eq, dd = go.Figure(), go.Figure()
  eq.add_trace(go.Scatter(x=dates, y=bars["eq"], name=f"目前方案 #{cur_res['runId']} ({fmt_pct(cur_res['metrics']['totalRet'])})", line=dict(color="#f97316", width=2.4)))
  dd.add_trace(go.Scatter(x=dates, y=bars["dd"], name=f"目前回撤 (MDD {fmt_pct(cur_res['metrics']['mdd'], False)})", fill="tozeroy", line=dict(color="#ef4444", width=1.7), fillcolor="rgba(239,68,68,0.18)"))
  if has_prev:
    pe = dict(zip(prev_res["bars"]["date"], prev_res["bars"]["eq"]))
    pd_m = dict(zip(prev_res["bars"]["date"], prev_res["bars"]["dd"]))
    eq.add_trace(go.Scatter(x=dates, y=[pe.get(d) for d in dates], name=f"{ptag} #{prev_res['runId']} ({fmt_pct(prev_res['metrics']['totalRet'])})", line=dict(color="#38bdf8", width=1.8, dash="dash"), connectgaps=True))
    dd.add_trace(go.Scatter(x=dates, y=[pd_m.get(d) for d in dates], name=f"基準回撤 (MDD {fmt_pct(prev_res['metrics']['mdd'], False)})", line=dict(color="#38bdf8", width=1.6, dash="dash"), connectgaps=True))
  eq.add_trace(go.Scatter(x=dates, y=bars["bh_eq"], name=f"Buy & Hold ({fmt_pct(cur_res['metrics']['bhRet'])})", line=dict(color="#94a3b8", width=1.3, dash="dot")))
  dd.add_trace(go.Scatter(x=dates, y=bars["bh_dd"], name=f"B&H 回撤 (MDD {fmt_pct(cur_res['metrics']['bhMdd'], False)})", fill="tozeroy", line=dict(color="#64748b", width=1.1), fillcolor="rgba(100,116,139,0.12)"))
  for f_obj, ttl in [(eq, "逐日 MTM 複利淨值曲線"), (dd, "逐日最大回撤對照 (%)")]:
    f_obj.update_layout(title=ttl, height=320, hovermode="x unified", paper_bgcolor="#0b1220", plot_bgcolor="#0b1220", font=dict(color="#e2e8f0", size=11), legend=dict(orientation="h", yanchor="bottom", y=1.02, x=0), margin=dict(l=12, r=20, t=44, b=20))
    f_obj.update_xaxes(gridcolor="rgba(37,54,89,0.45)")
    f_obj.update_yaxes(gridcolor="rgba(37,54,89,0.45)")
  eq.update_yaxes(type="log" if log_scale else "linear")
  dd.update_yaxes(ticksuffix="%")
  return eq, dd


# =========================================================================
# 5. 預設範本、規範說明、Session 初始化與動態參數表單
# =========================================================================
DEFAULT_STRATEGY_CODE = """PARAMS = {
    "Fast_MA": {"value": 5, "label": "短均線期數", "min": 2, "max": 60, "step": 1},
    "Slow_MA": {"value": 20, "label": "長均線期數", "min": 3, "max": 240, "step": 1},
    "StopLoss_Pct": {"value": 5.0, "label": "硬停損 % (0=關閉)", "min": 0.0, "max": 30.0, "step": 0.5},
    "Allow_Short": {"value": False, "label": "死叉反手做空"}
}

def strategy(bt, df, index_df, params):
    fast = SMA(df["close"], params["Fast_MA"])
    slow = SMA(df["close"], params["Slow_MA"])
    gc, dc = CROSSOVER(fast, slow), CROSSUNDER(fast, slow)
    sl_pct = float(params["StopLoss_Pct"])
    bt.plot(f"{int(params['Fast_MA'])}MA", fast, color="#f59e0b")
    bt.plot(f"{int(params['Slow_MA'])}MA", slow, color="#3b82f6")
    for i in range(1, len(df)):
        o, h, l = float(df["open"].iloc[i]), float(df["high"].iloc[i]), float(df["low"].iloc[i])
        if bt.position > 0 and sl_pct > 0 and l <= bt.entry_price * (1 - sl_pct / 100.0):
            bt.close(i, price=min(o, bt.entry_price * (1 - sl_pct / 100.0)), label="多單硬停損"); continue
        if bt.position < 0 and sl_pct > 0 and h >= bt.entry_price * (1 + sl_pct / 100.0):
            bt.close(i, price=max(o, bt.entry_price * (1 + sl_pct / 100.0)), label="空單硬停損"); continue
        if gc.iloc[i - 1]:
            bt.buy(i, price=o, label="均線黃金交叉")
        elif dc.iloc[i - 1]:
            if params["Allow_Short"]: bt.short(i, price=o, label="均線死亡交叉反手空")
            elif bt.position > 0: bt.close(i, price=o, label="均線死亡交叉平倉")
"""

IND_PRESETS = {
    "MACD + RSI（雙副圖）": """PARAMS = {
    "MACD_Fast": {"value": 12, "label": "MACD 快線", "min": 2, "max": 60, "step": 1},
    "MACD_Slow": {"value": 26, "label": "MACD 慢線", "min": 5, "max": 120, "step": 1},
    "MACD_Sig":  {"value": 9,  "label": "MACD 訊號線", "min": 2, "max": 60, "step": 1},
    "RSI_Len":   {"value": 14, "label": "RSI 期數", "min": 2, "max": 60, "step": 1}
}

def indicator(ind, df, index_df, params):
    dif, dea, hist = MACD(df["close"], params["MACD_Fast"], params["MACD_Slow"], params["MACD_Sig"])
    ind.pane_title("MACD", pane=0)
    ind.hline(0, color="#64748b", dash=True, pane=0)
    ind.hist("OSC", hist, up_color="#ef4444", down_color="#22c55e", pane=0)
    ind.line("DIF", dif, color="#f59e0b", pane=0)
    ind.line("DEA", dea, color="#3b82f6", pane=0)

    rsi = RSI(df["close"], params["RSI_Len"])
    ind.pane_title(f"RSI ({int(params['RSI_Len'])})", pane=1)
    ind.hline(70, color="#ef4444", dash=True, label="70", pane=1)
    ind.hline(30, color="#22c55e", dash=True, label="30", pane=1)
    ind.line("RSI", rsi, color="#a855f7", pane=1)
""",
    "KD 隨機指標 (9,3,3)": """PARAMS = {
    "KD_Len":   {"value": 9, "label": "RSV 週期", "min": 2, "max": 60, "step": 1},
    "K_Smooth": {"value": 3, "label": "K 平滑", "min": 2, "max": 20, "step": 1},
    "D_Smooth": {"value": 3, "label": "D 平滑", "min": 2, "max": 20, "step": 1}
}

def indicator(ind, df, index_df, params):
    k, d = KD(df, params["KD_Len"], params["K_Smooth"], params["D_Smooth"])
    ind.pane_title(f"KD ({int(params['KD_Len'])},{int(params['K_Smooth'])},{int(params['D_Smooth'])})", pane=0)
    ind.hline(80, color="#ef4444", dash=True, label="80", pane=0)
    ind.hline(20, color="#22c55e", dash=True, label="20", pane=0)
    ind.line("K", k, color="#f59e0b", pane=0)
    ind.line("D", d, color="#3b82f6", pane=0)
""",
    "NATR 波動率結構 (5/10/60)": """PARAMS = {
    "Short_N": {"value": 5,  "label": "短波動 NATR 期數", "min": 2, "max": 30, "step": 1},
    "Mid_N":   {"value": 10, "label": "中波動 NATR 期數", "min": 5, "max": 60, "step": 1},
    "Long_N":  {"value": 60, "label": "季波動 NATR 期數", "min": 20, "max": 240, "step": 5}
}

def indicator(ind, df, index_df, params):
    ind.pane_title("EMA-NATR% 波動率結構", pane=0)
    ind.line(f"NATR{int(params['Short_N'])}%", NATR(df, params["Short_N"]), color="#f59e0b", pane=0)
    ind.line(f"NATR{int(params['Mid_N'])}%", NATR(df, params["Mid_N"]), color="#38bdf8", pane=0)
    ind.line(f"NATR{int(params['Long_N'])}%", NATR(df, params["Long_N"]), color="#a855f7", dash=True, pane=0)
""",
}

STRATEGY_SPEC_TEXT = """【策略格式規範】
1. 頂部宣告 PARAMS = {...}，支援簡寫或 dict (value/label/min/max/step/options)，布林自動轉勾選框。
2. 入口函式擇一：
   [A] def strategy(bt, df, index_df, params):
       內建：SMA, EMA, ATR, NATR, RSI, MACD, KD, CROSSOVER, CROSSUNDER
       疊圖：bt.plot("名稱", series, color="#f59e0b", dash=False)
       下單：bt.buy(i, price, qty, label, extra) / bt.short(...) / bt.close(...)
   [B] def run_strategy(df, index_df, params):
       回傳 trades 清單或 {"trades":[...], "open_position":..., "overlays":...}"""

IND_SPEC_TEXT = """【相關技術指標副圖規範】
1. 頂部宣告 PARAMS = {...}，按「解析指標參數」自動生成參數框。
2. 定義 def indicator(ind, df, index_df, params):
   - 內建函數：SMA, EMA, ATR, NATR, RSI, MACD, KD
   - 多副圖繪製（pane=0, 1, 2... 畫在 STEP 07 K 線下方）：
     ind.pane_title("標題", pane=0)
     ind.line("線名", series, color="#f59e0b", width=1.6, dash=False, pane=0)
     ind.hist("柱名", series, up_color="#ef4444", down_color="#22c55e", pane=0)
     ind.hline(0, color="#64748b", dash=True, label="0", pane=0)
3. 亦相容 def calc_indicator(df, index_df, params): 回傳 {"線名": series}。"""


def init_state():
  defaults = {
      "stocks": {},
      "index_df": pd.DataFrame(columns=["date", "open", "high", "low", "close", "volume"]),
      "index_name": "",
      "strategy_name": "通用雙均線範例",
      "strategy_code": DEFAULT_STRATEGY_CODE,
      "strategy_lib": {"通用雙均線範例": DEFAULT_STRATEGY_CODE},
      "strategy_schema": parse_params_ast(DEFAULT_STRATEGY_CODE)[0],
      "strategy_param_ver": 0,
      "strat_logs": "",
      "last_py_import": None,
      "ind_enabled": True,
      "ind_name": "MACD + RSI（雙副圖）",
      "ind_code": IND_PRESETS["MACD + RSI（雙副圖）"],
      "ind_lib": dict(IND_PRESETS),
      "ind_schema": parse_params_ast(IND_PRESETS["MACD + RSI（雙副圖）"])[0],
      "ind_param_ver": 0,
      "ind_panes": [],
      "ind_logs": "",
      "custom_mas": [],
      "selected_metrics": [m[0] for m in METRIC_DEFS if m[3]],
      "current_res": None,
      "prev_res": None,
      "is_pinned": False,
      "run_history": [],
      "last_symbol": "",
      "start_date": None,
      "end_date": None,
      "asset_type": "stock",
      "tax_pct": 0.30,
      "dt_tax_pct": 0.15,
      "fee_disc": 6.0,
      "auto_dt": True,
      # STEP 04 信用交易預設
      "use_margin_long": False,
      "margin_ratio_pct": 60.0,
      "margin_rate_pct": 6.50,
      "use_short_margin": False,
      "short_fee_pct": 0.08,
      "short_margin_pct": 90.0,
      "short_interest_pct": 0.20,
  }
  for k, v in defaults.items():
    if k not in st.session_state:
      st.session_state[k] = v


def render_param_grid(schema, prefix, ver):
  values = {}
  if not schema:
    st.caption("程式碼未宣告 `PARAMS = {...}`（無額外可調參數）。")
    return values
  cols = st.columns(4)
  for i, (k, raw) in enumerate(schema.items()):
    cfg = raw if isinstance(raw, dict) else {"value": raw}
    dv = cfg.get("value")
    lbl = f"{cfg.get('label', k)} (`{k}`)"
    wk = f"{prefix}_{ver}_{k}"
    with cols[i % 4]:
      if isinstance(cfg.get("options"), list):
        opts = cfg["options"]
        values[k] = st.selectbox(lbl, opts, index=(opts.index(dv) if dv in opts else 0), key=wk)
      elif isinstance(dv, bool):
        values[k] = st.checkbox(lbl, value=bool(dv), key=wk)
      elif isinstance(dv, int) and (cfg.get("step") is None or isinstance(cfg.get("step"), int)):
        values[k] = st.number_input(
            lbl,
            min_value=(int(cfg["min"]) if cfg.get("min") is not None else None),
            max_value=(int(cfg["max"]) if cfg.get("max") is not None else None),
            value=int(dv), step=int(cfg.get("step", 1)), key=wk,
        )
      elif isinstance(dv, (int, float)):
        values[k] = st.number_input(
            lbl,
            min_value=(float(cfg["min"]) if cfg.get("min") is not None else None),
            max_value=(float(cfg["max"]) if cfg.get("max") is not None else None),
            value=float(dv), step=float(cfg.get("step", 0.1)), format="%.4g", key=wk,
        )
      else:
        values[k] = st.text_input(lbl, value=str(dv or ""), key=wk)
  return values


init_state()

# =========================================================================
# 6. 主畫面：STEP 01 ~ STEP 09 垂直卡片流
# =========================================================================
st.markdown(
    f"""
<div class="hero-box">
  <div class="hero-title">📈 Python 通用互動回測與 K 線視覺化平台</div>
  <p class="hero-sub">
    原生 Python 3 + pandas / numpy / Plotly｜已載入 <b>{len(st.session_state['stocks'])}</b> 檔標的・大盤 <b>{len(st.session_state['index_df'])}</b> 日｜
    支援策略與<b>相關技術指標副圖</b>、台股法定稅費、<b>獨立信用交易（融資／融券與維持率精算）</b>、前一方案並排比較與 5 頁 Excel 匯出。
  </p>
</div>
""",
    unsafe_allow_html=True,
)

# STEP 01：上傳歷史行情資料
with st.container(border=True):
  h1, h2 = st.columns([5, 1])
  h1.markdown('<div class="step-header"><span class="step-pill">STEP 01</span>上傳歷史行情資料（Excel / CSV）</div>', unsafe_allow_html=True)
  if h2.button("🗑 清空行情資料", use_container_width=True):
    st.session_state["stocks"] = {}
    st.session_state["index_df"] = pd.DataFrame(columns=["date", "open", "high", "low", "close", "volume"])
    st.session_state["current_res"] = None
    st.session_state["prev_res"] = None
    st.session_state["run_history"] = []
    st.session_state["ind_panes"] = []
    st.session_state["last_symbol"] = ""
    st.rerun()

  u1, u2 = st.columns([1.3, 1.0])
  with u1:
    stk_files = st.file_uploader("📂 上傳股票 / ETF 歷史日線檔（必填・支援多檔／多工作表／多證券代碼）", type=["xlsx", "xls", "csv"], accept_multiple_files=True, key="up_stocks")
    if stk_files:
      cnt = 0
      for f in stk_files:
        try:
          for sym, df_s in parse_uploaded_file(f, False).items():
            st.session_state["stocks"][sym] = df_s
            cnt += len(df_s)
        except Exception as e:
          st.error(f"{f.name} 匯入失敗：{e}")
      if cnt:
        st.success(f"已載入 {len(st.session_state['stocks'])} 檔標的（解析 {cnt:,} 筆）。")
  with u2:
    idx_file = st.file_uploader("📈 上傳大盤加權指數檔（選填・以 index_df 傳入策略與指標）", type=["xlsx", "xls", "csv"], key="up_index")
    if idx_file is not None:
      try:
        st.session_state["index_df"] = parse_uploaded_file(idx_file, True).get("TSE", pd.DataFrame(columns=["date", "open", "high", "low", "close", "volume"]))
        st.session_state["index_name"] = idx_file.name
        st.success(f"大盤已載入：{idx_file.name}（{len(st.session_state['index_df']):,} 日）")
      except Exception as e:
        st.error(f"大盤匯入失敗：{e}")

# STEP 02：策略程式碼 ＋ 相關技術指標
with st.container(border=True):
  st.markdown('<div class="step-header"><span class="step-pill">STEP 02</span>Python 策略程式碼與策略庫</div>', unsafe_allow_html=True)
  c1, c2, c3, c4, c5, c6, c7 = st.columns([1.3, 1.3, 1.0, 0.8, 0.8, 0.7, 0.8])
  st.session_state["strategy_name"] = c1.text_input("策略名稱", value=st.session_state["strategy_name"], label_visibility="collapsed", placeholder="策略名稱")
  pick_s = c2.selectbox("策略庫", ["— 選擇策略庫 —"] + sorted(st.session_state["strategy_lib"].keys()), label_visibility="collapsed")
  if pick_s != "— 選擇策略庫 —" and pick_s != st.session_state.get("_last_pick_s"):
    st.session_state["_last_pick_s"] = pick_s
    st.session_state["strategy_name"] = pick_s
    st.session_state["strategy_code"] = st.session_state["strategy_lib"][pick_s]
    sch, err = parse_params_ast(st.session_state["strategy_code"])
    if not err:
      st.session_state["strategy_schema"] = sch
      st.session_state["strategy_param_ver"] += 1
    st.rerun()

  if c3.button("🔍 解析策略參數", use_container_width=True, type="primary"):
    sch, err = parse_params_ast(st.session_state["strategy_code"])
    if err:
      st.error(f"PARAMS 解析錯誤：{err}")
    else:
      st.session_state["strategy_schema"] = sch
      st.session_state["strategy_param_ver"] += 1
      st.success(f"已解析 {len(sch)} 個策略參數（已更新至 STEP 05）。")

  if c4.button("💾 儲存", use_container_width=True):
    nm = st.session_state["strategy_name"].strip() or "未命名策略"
    st.session_state["strategy_lib"][nm] = st.session_state["strategy_code"]
    st.toast(f"已儲存策略「{nm}」")

  if c5.button("✏️ 更名", use_container_width=True):
    old_nm = st.session_state.get("_last_pick_s")
    new_nm = st.session_state["strategy_name"].strip()
    if old_nm and old_nm in st.session_state["strategy_lib"] and new_nm and new_nm != old_nm:
      st.session_state["strategy_lib"][new_nm] = st.session_state["strategy_lib"].pop(old_nm)
      st.session_state["_last_pick_s"] = new_nm
      st.toast(f"已重新命名為「{new_nm}」")
      st.rerun()
    else:
      st.info("請先在左側輸入新名稱後再點擊更名（需先於策略庫選取既有策略）。")

  if c6.button("🗑 刪除", use_container_width=True):
    tgt = st.session_state["strategy_name"].strip()
    if tgt in st.session_state["strategy_lib"]:
      del st.session_state["strategy_lib"][tgt]
      st.session_state["_last_pick_s"] = None
      st.toast(f"已刪除「{tgt}」")
      st.rerun()

  c7.download_button("⬇ 匯出", data=st.session_state["strategy_code"], file_name=f"{st.session_state['strategy_name']}.py", mime="text/x-python", use_container_width=True)

  imp_col, spec_col = st.columns([1.2, 2.0])
  with imp_col:
    up_py = st.file_uploader("匯入 .py 策略檔", type=["py", "txt"], label_visibility="collapsed", key="up_py_file")
    if up_py is not None:
      sig = (up_py.name, up_py.size)
      if sig != st.session_state["last_py_import"]:
        st.session_state["last_py_import"] = sig
        st.session_state["strategy_name"] = re.sub(r"\.(py|txt)$", "", up_py.name, flags=re.I)
        st.session_state["strategy_code"] = up_py.getvalue().decode("utf-8", errors="replace")
        sch, err = parse_params_ast(st.session_state["strategy_code"])
        if not err:
          st.session_state["strategy_schema"] = sch
          st.session_state["strategy_param_ver"] += 1
        st.rerun()
  with spec_col:
    with st.expander("📖 查看策略格式規範"):
      st.code(STRATEGY_SPEC_TEXT, language="text")

  st.session_state["strategy_code"] = st.text_area("策略程式碼", value=st.session_state["strategy_code"], height=250, label_visibility="collapsed")
  if st.session_state["strat_logs"]:
    with st.expander("策略 print 輸出與除錯訊息"):
      st.code(st.session_state["strat_logs"])

  # ---- 相關技術指標（接在策略程式碼下方） ----
  st.markdown('<div class="step-header" style="margin-top:18px;"><span class="sub-pill">相關技術指標</span>自訂技術指標程式碼與參數（繪製於 STEP 07 K 線圖下方）</div>', unsafe_allow_html=True)
  ic1, ic2, ic3, ic4, ic5, ic6, ic7 = st.columns([1.1, 1.2, 1.2, 0.95, 0.7, 0.7, 1.15])
  st.session_state["ind_enabled"] = ic1.checkbox("顯示指標副圖", value=st.session_state["ind_enabled"])
  st.session_state["ind_name"] = ic2.text_input("指標名稱", value=st.session_state["ind_name"], label_visibility="collapsed", placeholder="指標名稱")
  ind_opts = ["— 範本／指標庫 —"] + sorted(st.session_state["ind_lib"].keys())
  pick_ip = ic3.selectbox("指標庫", ind_opts, label_visibility="collapsed")
  if pick_ip != "— 範本／指標庫 —" and pick_ip != st.session_state.get("_last_pick_ip"):
    st.session_state["_last_pick_ip"] = pick_ip
    st.session_state["ind_name"] = pick_ip
    st.session_state["ind_code"] = st.session_state["ind_lib"][pick_ip]
    isch, ierr = parse_params_ast(st.session_state["ind_code"])
    if not ierr:
      st.session_state["ind_schema"] = isch
      st.session_state["ind_param_ver"] += 1
    st.rerun()

  if ic4.button("🔍 解析指標參數", use_container_width=True):
    isch, ierr = parse_params_ast(st.session_state["ind_code"])
    if ierr:
      st.error(f"指標 PARAMS 錯誤：{ierr}")
    else:
      st.session_state["ind_schema"] = isch
      st.session_state["ind_param_ver"] += 1
      st.success(f"已解析 {len(isch)} 個技術指標參數。")

  if ic5.button("💾 儲存", key="btn_save_ind", use_container_width=True):
    inm = st.session_state["ind_name"].strip() or "自訂指標"
    st.session_state["ind_lib"][inm] = st.session_state["ind_code"]
    st.toast(f"已儲存技術指標「{inm}」")

  if ic6.button("🗑 刪除", key="btn_del_ind", use_container_width=True):
    inm = st.session_state["ind_name"].strip()
    if inm in st.session_state["ind_lib"]:
      del st.session_state["ind_lib"][inm]
      st.session_state["_last_pick_ip"] = None
      st.toast(f"已刪除技術指標「{inm}」")
      st.rerun()

  btn_ind_only = ic7.button("▶ 僅更新指標副圖", use_container_width=True, disabled=(st.session_state["current_res"] is None))

  with st.expander("📖 查看技術指標副圖語法規範"):
    st.code(IND_SPEC_TEXT, language="text")

  st.session_state["ind_code"] = st.text_area("技術指標程式碼", value=st.session_state["ind_code"], height=195, label_visibility="collapsed")
  st.markdown("**相關技術指標參數（由上方指標 `PARAMS` 自動生成）**")
  ind_param_vals = render_param_grid(st.session_state["ind_schema"], "indp", st.session_state["ind_param_ver"])

  if btn_ind_only and st.session_state["current_res"] is not None:
    try:
      full_cur = st.session_state["stocks"][st.session_state["current_res"]["params"]["Symbol"]]
      raw_ind, ilogs = exec_user_indicator(st.session_state["ind_code"], full_cur, st.session_state["index_df"], ind_param_vals)
      st.session_state["ind_panes"] = align_indicator_panes(raw_ind, st.session_state["current_res"]["bars"])
      st.session_state["ind_logs"] = ilogs
      st.session_state["ind_enabled"] = True
      st.success(f"技術指標副圖已更新（共 {len(st.session_state['ind_panes'])} 個同步副圖，不影響既有回測基準）。")
    except Exception as e:
      st.error(f"技術指標執行失敗：{e}")

  if st.session_state["ind_logs"]:
    with st.expander("技術指標輸出訊息"):
      st.code(st.session_state["ind_logs"])

# STEP 03：一般交易成本與台股法定稅率設定（純粹管理張數、手續費與證交稅）
with st.container(border=True):
  st.markdown('<div class="step-header"><span class="step-pill">STEP 03</span>交易成本與台股法定稅率設定</div>', unsafe_allow_html=True)
  tc1, tc2, tc3, tc4, tc5 = st.columns(5)
  order_qty = tc1.number_input("基準進場張數 (OrderQty)", 0.1, 10000.0, 1.0, 0.1)
  a_lbls = {"etf": "股票型 ETF（0.10%）", "stock": "一般股票（波段 0.30%）", "custom": "自訂固定稅率", "zero": "0 成本純訊號對照"}
  a_keys = list(a_lbls.keys())
  asset_type = tc2.selectbox("商品證交稅規則", a_keys, index=a_keys.index(st.session_state["asset_type"]), format_func=lambda k: a_lbls[k])
  if asset_type != st.session_state["asset_type"]:
    st.session_state["asset_type"] = asset_type
    if asset_type == "etf":
      st.session_state["tax_pct"], st.session_state["dt_tax_pct"], st.session_state["auto_dt"] = 0.10, 0.10, False
    elif asset_type == "stock":
      st.session_state["tax_pct"], st.session_state["dt_tax_pct"], st.session_state["auto_dt"] = 0.30, 0.15, True
    elif asset_type == "zero":
      st.session_state["tax_pct"], st.session_state["dt_tax_pct"], st.session_state["fee_disc"], st.session_state["auto_dt"] = 0.0, 0.0, 0.0, False
    st.rerun()

  fee_disc = tc3.number_input("券商手續費折數 (10折=0.1425%)", 0.0, 10.0, float(st.session_state["fee_disc"]), 0.1)
  st.session_state["fee_disc"] = fee_disc
  tax_pct = tc4.number_input("波段賣出證交稅率 (%)", 0.0, 5.0, float(st.session_state["tax_pct"]), 0.01)
  st.session_state["tax_pct"] = tax_pct
  dt_tax_pct = tc5.number_input("同日當沖證交稅率 (%)", 0.0, 5.0, float(st.session_state["dt_tax_pct"]), 0.01)
  st.session_state["dt_tax_pct"] = dt_tax_pct

  ck1, ck2 = st.columns(2)
  auto_dt = ck1.checkbox("一般股票同日進出自動套用當沖減半稅率（ETF 固定維持 0.10%）", value=bool(st.session_state["auto_dt"]), disabled=(asset_type in ("etf", "zero")))
  st.session_state["auto_dt"] = auto_dt
  min_fee_20 = ck2.checkbox("套用單邊最低手續費 20 元（分割還原低價股建議關閉）", value=False)

  eff_fee = 0.0 if asset_type == "zero" else 0.1425 * (fee_disc / 10.0)
  eff_tax = 0.0 if asset_type == "zero" else tax_pct
  eff_dt = 0.0 if asset_type == "zero" else (dt_tax_pct if (auto_dt and asset_type != "etf") else tax_pct)
  st.markdown(
      f'<div class="cost-bar">實效單邊手續費：<b>{eff_fee:.4f}%</b>{"（低消20元）" if min_fee_20 else ""} ｜ '
      f'波段賣出證交稅：<b>{eff_tax:.2f}%</b> ｜ 同日進出當沖稅：<b>{eff_dt:.2f}%</b> ｜ '
      f'現股波段來回稅費估計：<b>{eff_fee*2+eff_tax:.4f}%</b></div>',
      unsafe_allow_html=True,
  )

# STEP 04（新增）：信用交易設定（融資買進 / 融券賣出與所有信用費用）
with st.container(border=True):
  st.markdown(
      '<div class="step-header"><span class="step-pill">STEP 04</span>信用交易設定（融資做多 / 融券放空與相關息費）'
      '<span class="credit-pill">自備款槓桿＋維持率精算</span></div>',
      unsafe_allow_html=True,
  )
  cr_left, cr_right = st.columns(2)

  with cr_left:
    use_margin_long = st.checkbox("🔥 多單啟用「融資買進」（計算自備款槓桿報酬、融資利息與最低維持率）", value=bool(st.session_state["use_margin_long"]))
    st.session_state["use_margin_long"] = use_margin_long
    ml1, ml2 = st.columns(2)
    margin_ratio_pct = ml1.number_input("融資成數 (%)（上市60 / 上櫃50）", 0.0, 90.0, float(st.session_state["margin_ratio_pct"]), 5.0, disabled=(not use_margin_long))
    margin_rate_pct = ml2.number_input("融資年利率 (%)（按日曆天/365計息）", 0.0, 20.0, float(st.session_state["margin_rate_pct"]), 0.05, disabled=(not use_margin_long))
    st.session_state["margin_ratio_pct"] = margin_ratio_pct
    st.session_state["margin_rate_pct"] = margin_rate_pct

  with cr_right:
    use_short_margin = st.checkbox("❄️ 空單啟用「融券賣出」（計入融券費、9 成保證金與利息收入）", value=bool(st.session_state["use_short_margin"]))
    st.session_state["use_short_margin"] = use_short_margin
    ms1, ms2, ms3 = st.columns(3)
    short_fee_pct = ms1.number_input("融券手續費 (%)（賣出端）", 0.0, 2.0, float(st.session_state["short_fee_pct"]), 0.01, disabled=(not use_short_margin))
    short_margin_pct = ms2.number_input("融券保證金成數 (%)", 50.0, 100.0, float(st.session_state["short_margin_pct"]), 5.0, disabled=(not use_short_margin))
    short_interest_pct = ms3.number_input("融券利息年率 (%)（收入）", 0.0, 5.0, float(st.session_state["short_interest_pct"]), 0.05, disabled=(not use_short_margin))
    st.session_state["short_fee_pct"] = short_fee_pct
    st.session_state["short_margin_pct"] = short_margin_pct
    st.session_state["short_interest_pct"] = short_interest_pct

  long_lev = (100.0 / max(5.0, 100.0 - margin_ratio_pct)) if use_margin_long else 1.0
  short_lev = (100.0 / max(10.0, short_margin_pct)) if use_short_margin else 1.0
  long_desc = f"融資 {margin_ratio_pct:.0f}%（自備 {100-margin_ratio_pct:.0f}%・{long_lev:.2f}x 槓桿｜年息 {margin_rate_pct:.2f}%）" if use_margin_long else "現股（1.00x・無融資息）"
  short_desc = f"融券保證金 {short_margin_pct:.0f}%（{short_lev:.2f}x｜融券費 {short_fee_pct:.2f}%｜息收 {short_interest_pct:.2f}%）" if use_short_margin else "未啟用融券（1.00x・無融券費）"
  st.markdown(f'<div class="credit-bar">🔥 多單模式：<b>{long_desc}</b> ｜｜ ❄️ 空單模式：<b>{short_desc}</b></div>', unsafe_allow_html=True)

# STEP 05：選擇標的、區間與策略參數
with st.container(border=True):
  st.markdown('<div class="step-header"><span class="step-pill">STEP 05</span>選擇標的、回測時間與策略參數設定</div>', unsafe_allow_html=True)
  stock_names = sorted(st.session_state["stocks"].keys())
  if not stock_names:
    st.info("請先於 STEP 01 上傳至少一個股票／ETF Excel 或 CSV 檔。")
    sel_symbol, start_d_str, end_d_str, run_clicked = "", "", "", False
    strat_param_vals = render_param_grid(st.session_state["strategy_schema"], "stp", st.session_state["strategy_param_ver"])
  else:
    s1, s2, s3 = st.columns([1.8, 1.0, 1.0])
    sel_symbol = s1.selectbox("選擇回測標的（切換時自動辨識 ETF / 個股稅率）", stock_names)
    df_sel = st.session_state["stocks"][sel_symbol]
    min_d = datetime.strptime(df_sel["date"].iloc[0], "%Y-%m-%d").date()
    max_d = datetime.strptime(df_sel["date"].iloc[-1], "%Y-%m-%d").date()
    if sel_symbol != st.session_state["last_symbol"]:
      st.session_state["last_symbol"], st.session_state["start_date"], st.session_state["end_date"] = sel_symbol, min_d, max_d
      if st.session_state["asset_type"] not in ("zero", "custom"):
        is_etf = bool(re.match(r"^00\d+", sel_symbol.upper()) or re.search(r"(ETF|正2|反1|槓桿|反向)", sel_symbol.upper()))
        st.session_state["asset_type"], st.session_state["tax_pct"], st.session_state["dt_tax_pct"], st.session_state["auto_dt"] = ("etf", 0.10, 0.10, False) if is_etf else ("stock", 0.30, 0.15, True)
      st.rerun()

    start_d = s2.date_input("回測開始時間", value=max(min_d, min(max_d, st.session_state["start_date"] or min_d)), min_value=min_d, max_value=max_d)
    st.session_state["start_date"] = start_d
    end_d = s3.date_input("回測結束時間", value=max(min_d, min(max_d, st.session_state["end_date"] or max_d)), min_value=min_d, max_value=max_d)
    st.session_state["end_date"] = end_d

    qb = st.columns([0.8, 0.8, 0.8, 0.8, 0.8, 3.0])
    if qb[0].button("全區間", use_container_width=True): st.session_state["start_date"], st.session_state["end_date"] = min_d, max_d; st.rerun()
    if qb[1].button("2020起", use_container_width=True): st.session_state["start_date"], st.session_state["end_date"] = max(min_d, date(2020, 1, 1)), max_d; st.rerun()
    if qb[2].button("近5年", use_container_width=True): st.session_state["start_date"], st.session_state["end_date"] = max(min_d, date(max_d.year - 5, max_d.month, min(max_d.day, 28))), max_d; st.rerun()
    if qb[3].button("近3年", use_container_width=True): st.session_state["start_date"], st.session_state["end_date"] = max(min_d, date(max_d.year - 3, max_d.month, min(max_d.day, 28))), max_d; st.rerun()
    if qb[4].button("近1年", use_container_width=True): st.session_state["start_date"], st.session_state["end_date"] = max(min_d, date(max_d.year - 1, max_d.month, min(max_d.day, 28))), max_d; st.rerun()

    start_d_str, end_d_str = start_d.strftime("%Y-%m-%d"), end_d.strftime("%Y-%m-%d")
    st.markdown("**由 Python 策略 `PARAMS` 自動生成的參數**")
    strat_param_vals = render_param_grid(st.session_state["strategy_schema"], "stp", st.session_state["strategy_param_ver"])
    run_clicked = st.button("▶ 執行回測（同步套用信用交易設定與技術指標副圖）", type="primary", use_container_width=True)

if run_clicked and sel_symbol:
  try:
    full_df = st.session_state["stocks"][sel_symbol]
    run_params = {
        **strat_param_vals,
        "StrategyName": st.session_state["strategy_name"].strip() or "未命名策略",
        "Symbol": sel_symbol, "StartDate": start_d_str, "EndDate": end_d_str,
        "OrderQty": float(order_qty), "AssetType": asset_type,
        "FeeDiscount": float(fee_disc), "TaxPct": float(tax_pct),
        "DaytradeTaxPct": float(dt_tax_pct), "AutoDaytradeTax": bool(auto_dt),
        "MinFee20": bool(min_fee_20),
        "UseMarginLong": bool(use_margin_long),
        "MarginRatioPct": float(margin_ratio_pct),
        "MarginRatePct": float(margin_rate_pct),
        "UseShortMargin": bool(use_short_margin),
        "ShortFeePct": float(short_fee_pct),
        "ShortMarginPct": float(short_margin_pct),
        "ShortInterestPct": float(short_interest_pct),
    }
    raw_py, slogs = exec_user_strategy(st.session_state["strategy_code"], full_df, st.session_state["index_df"], run_params)
    report = build_backtest_report(full_df, raw_py, run_params, len(st.session_state["run_history"]) + 1)
    if st.session_state["current_res"] is not None and not st.session_state["is_pinned"]:
      st.session_state["prev_res"] = st.session_state["current_res"]
    st.session_state["current_res"] = report
    st.session_state["run_history"].append(report)
    st.session_state["strat_logs"] = slogs

    if st.session_state["ind_enabled"] and st.session_state["ind_code"].strip():
      raw_ind, ilogs = exec_user_indicator(st.session_state["ind_code"], full_df, st.session_state["index_df"], ind_param_vals)
      st.session_state["ind_panes"] = align_indicator_panes(raw_ind, report["bars"])
      st.session_state["ind_logs"] = ilogs
    else:
      st.session_state["ind_panes"] = []
    st.rerun()
  except Exception as e:
    st.error(f"❌ 執行失敗：{e}")

# STEP 06 ~ STEP 09：結果視覺化與報表匯出
cur_res, prev_res = st.session_state["current_res"], st.session_state["prev_res"]
if cur_res is None:
  st.info("尚未產出回測結果：請完成 STEP 01–05 並點擊「▶ 執行回測」。")
else:
  has_prev = prev_res is not None and prev_res["runId"] != cur_res["runId"]

  # STEP 06：統計面板與並排比較
  with st.container(border=True):
    st.markdown('<div class="step-header"><span class="step-pill">STEP 06</span>自選統計數據面板（20 項指標）與前一方案績效比較</div>', unsafe_allow_html=True)
    b1, b2, b3, b4, b5 = st.columns([1.5, 1.1, 0.85, 0.85, 0.85])
    if b1.button(f"📌 已釘選 #{prev_res['runId']}（點擊解除）" if st.session_state["is_pinned"] else "📌 釘選目前為基準", use_container_width=True):
      if not st.session_state["is_pinned"]:
        st.session_state["prev_res"] = cur_res
        st.session_state["is_pinned"] = True
      else:
        st.session_state["is_pinned"] = False
      st.rerun()
    if b2.button("🗑 清除基準", use_container_width=True, disabled=(prev_res is None)):
      st.session_state["prev_res"] = None; st.session_state["is_pinned"] = False; st.rerun()
    if b3.button("精簡核心", use_container_width=True):
      st.session_state["selected_metrics"] = [m[0] for m in METRIC_DEFS if m[2] == "core"]; st.rerun()
    if b4.button("進階量化", use_container_width=True):
      st.session_state["selected_metrics"] = [m[0] for m in METRIC_DEFS if m[3]]; st.rerun()
    if b5.button("全部勾選", use_container_width=True):
      st.session_state["selected_metrics"] = [m[0] for m in METRIC_DEFS]; st.rerun()

    m_map = {m[0]: m[1] for m in METRIC_DEFS}
    sel_m = st.multiselect("自選顯示統計指標", [m[0] for m in METRIC_DEFS], default=st.session_state["selected_metrics"], format_func=lambda k: m_map[k])
    st.session_state["selected_metrics"] = sel_m
    cur_d, prev_d = metric_card_dict(cur_res), (metric_card_dict(prev_res) if has_prev else None)

    if has_prev:
      ptag = f"釘選基準 #{prev_res['runId']}" if st.session_state["is_pinned"] else f"前一方案 #{prev_res['runId']}"
      st.markdown(f"**📊 目前方案 #{cur_res['runId']} ({cur_res['params']['StrategyName']}) vs {ptag} ({prev_res['params']['StrategyName']})**")
      diffs = [
          f"<span class='diff-pill'>{k}: {prev_res['params'].get(k,'—')} → {cur_res['params'].get(k,'—')}</span>"
          for k in dict.fromkeys(list(prev_res["params"].keys()) + list(cur_res["params"].keys()))
          if str(prev_res["params"].get(k)) != str(cur_res["params"].get(k))
      ]
      st.markdown("".join(diffs) or "兩方案參數一致。", unsafe_allow_html=True)
      with st.expander("展開／收合 並排績效比較表", expanded=True):
        all20 = st.checkbox("比較表顯示全部 20 項指標", value=False)
        st.dataframe(
            pd.DataFrame([
                {
                    "績效指標": ml, ptag: prev_d[mid]["val"], f"目前方案 #{cur_res['runId']}": cur_d[mid]["val"],
                    "變動差值 (新-舊)": eval_delta(hb, cur_d[mid], prev_d[mid])[0],
                    "優劣判定": eval_delta(hb, cur_d[mid], prev_d[mid])[2],
                }
                for mid, ml, _, _, hb in METRIC_DEFS if (all20 or mid in sel_m)
            ]),
            use_container_width=True, hide_index=True,
        )

    k_cols = st.columns(5)
    for i, (mid, ml, _, _, hb) in enumerate([m for m in METRIC_DEFS if m[0] in sel_m]):
      ci = cur_d[mid]
      d_html = ""
      if prev_d:
        dt, dc, _ = eval_delta(hb, ci, prev_d[mid])
        if dt != "—":
          d_html = f'<div class="{dc}">{dt}</div>'
      k_cols[i % 5].markdown(
          f'<div class="kpi-card {ci["cls"]}"><div class="kpi-label">{ml}</div>'
          f'<div class="kpi-val">{ci["val"]}</div><div class="kpi-sub">{ci["sub"]}</div>{d_html}</div>',
          unsafe_allow_html=True,
      )

  # STEP 07：K 線 + 自訂均線 + 技術指標副圖
  with st.container(border=True):
    st.markdown('<div class="step-header"><span class="step-pill">STEP 07</span>互動 K 線與技術指標副圖檢視（🔥 多單 / ❄️ 空單・自訂均線＋同步副圖）</div>', unsafe_allow_html=True)
    mc1, mc2, mc3, mc4, mc5, mc6 = st.columns([0.8, 0.9, 0.65, 0.75, 1.0, 1.0])
    ma_t = mc1.selectbox("類型", ["SMA", "EMA"], label_visibility="collapsed")
    ma_p = mc2.number_input("期數", 2, 500, 20, 1, label_visibility="collapsed")
    ma_c = mc3.color_picker("顏色", "#06b6d4", label_visibility="collapsed")
    ma_d = mc4.checkbox("虛線", value=False)
    if mc5.button("＋ 加入均線", use_container_width=True):
      mid = f"{ma_t}{int(ma_p)}"
      st.session_state["custom_mas"] = [x for x in st.session_state["custom_mas"] if x["id"] != mid] + [{"id": mid, "type": ma_t, "period": int(ma_p), "color": ma_c, "dash": ma_d, "visible": True}]
      st.rerun()
    light_c = mc6.checkbox("淺色底圖表", value=False)

    qcols = st.columns([0.65, 0.65, 0.65, 0.65, 0.7, 0.7, 0.9, 2.2])
    q_pal = {5: "#f59e0b", 10: "#3b82f6", 20: "#06b6d4", 60: "#ec4899", 120: "#84cc16", 240: "#a855f7"}
    for qi, qp in enumerate([5, 10, 20, 60, 120, 240]):
      qid = f"{ma_t}{qp}"
      ex = any(x["id"] == qid for x in st.session_state["custom_mas"])
      if qcols[qi].button(f"{'✓ ' if ex else ''}{qp}MA", use_container_width=True):
        st.session_state["custom_mas"] = [x for x in st.session_state["custom_mas"] if x["id"] != qid] if ex else (st.session_state["custom_mas"] + [{"id": qid, "type": ma_t, "period": qp, "color": q_pal[qp], "dash": qp >= 120, "visible": True}])
        st.rerun()
    if qcols[6].button("清除自訂", use_container_width=True):
      st.session_state["custom_mas"] = []; st.rerun()
    focus_no = qcols[7].selectbox(
        "定位交易", [0] + [t["no"] for t in cur_res["trades"]],
        format_func=lambda x: "— 全區間（或選單筆交易定位連線）—" if x == 0 else f"定位 #{x:02d} ({cur_res['trades'][x-1]['dir']}｜{cur_res['trades'][x-1]['entryDate']}｜{fmt_pct(cur_res['trades'][x-1]['retPct'])})",
        label_visibility="collapsed",
    )

    all_ov_keys = list(cur_res["overlays"].keys())
    active_ov_names = st.multiselect("顯示策略疊加線", all_ov_keys, default=all_ov_keys) if all_ov_keys else []
    active_panes = st.session_state["ind_panes"] if st.session_state["ind_enabled"] else []
    st.plotly_chart(
        build_kline_figure(st.session_state["stocks"][cur_res["params"]["Symbol"]], cur_res, st.session_state["custom_mas"], active_ov_names, active_panes, light=light_c, focus_no=(focus_no or None)),
        use_container_width=True, config={"scrollZoom": True},
    )

  # STEP 08：淨值與回撤
  with st.container(border=True):
    st.markdown('<div class="step-header"><span class="step-pill">STEP 08</span>逐日 MTM 複利淨值與回撤對照</div>', unsafe_allow_html=True)
    eq_f, dd_f = build_eq_dd_figs(cur_res, prev_res, st.session_state["is_pinned"], log_scale=st.checkbox("淨值採用對數座標", value=True))
    e1, e2 = st.columns([1.35, 1.0])
    e1.plotly_chart(eq_f, use_container_width=True)
    e2.plotly_chart(dd_f, use_container_width=True)

  # STEP 09：交易明細與匯出
  with st.container(border=True):
    st.markdown(f'<div class="step-header"><span class="step-pill">STEP 09</span>逐筆交易紀錄（共 {len(cur_res["trades"])} 筆）與多頁 Excel / CSV 匯出</div>', unsafe_allow_html=True)
    if cur_res.get("openPos"):
      op = cur_res["openPos"]
      st.warning(f"{'🔥' if op['dir']=='多' else '❄️'} 期末未平倉：{op['dir']}單（{op['entryLabel']}）｜進場 {op['entryDate']} @ {op['entryPrice']:.2f} → 最新 {op['lastDate']} @ {op['lastPrice']:.2f}，未實現淨報酬 {fmt_pct(op['unRet'])}（{fmt_ntd(op['unPnl'])} 元）。")
    f1, f2, f3, f4 = st.columns([1.2, 1.5, 1.1, 0.9])
    flt = f1.selectbox("篩選", ["全部", "🔥 僅多單", "❄️ 僅空單", "僅獲利", "僅虧損"], label_visibility="collapsed")
    kw = f2.text_input("搜尋", placeholder="搜尋日期、進出場訊息或自訂欄位…", label_visibility="collapsed")
    filtered = [
        t for t in cur_res["trades"]
        if not (
            (flt == "🔥 僅多單" and t["dir"] != "多")
            or (flt == "❄️ 僅空單" and t["dir"] != "空")
            or (flt == "僅獲利" and t["retPct"] <= 0)
            or (flt == "僅虧損" and t["retPct"] > 0)
            or (kw.strip() and kw.strip().lower() not in f"{t['entryDate']} {t['exitDate']} {t['entryLabel']} {t['exitLabel']} {t['dir']} {t.get('tradeMode','')} {' '.join(map(str,(t.get('extra') or {}).values()))}".lower())
        )
    ]
    tdf, p = trades_to_df(filtered), cur_res["params"]
    snm = re.sub(r'[\\/:*?"<>|]', "_", f"{p['Symbol']}_{p['StrategyName']}")
    f3.download_button("📥 一鍵匯出多頁 Excel (.xlsx)", data=build_excel_bytes(cur_res, prev_res, st.session_state["run_history"], st.session_state["selected_metrics"]), file_name=f"{snm}_回測報表_{p['StartDate']}_{p['EndDate']}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True, type="primary")
    f4.download_button("📥 下載明細 CSV", data=("\ufeff" + tdf.to_csv(index=False)).encode("utf-8"), file_name=f"{snm}_交易明細_{p['StartDate']}_{p['EndDate']}.csv", mime="text/csv", use_container_width=True)
    st.dataframe(tdf, use_container_width=True, hide_index=True, height=440)
