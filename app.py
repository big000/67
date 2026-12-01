import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(
    page_title="Python 通用互動回測與 K 線視覺化平台",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.markdown(
    """
    <style>
        .block-container { padding: 0 !important; max-width: 100% !important; }
        header[data-testid="stHeader"] { display: none; }
        iframe { border: none; width: 100%; }
    </style>
    """,
    unsafe_allow_html=True,
)

HTML_APP = r"""<!DOCTYPE html>
<html lang="zh-Hant">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Python 通用互動回測與 K 線視覺化平台</title>
  <script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
  <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.3/dist/chart.umd.min.js"></script>
  <style>
    :root {
      --bg: #070d19; --surface: rgba(15, 24, 43, 0.92); --surface-2: #14213b; --surface-3: #0b1324;
      --border: #223457; --border-hi: #38558c; --text: #edf2fb; --muted: #8ea3c7;
      --primary: #3b82f6; --primary-soft: rgba(59, 130, 246, 0.16);
      --accent: #f97316; --accent-soft: rgba(249, 115, 22, 0.16);
      --up: #ef4444; --up-soft: rgba(239, 68, 68, 0.16);
      --down: #22c55e; --down-soft: rgba(34, 197, 94, 0.15);
      --short: #0284c7; --short-soft: rgba(2, 132, 199, 0.18);
      --radius: 14px; --shadow: 0 12px 32px rgba(0, 0, 0, 0.34);
    }
    * { box-sizing: border-box; }
    html { scroll-behavior: smooth; }
    body {
      margin: 0; font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", "Noto Sans TC", "Microsoft JhengHei", sans-serif;
      background: radial-gradient(920px 420px at 8% -5%, rgba(59, 130, 246, 0.14), transparent 60%),
                  radial-gradient(760px 380px at 92% 0%, rgba(249, 115, 22, 0.10), transparent 55%), var(--bg);
      color: var(--text); line-height: 1.55;
    }
    ::-webkit-scrollbar { width: 8px; height: 8px; }
    ::-webkit-scrollbar-track { background: #091120; }
    ::-webkit-scrollbar-thumb { background: #293e66; border-radius: 99px; }
    .container { max-width: 1480px; margin: 0 auto; padding: 20px 22px 64px; }
    .hidden { display: none !important; }
    .hint { font-size: 0.79rem; color: var(--muted); }
    code { font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace; background: rgba(59, 130, 246, 0.14); color: #93c5fd; padding: 1px 6px; border-radius: 5px; font-size: 0.85em; }

    .header {
      display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 14px;
      padding: 20px 24px; background: linear-gradient(135deg, rgba(17, 30, 56, 0.96) 0%, rgba(23, 41, 74, 0.94) 100%);
      border: 1px solid rgba(59, 130, 246, 0.28); border-radius: 16px; margin-bottom: 20px; box-shadow: var(--shadow); backdrop-filter: blur(10px);
    }
    .header h1 { margin: 0; font-size: 1.36rem; letter-spacing: 0.3px; display: flex; flex-wrap: wrap; align-items: center; gap: 9px; }
    .sub-info { font-size: 0.82rem; color: var(--muted); margin-top: 6px; }
    .badge { display: inline-flex; align-items: center; gap: 5px; font-size: 0.74rem; padding: 3px 10px; border-radius: 999px; font-weight: 600; background: var(--primary-soft); color: #93c5fd; border: 1px solid rgba(59, 130, 246, 0.35); }
    .badge.ok { background: var(--down-soft); color: #86efac; border-color: rgba(34, 197, 94, 0.4); }
    .badge.warn { background: var(--accent-soft); color: #fdba74; border-color: rgba(249, 115, 22, 0.42); }

    .btn { cursor: pointer; border: 1px solid var(--border); background: var(--surface-2); color: var(--text); padding: 8px 14px; border-radius: 9px; font-size: 0.83rem; font-weight: 600; transition: all 0.16s ease; display: inline-flex; align-items: center; gap: 6px; }
    .btn:hover:not(:disabled) { background: #1e3156; border-color: var(--border-hi); transform: translateY(-1px); }
    .btn:disabled { opacity: 0.4; cursor: not-allowed; }
    .btn.primary { background: linear-gradient(135deg, #2563eb, #3b82f6); border-color: #3b82f6; color: #fff; }
    .btn.accent { background: linear-gradient(135deg, #ea580c, #f97316); border-color: #f97316; color: #fff; }
    .btn.teal { background: linear-gradient(135deg, #0f766e, #14b8a6); border-color: #14b8a6; color: #fff; }
    .btn.danger { border-color: rgba(239, 68, 68, 0.45); color: #fca5a5; }
    .btn.danger:hover:not(:disabled) { background: rgba(153, 27, 27, 0.35); }
    .btn.sm { padding: 5px 10px; font-size: 0.77rem; border-radius: 7px; }
    .btn.active { background: var(--primary); border-color: var(--primary); color: #fff; }
    .btn.pinned { background: linear-gradient(135deg, #b45309, #d97706); border-color: #f59e0b; color: #fef3c7; }
    .btn.dirty-pulse { background: linear-gradient(135deg, #ea580c, #f97316); border-color: #fdba74; color: #fff; box-shadow: 0 0 0 4px rgba(249, 115, 22, 0.25); }

    .card { background: var(--surface); border: 1px solid var(--border); border-radius: var(--radius); padding: 18px 22px; margin-bottom: 18px; box-shadow: var(--shadow); position: relative; }
    .card::before { content: ""; position: absolute; top: 0; left: 20px; right: 20px; height: 1px; background: linear-gradient(90deg, transparent, rgba(96, 165, 250, 0.32), transparent); }
    .card-header { display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 10px; margin-bottom: 15px; padding-bottom: 11px; border-bottom: 1px solid rgba(34, 52, 87, 0.85); }
    .card-title { font-size: 1.01rem; font-weight: 700; margin: 0; display: flex; align-items: center; gap: 9px; }
    .step-pill { font-size: 0.7rem; font-weight: 800; letter-spacing: 0.8px; padding: 3px 8px; border-radius: 6px; background: linear-gradient(135deg, rgba(59, 130, 246, 0.25), rgba(249, 115, 22, 0.22)); border: 1px solid rgba(96, 165, 250, 0.4); color: #dbeafe; }

    .upload-grid { display: grid; grid-template-columns: 1.25fr 1fr; gap: 14px; }
    @media (max-width: 900px) { .upload-grid { grid-template-columns: 1fr; } }
    .dropzone { border: 2px dashed #324c7e; background: rgba(11, 19, 36, 0.85); border-radius: 12px; padding: 16px 18px; transition: all 0.18s ease; cursor: pointer; }
    .dropzone:hover, .dropzone.dragover { border-color: var(--accent); background: rgba(249, 115, 22, 0.08); }
    .dropzone-title { font-weight: 700; font-size: 0.92rem; margin-bottom: 5px; display: flex; align-items: center; justify-content: space-between; gap: 8px; }
    .dropzone input[type="file"] { display: none; }
    .chip-list { display: flex; flex-wrap: wrap; gap: 6px; margin-top: 10px; }
    .stock-chip { font-size: 0.76rem; padding: 4px 10px; border-radius: 7px; background: #162542; border: 1px solid #2b4370; color: #cbd5e1; display: inline-flex; align-items: center; gap: 5px; }
    .stock-chip.selected { background: var(--primary-soft); border-color: var(--primary); color: #bfdbfe; font-weight: 700; }

    .editor-bar { display: flex; flex-wrap: wrap; gap: 8px; align-items: center; margin-bottom: 10px; }
    .inline-inp { background: var(--surface-3); border: 1px solid var(--border); color: var(--text); border-radius: 8px; padding: 6px 10px; font-size: 0.83rem; font-weight: 600; outline: none; }
    .inline-inp:focus { border-color: var(--primary); box-shadow: 0 0 0 2px rgba(59, 130, 246, 0.22); }
    .py-editor { width: 100%; min-height: 260px; resize: vertical; padding: 14px 16px; border: 1px solid var(--border); border-radius: 10px; background: #070d1a; color: #dbeafe; font: 0.82rem/1.58 ui-monospace, SFMono-Regular, Menlo, Consolas, monospace; tab-size: 4; outline: none; }
    .py-editor:focus { border-color: var(--primary); box-shadow: 0 0 0 2px rgba(59, 130, 246, 0.2); }
    .py-editor.ind-editor { min-height: 195px; border-color: #1f4b5c; }
    .py-console { background: #060b14; border: 1px solid var(--border); border-radius: 9px; padding: 10px 13px; min-height: 48px; max-height: 160px; overflow: auto; white-space: pre-wrap; font: 0.78rem/1.5 ui-monospace, SFMono-Regular, Menlo, Consolas, monospace; color: #a7f3d0; margin-top: 8px; }
    .py-console.err { color: #fca5a5; border-color: #7f1d1d; }

    .sub-section { margin-top: 20px; padding-top: 18px; border-top: 1px dashed #2e4a75; }
    .sub-head { display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 10px; margin-bottom: 12px; }
    .sub-title { font-size: 0.96rem; font-weight: 700; margin: 0; display: flex; align-items: center; gap: 8px; color: #5eead4; }
    .sub-pill { font-size: 0.69rem; font-weight: 800; padding: 2px 8px; border-radius: 6px; background: rgba(20, 184, 166, 0.18); border: 1px solid rgba(45, 212, 191, 0.42); color: #99f6e4; }

    .top-selector-bar { display: grid; grid-template-columns: 1.6fr 1fr 1fr auto; gap: 12px; align-items: end; margin-bottom: 16px; padding-bottom: 16px; border-bottom: 1px dashed var(--border); }
    @media (max-width: 980px) { .top-selector-bar { grid-template-columns: 1fr 1fr; } }
    .section-label { font-size: 0.78rem; letter-spacing: 0.5px; color: #93c5fd; font-weight: 700; margin: 12px 0 9px; }
    .param-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 11px; }
    .credit-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 14px; }
    @media (max-width: 960px) { .credit-grid { grid-template-columns: 1fr; } }
    .credit-box { background: rgba(11, 19, 36, 0.72); border: 1px solid var(--border); border-radius: 12px; padding: 13px 15px; }
    .credit-box-head { display: flex; align-items: center; justify-content: space-between; gap: 8px; margin-bottom: 10px; }
    .field { background: var(--surface-2); border: 1px solid var(--border); border-radius: 10px; padding: 9px 12px; transition: border-color 0.15s; display: flex; flex-direction: column; }
    .field:focus-within { border-color: var(--primary); }
    .field > label:not(.chk-line) { display: block; font-size: 0.76rem; color: var(--muted); margin-bottom: 2px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
    .field .var-name { font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace; font-size: 0.74rem; color: #fb923c; font-weight: 700; display: block; margin-bottom: 5px; }
    .field .var-name.ind-var { color: #2dd4bf; }
    .field input[type="number"], .field input[type="date"], .field input[type="text"], .field select { width: 100%; background: var(--surface-3); border: 1px solid #2c416b; color: var(--text); border-radius: 7px; padding: 6px 9px; font-size: 0.87rem; font-weight: 600; outline: none; margin-top: auto; }
    .field input:disabled, .field select:disabled { opacity: 0.42; cursor: not-allowed; }
    .field input:focus, .field select:focus { border-color: var(--primary); box-shadow: 0 0 0 2px rgba(59, 130, 246, 0.22); }
    .chk-row { display: flex; flex-wrap: wrap; gap: 18px; margin-top: 12px; }
    .chk-line { display: inline-flex; align-items: center; gap: 7px; font-size: 0.82rem; color: #cbd5e1; cursor: pointer; user-select: none; }
    .chk-line input { accent-color: var(--accent); cursor: pointer; width: 15px; height: 15px; }
    .cost-preview { margin-top: 12px; padding: 10px 14px; border-radius: 9px; background: rgba(59, 130, 246, 0.09); border: 1px solid rgba(59, 130, 246, 0.28); font-size: 0.8rem; color: #bfdbfe; display: flex; flex-wrap: wrap; gap: 16px; font-variant-numeric: tabular-nums; }
    .credit-preview { margin-top: 12px; padding: 10px 14px; border-radius: 9px; background: rgba(245, 158, 11, 0.09); border: 1px solid rgba(245, 158, 11, 0.30); font-size: 0.8rem; color: #fde68a; display: flex; flex-wrap: wrap; gap: 16px; font-variant-numeric: tabular-nums; }

    .metric-picker { display: flex; flex-wrap: wrap; gap: 7px; margin-bottom: 14px; }
    .metric-chk { display: inline-flex; align-items: center; gap: 6px; padding: 5px 10px; border-radius: 8px; background: var(--surface-2); border: 1px solid var(--border); font-size: 0.79rem; cursor: pointer; user-select: none; }
    .metric-chk input { accent-color: var(--accent); cursor: pointer; }
    .metric-chk.checked { background: rgba(59, 130, 246, 0.16); border-color: rgba(59, 130, 246, 0.58); color: #dbeafe; }

    .kpi-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(205px, 1fr)); gap: 11px; }
    .kpi { background: linear-gradient(180deg, rgba(16, 27, 49, 0.96), rgba(11, 19, 36, 0.96)); border: 1px solid var(--border); border-radius: 11px; padding: 12px 15px; position: relative; overflow: hidden; }
    .kpi::before { content: ""; position: absolute; top: 0; left: 0; width: 4px; height: 100%; background: var(--primary); }
    .kpi.up::before { background: var(--up); } .kpi.down::before { background: var(--down); } .kpi.accent::before { background: var(--accent); }
    .kpi-label { font-size: 0.75rem; color: var(--muted); }
    .kpi-val { font-size: 1.32rem; font-weight: 800; margin: 3px 0 2px; font-variant-numeric: tabular-nums; }
    .kpi-sub { font-size: 0.73rem; color: var(--muted); font-variant-numeric: tabular-nums; }
    .kpi-delta { display: inline-block; margin-top: 5px; font-size: 0.73rem; font-weight: 700; padding: 2px 7px; border-radius: 5px; font-variant-numeric: tabular-nums; }
    .delta-good { background: rgba(239, 68, 68, 0.18); color: #fca5a5; }
    .delta-bad { background: rgba(34, 197, 94, 0.16); color: #86efac; }
    .delta-flat { background: rgba(148, 163, 184, 0.16); color: #cbd5e1; }

    .compare-box { background: #0b1426; border: 1px solid #2e4878; border-radius: 11px; padding: 14px 16px; margin-bottom: 16px; }
    .compare-head { display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 10px; margin-bottom: 10px; }
    .diff-pills { display: flex; flex-wrap: wrap; gap: 6px; margin-bottom: 12px; }
    .diff-pill { font-size: 0.75rem; padding: 3px 9px; border-radius: 6px; background: rgba(249, 115, 22, 0.15); border: 1px solid rgba(249, 115, 22, 0.45); color: #fed7aa; font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace; }

    .kline-shell { border: 1px solid var(--border); border-radius: 12px; overflow: hidden; background: #ffffff; color: #111827; position: relative; }
    .kline-shell.dark-chart { background: #0b1220; color: #e2e8f0; }
    .xq-topbar { display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 10px; padding: 9px 15px; border-bottom: 1px solid #d1d5db; background: #f8fafc; font-variant-numeric: tabular-nums; font-size: 0.85rem; }
    .kline-shell.dark-chart .xq-topbar { background: #121e35; border-bottom-color: var(--border); }
    .xq-quote { display: flex; flex-wrap: wrap; align-items: baseline; gap: 10px; }
    .xq-symbol { font-size: 1.05rem; font-weight: 800; }
    .xq-price { font-size: 1.15rem; font-weight: 800; }
    .xq-up { color: #dc2626; } .xq-down { color: #16a34a; } .xq-flat { color: #64748b; }
    .kline-shell.dark-chart .xq-up { color: #f87171; } .kline-shell.dark-chart .xq-down { color: #4ade80; }
    .xq-ohlcv { font-size: 0.81rem; display: flex; flex-wrap: wrap; gap: 10px; }
    .xq-toolbar { display: flex; flex-wrap: wrap; gap: 6px; align-items: center; }
    .xq-btn { cursor: pointer; border: 1px solid #cbd5e1; background: #fff; color: #1e293b; padding: 4px 10px; border-radius: 6px; font-size: 0.77rem; font-weight: 700; }
    .xq-btn:hover { background: #e2e8f0; }
    .xq-btn.on { background: #2563eb; border-color: #2563eb; color: #ffffff; }
    .kline-shell.dark-chart .xq-btn { background: #1a2947; border-color: #334a78; color: #e2e8f0; }
    .kline-shell.dark-chart .xq-btn.on { background: #2563eb; border-color: #60a5fa; color: #ffffff; }

    .ma-custom-bar { display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 10px; padding: 7px 15px; border-bottom: 1px solid #d1d5db; background: #f1f5f9; font-size: 0.77rem; color: #334155; }
    .kline-shell.dark-chart .ma-custom-bar { background: #0e182c; border-bottom-color: var(--border); color: #cbd5e1; }
    .ma-ctrl-group { display: flex; flex-wrap: wrap; align-items: center; gap: 6px; }
    .ma-inp { border: 1px solid #cbd5e1; background: #ffffff; color: #1e293b; border-radius: 6px; padding: 3px 7px; font-size: 0.78rem; font-weight: 700; outline: none; }
    .kline-shell.dark-chart .ma-inp { border-color: #334a78; background: #091122; color: #e2e8f0; }
    .ma-color-inp { width: 26px; height: 24px; padding: 0; border: 1px solid #94a3b8; border-radius: 5px; background: transparent; cursor: pointer; }
    .ma-chip { display: inline-flex; align-items: center; gap: 5px; padding: 2px 8px; border-radius: 999px; border: 1px solid #cbd5e1; background: #ffffff; color: #1e293b; font-size: 0.75rem; font-weight: 600; }
    .kline-shell.dark-chart .ma-chip { border-color: #334a78; background: #162442; color: #e2e8f0; }
    .ma-chip-del { cursor: pointer; border: none; background: transparent; color: #94a3b8; font-size: 0.85rem; line-height: 1; padding: 0 2px; font-weight: 800; }
    .ma-chip-del:hover { color: #ef4444; }

    .kline-canvas-wrap { position: relative; width: 100%; height: 530px; user-select: none; }
    #klineCanvas { display: block; width: 100%; height: 100%; cursor: crosshair; }
    .kline-slider-bar { display: flex; flex-wrap: wrap; align-items: center; gap: 12px; padding: 8px 15px; background: #f1f5f9; border-top: 1px solid #d1d5db; font-size: 0.77rem; color: #475569; }
    .kline-shell.dark-chart .kline-slider-bar { background: #0f1a2e; border-top-color: var(--border); color: #94a3b8; }
    .kline-slider-bar input[type="range"] { flex: 1; min-width: 140px; accent-color: #3b82f6; cursor: pointer; }

    .trade-tooltip { display: none; position: absolute; z-index: 20; min-width: 280px; max-width: 370px; background: rgba(255, 255, 255, 0.97); color: #111827; border: 1.5px solid #94a3b8; border-radius: 10px; padding: 11px 14px; box-shadow: 0 14px 32px rgba(0, 0, 0, 0.28); font-size: 0.81rem; line-height: 1.55; pointer-events: none; font-variant-numeric: tabular-nums; }
    .trade-tooltip .tt-title { font-weight: 800; font-size: 0.9rem; padding-bottom: 5px; margin-bottom: 6px; border-bottom: 1px solid #e2e8f0; display: flex; justify-content: space-between; gap: 8px; }
    .trade-tooltip .tt-long, .trade-tooltip .tt-pos { color: #dc2626; font-weight: 800; }
    .trade-tooltip .tt-short { color: #0284c7; font-weight: 800; }
    .trade-tooltip .tt-neg { color: #16a34a; font-weight: 800; }
    .trade-tooltip .tt-ret { margin-top: 5px; padding-top: 5px; border-top: 1px dashed #cbd5e1; font-weight: 800; font-size: 0.85rem; }
    .trade-tooltip .tt-sub { color: #475569; font-size: 0.77rem; }

    .eq-grid { display: grid; grid-template-columns: 1.4fr 1fr; gap: 16px; }
    @media (max-width: 1000px) { .eq-grid { grid-template-columns: 1fr; } }
    .chart-box { position: relative; height: 285px; width: 100%; }

    .table-controls { display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 10px; margin-bottom: 10px; }
    .filter-pills { display: flex; flex-wrap: wrap; gap: 6px; }
    .search-input { background: var(--surface-3); border: 1px solid var(--border); color: var(--text); border-radius: 8px; padding: 6px 11px; font-size: 0.82rem; min-width: 230px; outline: none; }
    .table-scroll { overflow-x: auto; max-height: 520px; border: 1px solid var(--border); border-radius: 10px; }
    table { width: 100%; border-collapse: collapse; font-size: 0.81rem; font-variant-numeric: tabular-nums; white-space: nowrap; }
    thead th { position: sticky; top: 0; z-index: 2; background: #162442; color: #cbd5e1; padding: 9px 11px; border-bottom: 1px solid var(--border); cursor: pointer; user-select: none; text-align: right; }
    thead th.c, tbody td.c { text-align: center; } thead th.l, tbody td.l { text-align: left; }
    tbody td { padding: 8px 11px; border-bottom: 1px solid rgba(34, 52, 87, 0.65); text-align: right; }
    tbody tr { cursor: pointer; } tbody tr:nth-child(even) { background: rgba(255, 255, 255, 0.018); } tbody tr:hover { background: rgba(59, 130, 246, 0.16); }

    .tag { display: inline-block; padding: 2px 8px; border-radius: 6px; font-size: 0.74rem; font-weight: 700; }
    .tag-long { background: var(--up-soft); color: #fca5a5; border: 1px solid rgba(239, 68, 68, 0.4); }
    .tag-short { background: var(--short-soft); color: #7dd3fc; border: 1px solid rgba(2, 132, 199, 0.45); }
    .num-pos { color: #f87171; font-weight: 700; } .num-neg { color: #4ade80; font-weight: 700; }
    .empty-state { text-align: center; padding: 48px 20px; color: var(--muted); border: 1px dashed var(--border-hi); border-radius: 14px; background: rgba(15, 24, 43, 0.55); }
    .empty-state h3 { color: var(--text); margin: 0 0 8px; font-size: 1.08rem; }
    .open-banner { display: none; padding: 10px 14px; border-radius: 9px; background: rgba(245, 158, 11, 0.13); border: 1px solid rgba(245, 158, 11, 0.45); color: #fde68a; font-size: 0.83rem; margin-bottom: 10px; }
  </style>
</head>
<body>
<div class="container">
  <!-- Header -->
  <div class="header">
    <div>
      <h1>
        Python 通用互動回測與 K 線視覺化平台
        <span class="badge warn" id="statusPyBadge">Python 環境載入中…</span>
        <span class="badge" id="statusStockBadge">尚未上傳股票資料</span>
        <span class="badge" id="statusIndexBadge">大盤指數：未上傳</span>
      </h1>
      <div class="sub-info">
        純前端瀏覽器本機運算（輸入不閃爍）｜支援 <code>Backtester</code>／<code>run_strategy</code>、自訂技術指標副圖、台股法定稅費、信用交易（融資／融券）、自訂均線、前一方案對照與 5 頁 Excel 匯出。
      </div>
    </div>
    <div style="display:flex; gap:8px; flex-wrap:wrap;">
      <button class="btn" id="btnPinBaseline" onclick="togglePinBaseline()" disabled>📌 釘選目前為基準</button>
      <button class="btn primary" id="btnDlXlsx" onclick="exportExcel()" disabled>一鍵匯出 Excel (.xlsx)</button>
      <button class="btn accent" id="btnDlCsv" onclick="exportCSV()" disabled>下載明細 CSV</button>
    </div>
  </div>

  <!-- STEP 01: Data Upload -->
  <div class="card">
    <div class="card-header">
      <h2 class="card-title"><span class="step-pill">STEP 01</span>上傳歷史行情資料（Excel / CSV）</h2>
      <div style="display:flex; gap:8px; align-items:center; flex-wrap:wrap;">
        <span class="hint" id="uploadMsg">支援 XQ 與 TEJ 格式（自動偵測 UTF-8 / Big5、多檔多工作表、多證券代碼分股並快取）</span>
        <button class="btn sm danger" onclick="clearAllData()">清空本機資料</button>
      </div>
    </div>
    <div class="upload-grid">
      <div class="dropzone" id="dropStock" onclick="document.getElementById('inputStockFiles').click()">
        <input type="file" id="inputStockFiles" accept=".xlsx,.xls,.csv" multiple />
        <div class="dropzone-title"><span>📂 上傳股票 / ETF 歷史日線檔（必填・可多檔）</span><span class="btn sm primary" style="pointer-events:none;">選擇檔案</span></div>
        <div class="hint">自動擷取「證券代碼」或工作表名稱存入 IndexedDB（重開頁面免重傳）。需含：日期/時間、開、高、低、收。</div>
        <div class="chip-list" id="loadedStockChips"></div>
      </div>
      <div class="dropzone" id="dropIndex" onclick="document.getElementById('inputIndexFile').click()">
        <input type="file" id="inputIndexFile" accept=".xlsx,.xls,.csv" />
        <div class="dropzone-title"><span>📈 上傳大盤加權指數檔（選填・供濾網使用）</span><span class="btn sm" style="pointer-events:none;">選擇檔案</span></div>
        <div class="hint">匯入後以 <code>index_df</code> 傳入 Python 策略與技術指標（未上傳時為空 DataFrame）。</div>
        <div class="chip-list" id="loadedIndexChip"></div>
      </div>
    </div>
  </div>

  <!-- STEP 02: Strategy Code + Related Technical Indicators -->
  <div class="card">
    <div class="card-header">
      <h2 class="card-title"><span class="step-pill">STEP 02</span>Python 策略程式碼與本機策略庫</h2>
      <span class="hint">支援 <code>def strategy(bt, df, index_df, params)</code> 與 <code>def run_strategy(df, index_df, params)</code> 雙模式</span>
    </div>
    <div class="editor-bar">
      <input type="text" id="strategyName" class="inline-inp" style="width:185px;" value="通用雙均線範例" placeholder="輸入策略名稱" />
      <select id="strategyLibSelect" class="inline-inp" style="width:190px;" onchange="loadSavedStrategy()"><option value="">— 選擇已儲存策略 —</option></select>
      <button class="btn sm primary" onclick="parseStrategyParams(true, false)">解析程式碼 (覆寫參數)</button>
      <button class="btn sm" onclick="saveStrategyToLib()">儲存／覆蓋</button>
      <button class="btn sm" onclick="renameSavedStrategy()">重新命名</button>
      <button class="btn sm danger" onclick="deleteStrategyFromLib()">刪除</button>
      <button class="btn sm" onclick="document.getElementById('inputPyFile').click()">匯入 .py</button>
      <button class="btn sm" onclick="exportPyFile()">匯出 .py</button>
      <button class="btn sm" onclick="copyStrategySpec()">一鍵複製策略規範</button>
      <input type="file" id="inputPyFile" accept=".py,.txt" class="hidden" />
    </div>
    <textarea id="pyCodeEditor" class="py-editor" spellcheck="false" oninput="markParamsDirty()"></textarea>
    <details style="margin-top:9px;" open>
      <summary class="hint" style="cursor:pointer;">Python 策略輸出與除錯終端（print / Traceback）</summary>
      <div class="py-console" id="pyConsole">等待載入行情資料與執行回測…</div>
    </details>

    <div class="sub-section">
      <div class="sub-head">
        <h3 class="sub-title"><span class="sub-pill">相關技術指標</span>自訂副圖技術指標程式碼與參數（繪製於 STEP 07 K 線圖下方）</h3>
        <div style="display:flex; gap:10px; align-items:center; flex-wrap:wrap;">
          <label class="chk-line" style="font-size:0.8rem;"><input type="checkbox" id="chkEnableInd" checked onchange="onToggleIndEnable()" />顯示技術指標副圖</label>
          <button class="btn sm teal" id="btnRunIndOnly" onclick="runIndicatorOnly()" disabled>▶ 僅更新技術指標副圖</button>
        </div>
      </div>
      <div class="editor-bar">
        <input type="text" id="indName" class="inline-inp" style="width:165px;" value="MACD + RSI 雙副圖" placeholder="指標名稱" />
        <select id="indPresetSel" class="inline-inp" style="width:185px;" onchange="loadIndPreset()">
          <option value="">— 套用內建指標範本 —</option>
          <option value="macd_rsi">MACD + RSI（雙副圖）</option>
          <option value="kd">KD 隨機指標 (9,3,3)</option>
          <option value="natr">NATR 波動率結構 (5/10/60)</option>
        </select>
        <select id="indLibSelect" class="inline-inp" style="width:170px;" onchange="loadSavedInd()"><option value="">— 本機指標庫 —</option></select>
        <button class="btn sm primary" onclick="parseIndicatorParams(true, false)">解析指標參數</button>
        <button class="btn sm" onclick="saveIndToLib()">儲存／覆蓋</button>
        <button class="btn sm danger" onclick="deleteIndFromLib()">刪除</button>
        <button class="btn sm" onclick="copyIndicatorSpec()">複製指標語法規範</button>
      </div>
      <textarea id="indCodeEditor" class="py-editor ind-editor" spellcheck="false" oninput="markIndDirty()"></textarea>
      <div class="section-label" style="color:#5eead4;">相關技術指標參數（由上方指標 <code>PARAMS</code> 自動生成）</div>
      <div class="param-grid" id="indParamGrid"></div>
      <details id="indConsoleDetails" style="margin-top:8px;">
        <summary class="hint" style="cursor:pointer;">技術指標輸出與除錯訊息</summary>
        <div class="py-console" id="indConsole">尚無指標執行訊息。</div>
      </details>
    </div>
  </div>

  <!-- STEP 03: Statutory Tax & Trading Cost -->
  <div class="card">
    <div class="card-header">
      <h2 class="card-title"><span class="step-pill">STEP 03</span>交易成本與台股法定稅率設定</h2>
      <span class="hint">證交稅一律僅課於「賣出端」（多單出場賣出、空單進場賣出）；當沖減半獨立可控</span>
    </div>
    <div class="param-grid">
      <div class="field"><label>基準進場張數 (1張=1000股)</label><span class="var-name">OrderQty</span><input type="number" id="p_OrderQty" value="1" min="0.1" max="10000" step="0.1" oninput="updateCostPreview(); markParamsDirty();" /></div>
      <div class="field">
        <label>商品證交稅規則（自動辨識）</label><span class="var-name">Asset_Tax_Mode</span>
        <select id="p_AssetType" onchange="onAssetTypeChange()">
          <option value="etf">股票型 ETF（賣出 0.10%）</option>
          <option value="stock" selected>一般股票（波段賣出 0.30%）</option>
          <option value="custom">強制自訂固定稅率（不分當沖）</option>
          <option value="zero">0 成本純訊號對照（免稅免手續費）</option>
        </select>
      </div>
      <div class="field"><label>券商手續費折數（10折=0.1425%）</label><span class="var-name">Fee_Discount</span><input type="number" id="p_FeeDiscount" value="6" min="0" max="10" step="0.1" oninput="updateCostPreview(); markParamsDirty();" /></div>
      <div class="field"><label>波段賣出證交稅率 (%)</label><span class="var-name">Tax_Pct</span><input type="number" id="p_TaxPct" value="0.30" min="0" max="5" step="0.01" oninput="updateCostPreview(); markParamsDirty();" /></div>
      <div class="field"><label>同日當沖證交稅率 (%)</label><span class="var-name">Daytrade_Tax_Pct</span><input type="number" id="p_DaytradeTaxPct" value="0.15" min="0" max="5" step="0.01" oninput="updateCostPreview(); markParamsDirty();" /></div>
    </div>
    <div class="chk-row">
      <label class="chk-line"><input type="checkbox" id="chkAutoDaytrade" checked onchange="updateCostPreview(); markParamsDirty();" />一般股票同日進出自動套用當沖減半稅率（ETF 維持 0.10%）</label>
      <label class="chk-line"><input type="checkbox" id="chkMinFee20" onchange="updateCostPreview(); markParamsDirty();" />套用單邊最低手續費 20 元（分割還原低價股建議關閉）</label>
    </div>
    <div class="cost-preview" id="costPreviewBar"></div>
  </div>

  <!-- STEP 04 (NEW): Credit Trading (融資 / 融券與相關費用) -->
  <div class="card">
    <div class="card-header">
      <h2 class="card-title"><span class="step-pill">STEP 04</span>信用交易設定（融資買進 / 融券賣出與相關息費）</h2>
      <span class="hint">勾選後自動改以「自備款／保證金」計算槓桿報酬、按日曆天計息並追蹤最低維持率</span>
    </div>
    <div class="credit-grid">
      <div class="credit-box">
        <div class="credit-box-head">
          <label class="chk-line" style="font-weight:700; color:#fca5a5;">
            <input type="checkbox" id="chkMarginLong" onchange="toggleCreditInputs(); markParamsDirty();" />
            🔥 多單啟用「融資買進」（自備款槓桿＋融資利息）
          </label>
        </div>
        <div class="param-grid">
          <div class="field"><label>融資成數 (%)（上市60/上櫃50）</label><span class="var-name">Margin_Ratio_Pct</span><input type="number" id="p_MarginRatio" value="60" min="0" max="90" step="5" oninput="updateCreditPreview(); markParamsDirty();" disabled /></div>
          <div class="field"><label>融資年利率 (%)（日曆天/365）</label><span class="var-name">Margin_Rate_Pct</span><input type="number" id="p_MarginRate" value="6.50" min="0" max="20" step="0.05" oninput="updateCreditPreview(); markParamsDirty();" disabled /></div>
        </div>
      </div>

      <div class="credit-box">
        <div class="credit-box-head">
          <label class="chk-line" style="font-weight:700; color:#7dd3fc;">
            <input type="checkbox" id="chkShortMargin" onchange="toggleCreditInputs(); markParamsDirty();" />
            ❄️ 空單啟用「融券賣出」（融券費＋保證金＋息收）
          </label>
        </div>
        <div class="param-grid">
          <div class="field"><label>融券手續費 (%)（賣出端）</label><span class="var-name">Short_Fee_Pct</span><input type="number" id="p_ShortFeePct" value="0.08" min="0" max="2" step="0.01" oninput="updateCreditPreview(); markParamsDirty();" disabled /></div>
          <div class="field"><label>融券保證金成數 (%)</label><span class="var-name">Short_Margin_Pct</span><input type="number" id="p_ShortMarginPct" value="90" min="50" max="100" step="5" oninput="updateCreditPreview(); markParamsDirty();" disabled /></div>
          <div class="field"><label>融券利息年率 (%)（息收）</label><span class="var-name">Short_Int_Pct</span><input type="number" id="p_ShortIntPct" value="0.20" min="0" max="5" step="0.05" oninput="updateCreditPreview(); markParamsDirty();" disabled /></div>
        </div>
      </div>
    </div>
    <div class="credit-preview" id="creditPreviewBar"></div>
  </div>

  <!-- STEP 05: Target, Date Range & Strategy PARAMS -->
  <div class="card">
    <div class="card-header">
      <h2 class="card-title"><span class="step-pill">STEP 05</span>選擇標的、回測時間與策略參數設定</h2>
      <div style="display:flex; gap:10px; flex-wrap:wrap; align-items:center;">
        <span class="badge" id="runStateBadge">尚未執行回測</span>
        <button class="btn primary" id="btnRun" onclick="runBacktestAndRender()" disabled>▶ 執行回測</button>
      </div>
    </div>
    <div class="top-selector-bar">
      <div class="field"><label>選擇要檢視與回測的標的（自動從步驟 1 擷取）</label><span class="var-name">Target_Symbol</span><select id="selStock" onchange="onStockChange()" disabled><option value="">— 請先於 STEP 01 上傳股票資料檔 —</option></select></div>
      <div class="field"><label>回測開始時間</label><span class="var-name">StartDate</span><input type="date" id="p_StartDate" onchange="markParamsDirty()" disabled /></div>
      <div class="field"><label>回測結束時間</label><span class="var-name">EndDate</span><input type="date" id="p_EndDate" onchange="markParamsDirty()" disabled /></div>
      <div style="display:flex; flex-wrap:wrap; gap:6px; padding-bottom:4px;">
        <button class="btn sm" onclick="quickRange('all')">全區間</button>
        <button class="btn sm" onclick="quickRange('2020')">2020起</button>
        <button class="btn sm" onclick="quickRange('5y')">近5年</button>
        <button class="btn sm" onclick="quickRange('3y')">近3年</button>
        <button class="btn sm" onclick="quickRange('1y')">近1年</button>
      </div>
    </div>
    <div class="section-label" style="margin-top:0;">由 Python 策略 <code>PARAMS</code> 自動生成的參數</div>
    <div class="param-grid" id="dynamicParamGrid"></div>
  </div>

  <div id="emptyNotice" class="empty-state">
    <h3>尚未產出回測結果</h3>
    <p style="margin:0;">請於 <b>STEP 01</b> 上傳行情檔，確認 <b>STEP 02–05</b> 策略、技術指標、稅費與信用設定後，點擊 <b>「▶ 執行回測」</b>。</p>
  </div>

  <!-- Results Wrapper -->
  <div id="resultsArea" class="hidden">
    <!-- STEP 06: KPI & Comparison -->
    <div class="card">
      <div class="card-header">
        <h2 class="card-title"><span class="step-pill">STEP 06</span>自選統計數據面板（20 項指標）與前一方案績效比較</h2>
        <div style="display:flex; gap:6px; flex-wrap:wrap; align-items:center;">
          <span class="badge" id="baselineBadge">比較基準：尚無前一方案</span>
          <button class="btn sm danger" id="btnClearPrev" onclick="clearPrevScheme()" disabled>清除比較基準</button>
          <button class="btn sm" onclick="selectMetricPreset('core')">精簡核心</button>
          <button class="btn sm" onclick="selectMetricPreset('quant')">進階量化</button>
          <button class="btn sm" onclick="selectMetricPreset('all')">全部勾選</button>
        </div>
      </div>
      <div class="compare-box hidden" id="compareBox">
        <div class="compare-head">
          <strong style="font-size:0.88rem; color:#93c5fd;" id="compareTitle">📊 目前方案 vs 前一方案</strong>
          <div style="display:flex; gap:8px; align-items:center; flex-wrap:wrap;">
            <label class="chk-line" style="font-size:0.77rem;"><input type="checkbox" id="chkCompareAll19" onchange="renderCompareTable()" />顯示全部 20 項指標</label>
            <button class="btn sm" id="btnToggleCmpTbl" onclick="toggleCompareTable()">收合並排比較表</button>
          </div>
        </div>
        <div class="diff-pills" id="paramDiffPills"></div>
        <div class="table-scroll" id="compareTableWrap" style="max-height:360px;">
          <table>
            <thead><tr><th class="l">績效指標</th><th id="thPrevCol">前一方案 / 基準</th><th id="thCurCol">目前方案</th><th>變動差值 (新 - 舊)</th><th class="c">優劣判定</th></tr></thead>
            <tbody id="compareTableBody"></tbody>
          </table>
        </div>
      </div>
      <div class="metric-picker" id="metricPicker"></div>
      <div class="kpi-grid" id="kpiGrid"></div>
    </div>

    <!-- STEP 07: Interactive K-Line + Synchronized Technical Indicator Sub-Panes -->
    <div class="card">
      <div class="card-header">
        <h2 class="card-title"><span class="step-pill">STEP 07</span>互動 K 線與技術指標副圖檢視（🔥 多單 / ❄️ 空單・自訂均線＋同步副圖）</h2>
        <div class="hint">滾輪縮放、拖曳平移、滑鼠移至 🔥/❄️ 顯示詳情並高亮連線；下方技術指標副圖與主圖共用時間軸與十字游標。</div>
      </div>
      <div class="kline-shell dark-chart" id="klineShell">
        <div class="xq-topbar">
          <div class="xq-quote">
            <span class="xq-symbol" id="xqSymName">—</span>
            <span class="xq-price" id="xqClose">—</span>
            <span id="xqChg">—</span>
            <div class="xq-ohlcv" id="xqOhlcv"></div>
          </div>
          <div class="xq-toolbar">
            <div id="overlayToggleWrap" style="display:flex; flex-wrap:wrap; gap:8px; align-items:center; margin-right:6px;"></div>
            <button class="xq-btn" onclick="panChart(-25)">◀</button>
            <button class="xq-btn" onclick="panChart(25)">▶</button>
            <button class="xq-btn" onclick="zoomChart(0.75)">＋</button>
            <button class="xq-btn" onclick="zoomChart(1.35)">－</button>
            <button class="xq-btn" onclick="resetKlineView()">預設視角</button>
            <button class="xq-btn" onclick="fitAllKline()">全區間</button>
            <button class="xq-btn" onclick="toggleChartTheme()">深/淺色底</button>
          </div>
        </div>
        <div class="ma-custom-bar">
          <div class="ma-ctrl-group">
            <strong>自訂均線：</strong>
            <select id="maTypeSel" class="ma-inp"><option value="SMA">SMA</option><option value="EMA">EMA</option></select>
            <input type="number" id="maPeriodInp" class="ma-inp" value="20" min="2" max="500" step="1" style="width:68px;" onkeydown="if(event.key==='Enter') addCustomMA();" />
            <input type="color" id="maColorInp" class="ma-color-inp" value="#06b6d4" />
            <label style="display:inline-flex; align-items:center; gap:3px; cursor:pointer;"><input type="checkbox" id="maDashChk" /> 虛線</label>
            <button class="xq-btn on" onclick="addCustomMA()">＋ 加入均線</button>
            <span style="opacity:0.45;">｜</span><span>快選：</span>
            <button class="xq-btn" data-qma="5" onclick="quickToggleMA(5)">5MA</button>
            <button class="xq-btn" data-qma="10" onclick="quickToggleMA(10)">10MA</button>
            <button class="xq-btn" data-qma="20" onclick="quickToggleMA(20)">20MA</button>
            <button class="xq-btn" data-qma="60" onclick="quickToggleMA(60)">60MA</button>
            <button class="xq-btn" data-qma="120" onclick="quickToggleMA(120)">120MA</button>
            <button class="xq-btn" data-qma="240" onclick="quickToggleMA(240)">240MA</button>
            <button class="xq-btn" onclick="clearCustomMAs()">清除自訂</button>
          </div>
          <div class="ma-ctrl-group" id="customMaChips"></div>
        </div>
        <div class="kline-canvas-wrap" id="klineWrap">
          <canvas id="klineCanvas"></canvas>
          <div class="trade-tooltip" id="tradeTooltip"></div>
        </div>
        <div class="kline-slider-bar">
          <span id="klineRangeText">—</span>
          <input type="range" id="klineScroll" min="0" max="100" value="100" oninput="onSliderScroll(this.value)" />
          <span>🔥 紅實心=多單進場 / 紅空心=多單出場 ｜ ❄️ 藍實心=空單進場 / 藍空心=空單回補</span>
        </div>
      </div>
    </div>

    <!-- STEP 08: Trade Log Table (在淨值與回撤上方) -->
    <div class="card">
      <div class="card-header">
        <h2 class="card-title"><span class="step-pill">STEP 08</span>逐筆交易紀錄（共 <span id="tradeCountSpan">0</span> 筆・點擊任意列立即定位 K 線）</h2>
        <div style="display:flex; gap:8px; flex-wrap:wrap;">
          <button class="btn sm primary" onclick="exportExcel()">一鍵匯出多頁 Excel (.xlsx)</button>
          <button class="btn sm accent" onclick="exportCSV()">下載明細 CSV</button>
        </div>
      </div>
      <div class="open-banner" id="openPosBanner"></div>
      <div class="table-controls">
        <div class="filter-pills" id="filterPills">
          <button class="btn sm active" onclick="setTableFilter('all', this)">全部</button>
          <button class="btn sm" onclick="setTableFilter('long', this)">🔥 僅多單</button>
          <button class="btn sm" onclick="setTableFilter('short', this)">❄️ 僅空單</button>
          <button class="btn sm" onclick="setTableFilter('win', this)">僅獲利</button>
          <button class="btn sm" onclick="setTableFilter('loss', this)">僅虧損</button>
        </div>
        <input type="text" class="search-input" id="tableSearch" placeholder="搜尋日期、進出場訊息、交易別或自訂欄位..." oninput="renderTable()">
      </div>
      <div class="table-scroll">
        <table><thead id="tradeTableHead"></thead><tbody id="tradeTableBody"></tbody></table>
      </div>
    </div>

    <!-- STEP 09: Equity & Drawdown (已移至交易明細下方) -->
    <div class="card">
      <div class="card-header">
        <h2 class="card-title"><span class="step-pill">STEP 09</span>逐日 MTM 複利淨值與回撤對照（目前方案 vs 前一方案 vs Buy &amp; Hold）</h2>
        <label class="chk-line" style="font-size:0.79rem;"><input type="checkbox" id="chkLogEq" checked onchange="renderEqCharts()" /> 淨值對數座標</label>
      </div>
      <div class="eq-grid">
        <div class="chart-box"><canvas id="eqChart"></canvas></div>
        <div class="chart-box"><canvas id="ddChart"></canvas></div>
      </div>
    </div>
  </div>
</div>

<script>
// =========================================================================
// 1. 全域狀態、範本與 20 項指標定義
// =========================================================================
const STOCK_META = new Map();
let ACTIVE_STOCK_BARS = [], TSE_DATA = [];
let dataWorker = null, dataReqId = 0, activeLoadToken = 0;
const dataPending = new Map();
let pyWorker = null, pyReady = false, pyReqId = 0;
const pyPending = new Map();

let currentRes = null, prevRes = null, isBaselinePinned = false, runHistory = [];
let currentIndicators = [];
let parsedParamSchema = {}, lastParsedCode = '', parsedIndSchema = {}, lastParsedIndCode = '';
let currentFilter = 'all', currentSort = { key: 'no', asc: true };
let eqChartInst = null, ddChartInst = null;

const CUSTOM_MA_PALETTE = ['#06b6d4','#ec4899','#84cc16','#eab308','#c084fc','#fb7185','#2dd4bf','#f97316'];
let customMaColorIdx = 0, customMAs = [];
function loadCustomMAs() {
  try { const r = JSON.parse(localStorage.getItem('py_bt_custom_mas_v1') || '[]'); if (Array.isArray(r)) { customMAs = r.filter(x => x && (x.type === 'SMA' || x.type === 'EMA') && Number(x.period) >= 2); customMaColorIdx = customMAs.length % CUSTOM_MA_PALETTE.length; } } catch (_) { customMAs = []; }
}
const saveCustomMAs = () => { try { localStorage.setItem('py_bt_custom_mas_v1', JSON.stringify(customMAs)); } catch (_) {} };
const kState = { viewStart: 0, viewCount: 120, hoverBar: -1, hoverTradeNo: -1, pinnedTradeNo: -1, isDragging: false, dragStartX: 0, dragStartView: 0, markerBoxes: [], layout: null, overlayVisible: {} };

const DEFAULT_PY_CODE = `PARAMS = {
    "Fast_MA": {"value": 5, "label": "短均線期數", "min": 2, "max": 60, "step": 1},
    "Slow_MA": {"value": 20, "label": "長均線期數", "min": 3, "max": 240, "step": 1},
    "StopLoss_Pct": {"value": 5.0, "label": "硬停損 % (0=關閉)", "min": 0, "max": 30, "step": 0.5},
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
`;

const IND_PRESETS = {
  macd_rsi: {
    name: 'MACD + RSI 雙副圖',
    code: `PARAMS = {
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
`
  },
  kd: {
    name: 'KD 隨機指標 (9,3,3)',
    code: `PARAMS = {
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
`
  },
  natr: {
    name: 'NATR 波動率結構 (5/10/60)',
    code: `PARAMS = {
    "Short_N": {"value": 5,  "label": "短波動 NATR 期數", "min": 2, "max": 30, "step": 1},
    "Mid_N":   {"value": 10, "label": "中波動 NATR 期數", "min": 5, "max": 60, "step": 1},
    "Long_N":  {"value": 60, "label": "季波動 NATR 期數", "min": 20, "max": 240, "step": 5}
}

def indicator(ind, df, index_df, params):
    ind.pane_title("EMA-NATR% 波動率結構", pane=0)
    ind.line(f"NATR{int(params['Short_N'])}%", NATR(df, params["Short_N"]), color="#f59e0b", pane=0)
    ind.line(f"NATR{int(params['Mid_N'])}%", NATR(df, params["Mid_N"]), color="#38bdf8", pane=0)
    ind.line(f"NATR{int(params['Long_N'])}%", NATR(df, params["Long_N"]), color="#a855f7", dash=True, pane=0)
`
  }
};

const STRATEGY_SPEC_TEXT = `【策略格式規範】
1. 頂部宣告 PARAMS = {...}（支援簡寫或 dict：value/label/min/max/step/options）。
2. 入口函式擇一：
   [A] def strategy(bt, df, index_df, params): 內建 SMA, EMA, ATR, NATR, RSI, MACD, KD, CROSSOVER, CROSSUNDER；bt.plot() 疊圖，bt.buy/short/close 下單。
   [B] def run_strategy(df, index_df, params): 回傳 trades 清單或 {"trades":[...],"open_position":...,"overlays":...}。`;

const IND_SPEC_TEXT = `【相關技術指標副圖規範】
1. 頂部宣告 PARAMS = {...}，按「解析指標參數」自動生成參數框。
2. 定義 def indicator(ind, df, index_df, params):
   - 內建：SMA, EMA, ATR, NATR, RSI, MACD, KD
   - 多副圖：ind.pane_title("標題", pane=0) / ind.line(...) / ind.hist(...) / ind.hline(...)`;

const METRIC_DEFS = [
  { id: 'totalTrades',    label: '交易次數', group: 'core', checked: true,  higherBetter: null },
  { id: 'avgRet',         label: '平均獲利 (單筆淨報酬)', group: 'core', checked: true,  higherBetter: true },
  { id: 'totalRet',       label: '逐日複利總報酬率', group: 'core', checked: true,  higherBetter: true },
  { id: 'cagr',           label: '複利年報酬率 (CAGR)', group: 'core', checked: true,  higherBetter: true },
  { id: 'mdd',            label: '真實逐日最大回撤 (MDD)', group: 'core', checked: true,  higherBetter: true },
  { id: 'winRate',        label: '勝率 (勝 / 敗)', group: 'core', checked: true,  higherBetter: true },
  { id: 'avgWinLoss',     label: '均勝 / 均敗', group: 'quant', checked: true,  higherBetter: true },
  { id: 'payoff',         label: '賺賠比 (Payoff)', group: 'quant', checked: true,  higherBetter: true },
  { id: 'profitFactor',   label: '獲利因子 (PF)', group: 'quant', checked: true,  higherBetter: true },
  { id: 'sharpe',         label: 'Sharpe Ratio', group: 'quant', checked: true,  higherBetter: true },
  { id: 'sortino',        label: 'Sortino Ratio', group: 'quant', checked: false, higherBetter: true },
  { id: 'calmar',         label: 'Calmar Ratio', group: 'quant', checked: false, higherBetter: true },
  { id: 'omega',          label: 'Omega Ratio (vs 0)', group: 'quant', checked: false, higherBetter: true },
  { id: 'avgHold',        label: '平均持有交易日', group: 'core', checked: true,  higherBetter: null },
  { id: 'totalCostNtd',   label: '累計交易稅費 (元)', group: 'quant', checked: false, higherBetter: false },
  { id: 'totalCreditNtd', label: '累計信用息費 (元)', group: 'quant', checked: false, higherBetter: false },
  { id: 'totalPnlNtd',    label: '累計淨損益 (元)', group: 'core', checked: true,  higherBetter: true },
  { id: 'consec',         label: '最大連勝 / 連敗', group: 'quant', checked: false, higherBetter: null },
  { id: 'exposure',       label: '多空曝險時間佔比', group: 'quant', checked: false, higherBetter: null },
  { id: 'bhCompare',      label: '標的 Buy & Hold 對照', group: 'core', checked: true,  higherBetter: null }
];
const selectedMetrics = new Set(METRIC_DEFS.filter(m => m.checked).map(m => m.id));
const escHtml = (s) => String(s ?? '').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
const fmtPct = (v, sign = true) => (v === null || v === undefined || isNaN(v)) ? '—' : (!isFinite(v) ? '∞' : (sign && v > 0 ? '+' : '') + v.toFixed(2) + '%');
const fmtNtd = (v) => (v === null || v === undefined || isNaN(v)) ? '—' : (v > 0 ? '+' : '') + Math.round(v).toLocaleString('zh-TW');
const calDaysBetween = (d1, d2) => {
  const a = Date.parse(d1 + 'T00:00:00Z'), b = Date.parse(d2 + 'T00:00:00Z');
  return (Number.isFinite(a) && Number.isFinite(b)) ? Math.max(0, Math.round((b - a) / 86400000)) : 0;
};

// =========================================================================
// 2. Blob Worker #1：背景行情解析與 IndexedDB 快取
// =========================================================================
const DATA_WORKER_CODE = `
importScripts('https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js');
const DB_NAME = 'py_universal_backtest_v2', S_STK = 'stocks', S_META = 'meta';
const openDB = () => new Promise((res, rej) => {
  const r = indexedDB.open(DB_NAME, 1);
  r.onupgradeneeded = () => {
    if (!r.result.objectStoreNames.contains(S_STK)) r.result.createObjectStore(S_STK);
    if (!r.result.objectStoreNames.contains(S_META)) r.result.createObjectStore(S_META);
  };
  r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error);
});
const dbPut = async (st, k, v) => { const d = await openDB(); return new Promise((res, rej) => { const tx = d.transaction(st, 'readwrite'); tx.objectStore(st).put(v, k); tx.oncomplete = () => res(); tx.onerror = () => rej(tx.error); }); };
const dbGet = async (st, k) => { const d = await openDB(); return new Promise((res, rej) => { const q = d.transaction(st, 'readonly').objectStore(st).get(k); q.onsuccess = () => res(q.result); q.onerror = () => rej(q.error); }); };
const dbClear = async () => { const d = await openDB(); return new Promise((res, rej) => { const tx = d.transaction([S_STK, S_META], 'readwrite'); tx.objectStore(S_STK).clear(); tx.objectStore(S_META).clear(); tx.oncomplete = () => res(); tx.onerror = () => rej(tx.error); }); };

const normKey = (k) => String(k || '').replace(/\\s+/g, '').replace(/[()（）]/g, '').toLowerCase();
function findCol(sample, cands) {
  const keys = Object.keys(sample || {});
  for (const c of cands) { const t = normKey(c), hit = keys.find(k => normKey(k) === t); if (hit) return hit; }
  for (const c of cands) { const t = normKey(c), hit = keys.find(k => normKey(k).includes(t)); if (hit) return hit; }
  return null;
}
function parseSafeDate(v) {
  if (v === null || v === undefined || v === '') return '';
  if (v instanceof Date && !isNaN(v)) return v.getFullYear() + '-' + String(v.getMonth() + 1).padStart(2, '0') + '-' + String(v.getDate()).padStart(2, '0');
  if (typeof v === 'number') {
    if (v >= 19000101 && v <= 21001231) { const s = String(Math.round(v)); return s.slice(0,4)+'-'+s.slice(4,6)+'-'+s.slice(6,8); }
    if (v > 20000 && v < 80000 && XLSX.SSF) { const dc = XLSX.SSF.parse_date_code(v); if (dc && dc.y) return dc.y + '-' + String(dc.m).padStart(2,'0') + '-' + String(dc.d).padStart(2,'0'); }
  }
  const s = String(v).trim().replace(/\\//g, '-').replace(/\\./g, '-');
  if (/^\\d{8}$/.test(s)) return s.slice(0,4)+'-'+s.slice(4,6)+'-'+s.slice(6,8);
  const m = s.match(/^(\\d{4})-(\\d{1,2})-(\\d{1,2})/);
  return m ? m[1] + '-' + m[2].padStart(2,'0') + '-' + m[3].padStart(2,'0') : '';
}
const toNum = (v) => (v === null || v === undefined || v === '') ? NaN : (typeof v === 'number' ? v : parseFloat(String(v).replace(/,/g, '').trim()));
async function readWB(file) {
  const buf = await file.arrayBuffer();
  if (/\\.(csv|txt)$/i.test(file.name)) {
    let text; try { text = new TextDecoder('utf-8', { fatal: true }).decode(buf); } catch (_) { text = new TextDecoder('big5').decode(buf); }
    return XLSX.read(text, { type: 'string', cellDates: true });
  }
  return XLSX.read(buf, { type: 'array', cellDates: true });
}
function extractGrouped(rows, fallback) {
  const sample = rows.find(r => r && Object.keys(r).length > 0); if (!sample) return {};
  const cDate = findCol(sample, ['時間','年月日','交易日期','日期','date','datetime']);
  const cOpen = findCol(sample, ['開盤價元','開盤價','開盤','open']);
  const cHigh = findCol(sample, ['最高價元','最高價','最高','high']);
  const cLow  = findCol(sample, ['最低價元','最低價','最低','low']);
  const cClose= findCol(sample, ['收盤價元','收盤價','收盤','close']);
  const cVol  = findCol(sample, ['成交量張','成交量','成交股數','總量','volume']);
  const cSym  = findCol(sample, ['證券代碼','股票代碼','商品代碼','代碼','symbol','ticker']);
  const cName = findCol(sample, ['簡稱','證券名稱','商品名稱','名稱','name']);
  if (!cDate || !cClose) throw new Error('找不到必要欄位（日期／時間 與 收盤價）。');
  const extras = Object.keys(sample).filter(k => ![cDate,cOpen,cHigh,cLow,cClose,cVol,cSym,cName].includes(k) && /^(sma|ema|ma|atr|rsi|macd|均線)/i.test(normKey(k)));
  const grouped = {};
  for (const r of rows) {
    const dt = parseSafeDate(r[cDate]), c = toNum(r[cClose]);
    if (!dt || !Number.isFinite(c) || c <= 0) continue;
    const o = Number.isFinite(toNum(r[cOpen])) ? toNum(r[cOpen]) : c;
    const h = Number.isFinite(toNum(r[cHigh])) ? toNum(r[cHigh]) : Math.max(o, c);
    const l = Number.isFinite(toNum(r[cLow]))  ? toNum(r[cLow])  : Math.min(o, c);
    const v = Number.isFinite(toNum(r[cVol]))  ? toNum(r[cVol])  : 0;
    let sym = cSym ? String(r[cSym] ?? '').trim() : '';
    const nm = cName ? String(r[cName] ?? '').trim() : '';
    if (sym && nm && !sym.includes(nm)) sym += ' ' + nm;
    if (!sym) sym = fallback;
    const bar = { date: dt, open: o, high: h, low: l, close: c, volume: v };
    for (const ek of extras) { const ev = toNum(r[ek]); if (Number.isFinite(ev)) bar[ek] = ev; }
    (grouped[sym] || (grouped[sym] = [])).push(bar);
  }
  return grouped;
}
self.onmessage = async (e) => {
  const m = e.data || {};
  try {
    if (m.type === 'parseStocks') {
      const meta = (await dbGet(S_META, 'stockMeta')) || {}; let totalRows = 0;
      for (const file of m.files) {
        self.postMessage({ id: m.id, progress: true, message: '正在解析 ' + file.name + '…', rows: totalRows });
        const wb = await readWB(file), base = file.name.replace(/\\.[^.]+$/, ''), merged = {};
        for (const sn of wb.SheetNames) {
          const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { defval: null, raw: true });
          if (!rows.length) continue;
          const fb = wb.SheetNames.length > 1 ? sn : (sn && sn !== 'Sheet1' ? sn : base);
          for (const [sym, bars] of Object.entries(extractGrouped(rows, fb))) { (merged[sym] || (merged[sym] = [])).push(...bars); totalRows += bars.length; }
        }
        for (const [sym, bars] of Object.entries(merged)) {
          const map = new Map();
          for (const b of ((await dbGet(S_STK, sym)) || [])) map.set(b.date, b);
          for (const b of bars) map.set(b.date, b);
          const sorted = Array.from(map.values()).sort((a, b) => a.date.localeCompare(b.date));
          await dbPut(S_STK, sym, sorted);
          meta[sym] = { symbol: sym, count: sorted.length, minDate: sorted[0].date, maxDate: sorted[sorted.length - 1].date };
        }
      }
      await dbPut(S_META, 'stockMeta', meta);
      self.postMessage({ id: m.id, ok: true, result: { symbols: Object.values(meta), totalRows } });
    } else if (m.type === 'parseIndex') {
      const wb = await readWB(m.file), allIdx = [];
      for (const sn of wb.SheetNames) {
        const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { defval: null, raw: true });
        if (!rows.length) continue;
        for (const bars of Object.values(extractGrouped(rows, 'TSE'))) allIdx.push(...bars);
      }
      const map = new Map(); allIdx.forEach(b => map.set(b.date, b));
      const sorted = Array.from(map.values()).sort((a, b) => a.date.localeCompare(b.date));
      if (!sorted.length) throw new Error('大盤檔內未解析到有效日期與收盤價。');
      await dbPut(S_STK, '__INDEX__', sorted);
      const im = { fileName: m.file.name, count: sorted.length, minDate: sorted[0].date, maxDate: sorted[sorted.length - 1].date };
      await dbPut(S_META, 'indexMeta', im);
      self.postMessage({ id: m.id, ok: true, result: im });
    } else if (m.type === 'loadSelection') {
      self.postMessage({ id: m.id, ok: true, result: { bars: (await dbGet(S_STK, m.symbol)) || [], tse: (await dbGet(S_STK, '__INDEX__')) || [] } });
    } else if (m.type === 'restoreAll') {
      const sm = (await dbGet(S_META, 'stockMeta')) || {};
      self.postMessage({ id: m.id, ok: true, result: { symbols: Object.values(sm), index: (await dbGet(S_META, 'indexMeta')) || null } });
    } else if (m.type === 'clearAll') {
      await dbClear(); self.postMessage({ id: m.id, ok: true, result: true });
    }
  } catch (err) { self.postMessage({ id: m.id, ok: false, error: err && err.message ? err.message : String(err) }); }
};
`;

// =========================================================================
// 3. Blob Worker #2：Pyodide 策略＋相關技術指標雙引擎
// =========================================================================
const PY_WORKER_CODE = `
let pyodide = null;
const PY_BOOTSTRAP = \`
import ast, json, math
import numpy as np
import pandas as pd

def SMA(series, n):
    s = pd.Series(series) if not isinstance(series, pd.Series) else series
    return s.rolling(int(n)).mean()
def EMA(series, n):
    s = pd.Series(series) if not isinstance(series, pd.Series) else series
    return s.ewm(span=int(n), adjust=False).mean()
def ATR(df_or_high, low=None, close=None, n=20, mode="ema"):
    if isinstance(df_or_high, pd.DataFrame):
        h, l, c, period = df_or_high["high"], df_or_high["low"], df_or_high["close"], int(low if low is not None else n)
    else:
        h, l, c, period = pd.Series(df_or_high), pd.Series(low), pd.Series(close), int(n)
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
    low_n, high_n = df["low"].rolling(int(n)).min(), df["high"].rolling(int(n)).max()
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
        return [None if (v is None or (isinstance(v, float) and (math.isnan(v) or math.isinf(v)))) else float(v) for v in pd.Series(series).tolist()]
    if isinstance(series, dict):
        return {str(k): (None if (v is None or (isinstance(v, float) and (math.isnan(v) or math.isinf(v)))) else float(v)) for k, v in series.items()}
    return []

class Backtester:
    def __init__(self, df, params):
        self._df, self._params = df, params
        self._dates = df["date"].astype(str).tolist()
        self._closes = df["close"].astype(float).tolist()
        self._start = str(params.get("StartDate", ""))
        self._end = str(params.get("EndDate", "9999-12-31"))
        self._default_qty = float(params.get("OrderQty", 1) or 1)
        self.position = 0; self.entry_price = 0.0; self.entry_date = ""; self.entry_bar = -1
        self.entry_label = ""; self.entry_extra = {}; self.qty = self._default_qty
        self.last_exit_bar = -9999; self.regime = 0; self._cur_bar = 0
        self._trades = []; self._overlays = {}
    def _in_window(self, d): return (not self._start or d >= self._start) and (not self._end or d <= self._end)
    @property
    def hold_bars(self): return max(0, self._cur_bar - self.entry_bar) if self.position != 0 and self.entry_bar >= 0 else 0
    def plot(self, name, series, color=None, dash=False): self._overlays[str(name)] = {"values": _clean_vals(series), "color": color, "dash": bool(dash)}
    def close(self, i, price=None, label="平倉", extra=None):
        i = int(i); xd = self._dates[i]
        if self._end and xd > self._end: return
        self._cur_bar = i
        if self.position == 0: return
        xp = float(price) if price is not None else float(self._closes[i])
        side = "多" if self.position > 0 else "空"
        merged = dict(self.entry_extra)
        if isinstance(extra, dict): merged.update(extra)
        if self._in_window(self.entry_date) and self._in_window(xd):
            self._trades.append({"dir": side, "entry_date": self.entry_date, "entry_price": self.entry_price, "entry_label": self.entry_label or ("買進" if side == "多" else "放空"), "exit_date": xd, "exit_price": xp, "exit_label": str(label or "平倉"), "qty": self.qty, "extra": merged})
        self.position, self.entry_price, self.entry_date, self.entry_bar = 0, 0.0, "", -1
        self.entry_label, self.entry_extra, self.last_exit_bar, self.regime = "", {}, i, 0
    def buy(self, i, price=None, qty=None, label="買進", extra=None):
        i = int(i); ed = self._dates[i]
        if (self._end and ed > self._end) or (self._start and ed < self._start): return
        self._cur_bar = i; ep = float(price) if price is not None else float(self._closes[i])
        if self.position < 0: self.close(i, price=ep, label=label, extra=extra)
        if self.position == 0:
            self.position, self.entry_price, self.entry_date, self.entry_bar = 1, ep, ed, i
            self.entry_label = str(label or "買進"); self.entry_extra = dict(extra) if isinstance(extra, dict) else {}
            self.qty = float(qty) if qty is not None else self._default_qty
    def short(self, i, price=None, qty=None, label="放空", extra=None):
        i = int(i); ed = self._dates[i]
        if (self._end and ed > self._end) or (self._start and ed < self._start): return
        self._cur_bar = i; ep = float(price) if price is not None else float(self._closes[i])
        if self.position > 0: self.close(i, price=ep, label=label, extra=extra)
        if self.position == 0:
            self.position, self.entry_price, self.entry_date, self.entry_bar = -1, ep, ed, i
            self.entry_label = str(label or "放空"); self.entry_extra = dict(extra) if isinstance(extra, dict) else {}
            self.qty = float(qty) if qty is not None else self._default_qty
    def finalize(self):
        open_pos = None
        if self.position != 0 and self._in_window(self.entry_date):
            open_pos = {"dir": "多" if self.position > 0 else "空", "entry_date": self.entry_date, "entry_price": self.entry_price, "entry_label": self.entry_label, "qty": self.qty, "extra": self.entry_extra}
        return {"trades": self._trades, "open_position": open_pos, "overlays": self._overlays}

class IndicatorBuilder:
    def __init__(self, df): self._df = df; self._panes = {}
    def _get(self, pane):
        p = str(pane)
        if p not in self._panes: self._panes[p] = {"id": p, "title": "", "series": [], "hlines": []}
        return self._panes[p]
    def pane_title(self, title, pane=0): self._get(pane)["title"] = str(title)
    def line(self, name, series, color=None, width=1.6, dash=False, pane=0): self._get(pane)["series"].append({"type": "line", "name": str(name), "values": _clean_vals(series), "color": color, "width": float(width), "dash": bool(dash)})
    def hist(self, name, series, up_color="#ef4444", down_color="#22c55e", pane=0): self._get(pane)["series"].append({"type": "hist", "name": str(name), "values": _clean_vals(series), "up_color": up_color, "down_color": down_color})
    def hline(self, value, color="#64748b", dash=True, label="", pane=0): self._get(pane)["hlines"].append({"value": float(value), "color": color, "dash": bool(dash), "label": str(label)})
    def finalize(self): return {"panes": list(self._panes.values())}

def _parse_params_ast(code_str):
    for node in ast.parse(code_str).body:
        if isinstance(node, ast.Assign) and any(isinstance(t, ast.Name) and t.id == "PARAMS" for t in node.targets):
            val = ast.literal_eval(node.value)
            if isinstance(val, dict): return json.dumps(val, ensure_ascii=False)
    return "{}"
def _norm_ov(raw_ov):
    out = {}
    if not isinstance(raw_ov, dict): return out
    for k, v in raw_ov.items(): out[str(k)] = v if (isinstance(v, dict) and "values" in v) else {"values": _clean_vals(v), "color": None, "dash": False}
    return out
def _base_ns():
    return {"__builtins__": __builtins__, "pd": pd, "np": np, "math": math, "SMA": SMA, "EMA": EMA, "ATR": ATR, "NATR": NATR, "RSI": RSI, "MACD": MACD, "KD": KD, "CROSSOVER": CROSSOVER, "CROSSUNDER": CROSSUNDER, "Backtester": Backtester, "IndicatorBuilder": IndicatorBuilder}
def _exec_strategy(code_str, data_json, index_json, params_json):
    df = pd.DataFrame(json.loads(data_json)); idx_list = json.loads(index_json)
    index_df = pd.DataFrame(idx_list) if idx_list else pd.DataFrame(columns=["date","open","high","low","close","volume"])
    params = json.loads(params_json); ns = _base_ns(); exec(code_str, ns)
    if "strategy" in ns and callable(ns["strategy"]):
        bt = Backtester(df, params); ns["strategy"](bt, df, index_df, params)
        return json.dumps(bt.finalize(), ensure_ascii=False, default=lambda x: x.tolist() if hasattr(x, "tolist") else str(x))
    if "run_strategy" in ns and callable(ns["run_strategy"]):
        raw = ns["run_strategy"](df, index_df, params)
        res = {"trades": raw, "open_position": None, "overlays": {}} if isinstance(raw, list) else {"trades": raw.get("trades", []), "open_position": raw.get("open_position", None), "overlays": _norm_ov(raw.get("overlays", {}))}
        return json.dumps(res, ensure_ascii=False, default=lambda x: x.tolist() if hasattr(x, "tolist") else str(x))
    raise ValueError("找不到入口函式：請定義 def strategy(bt, df, index_df, params): 或 def run_strategy(df, index_df, params):")
def _exec_indicator(code_str, data_json, index_json, params_json):
    df = pd.DataFrame(json.loads(data_json)); idx_list = json.loads(index_json)
    index_df = pd.DataFrame(idx_list) if idx_list else pd.DataFrame(columns=["date","open","high","low","close","volume"])
    params = json.loads(params_json); ns = _base_ns(); exec(code_str, ns)
    if "indicator" in ns and callable(ns["indicator"]):
        ind = IndicatorBuilder(df); ns["indicator"](ind, df, index_df, params)
        return json.dumps(ind.finalize(), ensure_ascii=False)
    if "calc_indicator" in ns and callable(ns["calc_indicator"]):
        raw = ns["calc_indicator"](df, index_df, params)
        if isinstance(raw, dict) and "panes" in raw: return json.dumps(raw, ensure_ascii=False)
        ind = IndicatorBuilder(df)
        if isinstance(raw, dict):
            for k, v in raw.items(): ind.line(k, v)
        return json.dumps(ind.finalize(), ensure_ascii=False)
    raise ValueError("找不到指標入口函式：請定義 def indicator(ind, df, index_df, params): 或 def calc_indicator(df, index_df, params):")
\`;

self.onmessage = async (e) => {
  const m = e.data || {};
  try {
    if (m.type === 'init') {
      importScripts('https://cdn.jsdelivr.net/pyodide/v0.26.2/full/pyodide.js');
      pyodide = await loadPyodide({ indexURL: 'https://cdn.jsdelivr.net/pyodide/v0.26.2/full/' });
      self.postMessage({ type: 'progress', msg: 'Python 核心就緒，安裝 pandas / numpy…' });
      await pyodide.loadPackage(['pandas', 'numpy']);
      pyodide.runPython(PY_BOOTSTRAP);
      self.postMessage({ type: 'ready' });
    } else if (m.type === 'parseParams') {
      const jsonStr = pyodide.globals.get('_parse_params_ast')(m.code);
      self.postMessage({ id: m.id, ok: true, result: JSON.parse(jsonStr) });
    } else if (m.type === 'run' || m.type === 'runInd') {
      const logs = [];
      pyodide.setStdout({ batched: s => logs.push(s) }); pyodide.setStderr({ batched: s => logs.push(s) });
      const fn = pyodide.globals.get(m.type === 'run' ? '_exec_strategy' : '_exec_indicator');
      const resJson = fn(m.code, JSON.stringify(m.data), JSON.stringify(m.index), JSON.stringify(m.params));
      self.postMessage({ id: m.id, ok: true, result: JSON.parse(resJson), stdout: logs.join('\\n') });
    }
  } catch (err) { self.postMessage({ id: m.id, ok: false, error: err && err.message ? err.message : String(err) }); }
};
`;

function initDataWorker() {
  if (dataWorker) return dataWorker;
  dataWorker = new Worker(URL.createObjectURL(new Blob([DATA_WORKER_CODE], { type: 'text/javascript' })));
  dataWorker.onmessage = (e) => {
    const m = e.data || {}, p = dataPending.get(m.id); if (!p) return;
    if (m.progress) { if (p.onProgress) p.onProgress(m); return; }
    dataPending.delete(m.id); m.ok ? p.resolve(m.result) : p.reject(new Error(m.error || '資料處理失敗'));
  };
  return dataWorker;
}
const callDataWorker = (type, payload = {}, onProgress = null) => new Promise((resolve, reject) => { const id = ++dataReqId; dataPending.set(id, { resolve, reject, onProgress }); initDataWorker().postMessage({ id, type, ...payload }); });

function initPyWorker() {
  if (pyWorker) return pyWorker;
  pyWorker = new Worker(URL.createObjectURL(new Blob([PY_WORKER_CODE], { type: 'text/javascript' })));
  pyWorker.onmessage = (e) => {
    const m = e.data || {};
    if (m.type === 'progress') { const b = document.getElementById('statusPyBadge'); b.textContent = m.msg; b.className = 'badge warn'; return; }
    if (m.type === 'ready') {
      pyReady = true; const b = document.getElementById('statusPyBadge'); b.textContent = 'Python 3.12 (pandas/numpy) 就緒'; b.className = 'badge ok';
      if (ACTIVE_STOCK_BARS.length) document.getElementById('btnRun').disabled = false;
      parseStrategyParams(false, true); parseIndicatorParams(false, true); return;
    }
    const p = pyPending.get(m.id); if (!p) return; pyPending.delete(m.id);
    m.ok ? p.resolve({ result: m.result, stdout: m.stdout || '' }) : p.reject(new Error(m.error || 'Python 執行錯誤'));
  };
  pyWorker.onerror = () => { const b = document.getElementById('statusPyBadge'); b.textContent = 'Python 載入失敗（請檢查網路）'; b.className = 'badge warn'; };
  pyWorker.postMessage({ type: 'init' });
  return pyWorker;
}
const callPyWorker = (type, payload = {}) => new Promise((resolve, reject) => { const id = ++pyReqId; pyPending.set(id, { resolve, reject }); initPyWorker().postMessage({ id, type, ...payload }); });

// =========================================================================
// 4. STEP 01 / STEP 03 / STEP 04：資料匯入、法定稅費與信用交易（融資/融券）
// =========================================================================
async function parseStockFiles(fileList) {
  const msg = document.getElementById('uploadMsg'); msg.textContent = '正在背景解析行情檔案並寫入本機 IndexedDB…';
  try {
    const res = await callDataWorker('parseStocks', { files: Array.from(fileList) }, (p) => { msg.textContent = `${p.message}（已處理 ${Number(p.rows || 0).toLocaleString('zh-TW')} 筆）`; });
    STOCK_META.clear(); res.symbols.forEach(item => STOCK_META.set(item.symbol, item));
    refreshStockDropdown(); msg.textContent = `匯入完成：共 ${STOCK_META.size} 檔標的（${Number(res.totalRows).toLocaleString('zh-TW')} 筆）已快取。`;
    if (STOCK_META.size) await onStockChange();
  } catch (err) { msg.textContent = `匯入失敗：${err.message}`; alert(err.message); }
}
async function parseIndexFile(file) {
  if (!file) return; const msg = document.getElementById('uploadMsg'); msg.textContent = '正在背景解析大盤指數檔…';
  try {
    const meta = await callDataWorker('parseIndex', { file });
    const b = document.getElementById('statusIndexBadge'); b.textContent = `大盤指數：${meta.minDate} ~ ${meta.maxDate} (${meta.count}日)`; b.className = 'badge ok';
    document.getElementById('loadedIndexChip').innerHTML = `<span class="stock-chip selected">📈 ${escHtml(meta.fileName)} (${meta.count}筆)</span>`;
    msg.textContent = `大盤資料已存入 IndexedDB（${meta.count.toLocaleString('zh-TW')} 筆）。`;
    if (document.getElementById('selStock').value) await onStockChange();
  } catch (err) { msg.textContent = `大盤匯入失敗：${err.message}`; alert(err.message); }
}
async function restoreSavedData() {
  try {
    const res = await callDataWorker('restoreAll'); STOCK_META.clear(); (res.symbols || []).forEach(item => STOCK_META.set(item.symbol, item));
    if (res.index && res.index.count > 0) {
      const b = document.getElementById('statusIndexBadge'); b.textContent = `大盤指數：${res.index.minDate} ~ ${res.index.maxDate} (${res.index.count}日)`; b.className = 'badge ok';
      document.getElementById('loadedIndexChip').innerHTML = `<span class="stock-chip selected">📈 ${escHtml(res.index.fileName || '已快取大盤')} (${res.index.count}筆)</span>`;
    }
    if (STOCK_META.size) { refreshStockDropdown(); document.getElementById('uploadMsg').textContent = `已從本機 IndexedDB 自動還原 ${STOCK_META.size} 檔標的。`; await onStockChange(); }
  } catch (_) {}
}
function refreshStockDropdown() {
  const sel = document.getElementById('selStock'), prev = sel.value; sel.innerHTML = '';
  const names = Array.from(STOCK_META.keys()).sort((a, b) => a.localeCompare(b, 'zh-Hant'));
  names.forEach(nm => { const m = STOCK_META.get(nm), o = document.createElement('option'); o.value = nm; o.textContent = `${nm}（${m.minDate} ~ ${m.maxDate}｜${m.count.toLocaleString('zh-TW')}日）`; sel.appendChild(o); });
  if (prev && STOCK_META.has(prev)) sel.value = prev; else if (names.length) sel.value = names[0];
  const has = names.length > 0; sel.disabled = !has; document.getElementById('p_StartDate').disabled = !has; document.getElementById('p_EndDate').disabled = !has; document.getElementById('btnRun').disabled = !has;
  const sb = document.getElementById('statusStockBadge'); sb.textContent = has ? `已載入 ${names.length} 檔標的` : '尚未上傳股票資料'; sb.className = has ? 'badge ok' : 'badge';
  renderStockChips();
}
function renderStockChips() {
  const wrap = document.getElementById('loadedStockChips'), cur = document.getElementById('selStock').value; wrap.replaceChildren();
  for (const [nm, m] of STOCK_META.entries()) {
    const c = document.createElement('span'); c.className = `stock-chip ${nm === cur ? 'selected' : ''}`; c.textContent = `${nm} (${m.count}日)`;
    c.onclick = (e) => { e.stopPropagation(); document.getElementById('selStock').value = nm; onStockChange(); }; wrap.appendChild(c);
  }
}
function autoDetectAssetTax(sym) {
  const el = document.getElementById('p_AssetType'); if (el.value === 'zero' || el.value === 'custom') return;
  const s = String(sym || '').trim().toUpperCase(); el.value = (/^00\d+/.test(s) || /(ETF|正2|反1|槓桿|反向)/.test(s)) ? 'etf' : 'stock'; onAssetTypeChange(false);
}
function onAssetTypeChange(markDirty = true) {
  const v = document.getElementById('p_AssetType').value, taxEl = document.getElementById('p_TaxPct'), dtEl = document.getElementById('p_DaytradeTaxPct'), discEl = document.getElementById('p_FeeDiscount'), autoDt = document.getElementById('chkAutoDaytrade');
  if (v === 'etf') { taxEl.value = '0.10'; dtEl.value = '0.10'; autoDt.checked = false; autoDt.disabled = true; if (Number(discEl.value) === 0) discEl.value = '6'; }
  else if (v === 'stock') { taxEl.value = '0.30'; dtEl.value = '0.15'; autoDt.disabled = false; autoDt.checked = true; if (Number(discEl.value) === 0) discEl.value = '6'; }
  else if (v === 'custom') { autoDt.disabled = false; }
  else if (v === 'zero') { taxEl.value = '0.00'; dtEl.value = '0.00'; discEl.value = '0'; autoDt.checked = false; autoDt.disabled = true; }
  updateCostPreview(); if (markDirty) markParamsDirty();
}
function updateCostPreview() {
  const mode = document.getElementById('p_AssetType').value, disc = Math.max(0, parseFloat(document.getElementById('p_FeeDiscount').value) || 0);
  const tax = Math.max(0, parseFloat(document.getElementById('p_TaxPct').value) || 0), dtTax = Math.max(0, parseFloat(document.getElementById('p_DaytradeTaxPct').value) || 0);
  const autoDt = document.getElementById('chkAutoDaytrade').checked, min20 = document.getElementById('chkMinFee20').checked;
  const effFee = mode === 'zero' ? 0 : 0.1425 * (disc / 10), effTax = mode === 'zero' ? 0 : tax, effDtTax = mode === 'zero' ? 0 : (autoDt ? dtTax : tax);
  document.getElementById('costPreviewBar').innerHTML = `<span>實效單邊手續費：<b>${effFee.toFixed(4)}%</b>${min20?'（低消20元）':''}</span><span>波段賣出稅：<b>${effTax.toFixed(2)}%</b></span><span>同日當沖稅：<b>${effDtTax.toFixed(2)}%</b></span><span>現股波段來回稅費估計：<b>${(effFee*2+effTax).toFixed(4)}%</b></span>`;
}
function toggleCreditInputs() {
  const mOn = document.getElementById('chkMarginLong').checked, sOn = document.getElementById('chkShortMargin').checked;
  document.getElementById('p_MarginRatio').disabled = !mOn; document.getElementById('p_MarginRate').disabled = !mOn;
  document.getElementById('p_ShortFeePct').disabled = !sOn; document.getElementById('p_ShortMarginPct').disabled = !sOn; document.getElementById('p_ShortIntPct').disabled = !sOn;
  updateCreditPreview();
}
function updateCreditPreview() {
  const mOn = document.getElementById('chkMarginLong').checked, mr = Math.min(90, Math.max(0, parseFloat(document.getElementById('p_MarginRatio').value) || 0)), mRate = Math.max(0, parseFloat(document.getElementById('p_MarginRate').value) || 0);
  const sOn = document.getElementById('chkShortMargin').checked, sf = Math.max(0, parseFloat(document.getElementById('p_ShortFeePct').value) || 0), sm = Math.min(100, Math.max(10, parseFloat(document.getElementById('p_ShortMarginPct').value) || 90)), si = Math.max(0, parseFloat(document.getElementById('p_ShortIntPct').value) || 0);
  const lLev = mOn ? (100 / Math.max(5, 100 - mr)) : 1, sLev = sOn ? (100 / sm) : 1;
  const lTxt = mOn ? `融資 ${mr.toFixed(0)}%（自備 ${(100-mr).toFixed(0)}%・${lLev.toFixed(2)}x 槓桿｜年息 ${mRate.toFixed(2)}%）` : '現股（1.00x・無融資息）';
  const sTxt = sOn ? `融券保證金 ${sm.toFixed(0)}%（${sLev.toFixed(2)}x｜融券費 ${sf.toFixed(2)}%｜息收 ${si.toFixed(2)}%）` : '未啟用融券（1.00x・無融券費）';
  document.getElementById('creditPreviewBar').innerHTML = `<span>🔥 多單模式：<b>${lTxt}</b></span><span>❄️ 空單模式：<b>${sTxt}</b></span>`;
}
async function onStockChange() {
  const sym = document.getElementById('selStock').value; if (!sym || !STOCK_META.has(sym)) return;
  const token = ++activeLoadToken;
  try {
    const res = await callDataWorker('loadSelection', { symbol: sym }); if (token !== activeLoadToken) return;
    ACTIVE_STOCK_BARS = res.bars || []; TSE_DATA = res.tse || []; renderStockChips(); autoDetectAssetTax(sym);
    if (ACTIVE_STOCK_BARS.length) { const minD = ACTIVE_STOCK_BARS[0].date, maxD = ACTIVE_STOCK_BARS[ACTIVE_STOCK_BARS.length - 1].date, s = document.getElementById('p_StartDate'), e = document.getElementById('p_EndDate'); s.min = e.min = minD; s.max = e.max = maxD; s.value = minD; e.value = maxD; }
    markParamsDirty();
  } catch (err) { alert(`載入標的失敗：${err.message}`); }
}
function quickRange(type) {
  if (!ACTIVE_STOCK_BARS.length) return;
  const minD = ACTIVE_STOCK_BARS[0].date, maxD = ACTIVE_STOCK_BARS[ACTIVE_STOCK_BARS.length - 1].date; let start = minD;
  if (type === '2020') start = '2020-01-01' > minD ? '2020-01-01' : minD;
  else if (['5y','3y','1y'].includes(type)) { const p = maxD.split('-').map(Number); const iso = `${p[0] - parseInt(type, 10)}-${String(p[1]).padStart(2,'0')}-${String(p[2]).padStart(2,'0')}`; start = iso > minD ? iso : minD; }
  document.getElementById('p_StartDate').value = start; document.getElementById('p_EndDate').value = maxD; markParamsDirty();
}
async function clearAllData() {
  activeLoadToken++; STOCK_META.clear(); ACTIVE_STOCK_BARS = []; TSE_DATA = [];
  currentRes = null; prevRes = null; isBaselinePinned = false; runHistory = []; currentIndicators = [];
  document.getElementById('inputStockFiles').value = ''; document.getElementById('inputIndexFile').value = '';
  document.getElementById('loadedIndexChip').innerHTML = ''; document.getElementById('statusIndexBadge').textContent = '大盤指數：未上傳'; document.getElementById('statusIndexBadge').className = 'badge';
  document.getElementById('resultsArea').classList.add('hidden'); document.getElementById('emptyNotice').classList.remove('hidden');
  ['btnDlXlsx','btnDlCsv','btnPinBaseline','btnRunIndOnly'].forEach(id => document.getElementById(id).disabled = true);
  refreshStockDropdown(); await callDataWorker('clearAll'); document.getElementById('uploadMsg').textContent = '已清空頁面資料與本機 IndexedDB。';
}

// =========================================================================
// 5. STEP 02：策略 & 相關技術指標 PARAMS 解析與本機庫
// =========================================================================
function jsFallbackParseParams(code) {
  const m = code.match(/PARAMS\s*=\s*\{/); if (!m) return {};
  const open = code.indexOf('{', m.index); let depth = 0, quote = null, inCom = false, end = -1;
  for (let i = open; i < code.length; i++) {
    const c = code[i];
    if (inCom) { if (c === '\n') inCom = false; continue; }
    if (quote) { if (c === quote && code[i - 1] !== '\\') quote = null; continue; }
    if (c === '#') { inCom = true; continue; }
    if (c === '"' || c === "'") { quote = c; continue; }
    if (c === '{') depth++; else if (c === '}' && --depth === 0) { end = i + 1; break; }
  }
  if (end < 0) return {};
  const body = code.slice(open, end); let cleaned = '', q = null;
  for (let i = 0; i < body.length; i++) {
    const c = body[i];
    if (q) { cleaned += c; if (c === q && body[i - 1] !== '\\') q = null; }
    else if (c === '"' || c === "'") { q = c; cleaned += '"'; }
    else if (c === '#') { while (i < body.length && body[i] !== '\n') i++; cleaned += '\n'; }
    else cleaned += c;
  }
  try { return JSON.parse(cleaned.replace(/\bTrue\b/g,'true').replace(/\bFalse\b/g,'false').replace(/\bNone\b/g,'null').replace(/,\s*([}\]])/g,'$1')); } catch (_) { return {}; }
}
function collectParamsByAttr(attr) {
  const out = {};
  document.querySelectorAll(`[${attr}]`).forEach(el => {
    const k = el.getAttribute(attr), t = el.dataset.pyType;
    out[k] = t === 'bool' ? el.checked : (t === 'int' ? Math.round(Number(el.value) || 0) : (t === 'float' ? (Number(el.value) || 0) : el.value));
  });
  return out;
}
function renderParamFields(gridId, schema, attr, preserveCurrent, isInd) {
  const prevVals = preserveCurrent ? collectParamsByAttr(attr) : {};
  const grid = document.getElementById(gridId); grid.innerHTML = '';
  const entries = Object.entries(schema || {});
  if (!entries.length) { grid.innerHTML = '<div class="hint" style="grid-column:1/-1;">程式碼未宣告 <code>PARAMS = {...}</code>（無額外可調參數）。</div>'; return; }
  const onChg = isInd ? markIndDirty : markParamsDirty;
  for (const [key, rawCfg] of entries) {
    const cfg = (rawCfg && typeof rawCfg === 'object' && !Array.isArray(rawCfg)) ? rawCfg : { value: rawCfg };
    const defVal = (preserveCurrent && prevVals[key] !== undefined) ? prevVals[key] : cfg.value;
    const div = document.createElement('div'); div.className = 'field';
    const lbl = document.createElement('label'); lbl.textContent = cfg.label || key;
    const vn = document.createElement('span'); vn.className = isInd ? 'var-name ind-var' : 'var-name'; vn.textContent = key;
    div.append(lbl, vn);
    if (Array.isArray(cfg.options)) {
      const sel = document.createElement('select'); sel.setAttribute(attr, key); sel.dataset.pyType = 'select';
      cfg.options.forEach(ov => { const o = document.createElement('option'); o.value = o.textContent = String(ov); sel.appendChild(o); });
      if (defVal !== undefined) sel.value = String(defVal); sel.onchange = onChg; div.appendChild(sel);
    } else if (typeof cfg.value === 'boolean') {
      const wrap = document.createElement('label'); wrap.className = 'chk-line'; wrap.style.marginTop = '5px';
      const chk = document.createElement('input'); chk.type = 'checkbox'; chk.setAttribute(attr, key); chk.dataset.pyType = 'bool'; chk.checked = Boolean(defVal);
      chk.onchange = () => { wrap.lastChild.textContent = chk.checked ? '開啟 (True)' : '關閉 (False)'; onChg(); };
      wrap.append(chk, document.createTextNode(chk.checked ? '開啟 (True)' : '關閉 (False)')); div.appendChild(wrap);
    } else if (typeof cfg.value === 'number') {
      const inp = document.createElement('input'); inp.type = 'number'; inp.setAttribute(attr, key);
      inp.dataset.pyType = (Number.isInteger(cfg.value) && (!cfg.step || Number.isInteger(cfg.step))) ? 'int' : 'float';
      inp.value = defVal !== undefined ? String(defVal) : '0';
      if (cfg.min !== undefined) inp.min = String(cfg.min); if (cfg.max !== undefined) inp.max = String(cfg.max);
      inp.step = cfg.step !== undefined ? String(cfg.step) : (inp.dataset.pyType === 'int' ? '1' : '0.1'); inp.onchange = onChg; div.appendChild(inp);
    } else {
      const inp = document.createElement('input'); inp.type = 'text'; inp.setAttribute(attr, key); inp.dataset.pyType = 'str';
      inp.value = defVal !== undefined ? String(defVal) : ''; inp.onchange = onChg; div.appendChild(inp);
    }
    grid.appendChild(div);
  }
}
async function parseStrategyParams(notify = false, preserveCurrent = false) {
  const code = document.getElementById('pyCodeEditor').value;
  try {
    const schema = pyReady ? (await callPyWorker('parseParams', { code })).result : jsFallbackParseParams(code);
    parsedParamSchema = schema || {}; renderParamFields('dynamicParamGrid', parsedParamSchema, 'data-py-param', preserveCurrent, false); lastParsedCode = code;
    if (notify) { const c = document.getElementById('pyConsole'); c.className = 'py-console'; c.textContent = `策略 PARAMS 解析完成：共 ${Object.keys(parsedParamSchema).length} 個參數（已更新至 STEP 05）。`; }
  } catch (err) { const c = document.getElementById('pyConsole'); c.className = 'py-console err'; c.textContent = `策略 PARAMS 語法錯誤：\n${err.message}`; }
}
async function parseIndicatorParams(notify = false, preserveCurrent = false) {
  const code = document.getElementById('indCodeEditor').value;
  try {
    const schema = pyReady ? (await callPyWorker('parseParams', { code })).result : jsFallbackParseParams(code);
    parsedIndSchema = schema || {}; renderParamFields('indParamGrid', parsedIndSchema, 'data-ind-param', preserveCurrent, true); lastParsedIndCode = code;
    if (notify) { const c = document.getElementById('indConsole'); c.className = 'py-console'; c.textContent = `技術指標 PARAMS 解析完成：共 ${Object.keys(parsedIndSchema).length} 個參數。`; }
  } catch (err) { const c = document.getElementById('indConsole'); c.className = 'py-console err'; c.textContent = `技術指標 PARAMS 語法錯誤：\n${err.message}`; document.getElementById('indConsoleDetails').open = true; }
}
function getAllRunParams() {
  return {
    ...collectParamsByAttr('data-py-param'),
    StrategyName: (document.getElementById('strategyName').value || '未命名策略').trim(),
    Symbol: document.getElementById('selStock').value,
    StartDate: document.getElementById('p_StartDate').value,
    EndDate: document.getElementById('p_EndDate').value,
    OrderQty: Math.max(0.01, parseFloat(document.getElementById('p_OrderQty').value) || 1),
    AssetType: document.getElementById('p_AssetType').value,
    FeeDiscount: Math.max(0, parseFloat(document.getElementById('p_FeeDiscount').value) || 0),
    TaxPct: Math.max(0, parseFloat(document.getElementById('p_TaxPct').value) || 0),
    DaytradeTaxPct: Math.max(0, parseFloat(document.getElementById('p_DaytradeTaxPct').value) || 0),
    AutoDaytradeTax: document.getElementById('chkAutoDaytrade').checked,
    MinFee20: document.getElementById('chkMinFee20').checked,
    UseMarginLong: document.getElementById('chkMarginLong').checked,
    MarginRatioPct: Math.min(90, Math.max(0, parseFloat(document.getElementById('p_MarginRatio').value) || 0)),
    MarginRatePct: Math.max(0, parseFloat(document.getElementById('p_MarginRate').value) || 0),
    UseShortMargin: document.getElementById('chkShortMargin').checked,
    ShortFeePct: Math.max(0, parseFloat(document.getElementById('p_ShortFeePct').value) || 0),
    ShortMarginPct: Math.min(100, Math.max(10, parseFloat(document.getElementById('p_ShortMarginPct').value) || 90)),
    ShortInterestPct: Math.max(0, parseFloat(document.getElementById('p_ShortIntPct').value) || 0)
  };
}
function markParamsDirty() { if (!currentRes) return; const btn = document.getElementById('btnRun'), b = document.getElementById('runStateBadge'); btn.classList.add('dirty-pulse'); btn.textContent = '▶ 參數已變更・執行回測'; b.textContent = '參數已調整（待執行）'; b.className = 'badge warn'; }
function markIndDirty() { if (!currentRes) return; const btn = document.getElementById('btnRunIndOnly'); btn.classList.add('dirty-pulse'); btn.textContent = '▶ 指標已調整・更新副圖'; }
function onToggleIndEnable() { if (currentRes) drawKline(); }

const getStrategyLib = () => { try { return JSON.parse(localStorage.getItem('py_bt_lib_v1') || '{}'); } catch (_) { return {}; } };
function setStrategyLib(obj) { localStorage.setItem('py_bt_lib_v1', JSON.stringify(obj)); refreshStrategyLibDropdown(); }
function refreshStrategyLibDropdown() { const lib = getStrategyLib(), sel = document.getElementById('strategyLibSelect'), cur = sel.value; sel.innerHTML = '<option value="">— 選擇已儲存策略 —</option>' + Object.keys(lib).sort((a,b)=>a.localeCompare(b,'zh-Hant')).map(k=>`<option value="${escHtml(k)}">${escHtml(k)}</option>`).join(''); if (cur && lib[cur]) sel.value = cur; }
function saveStrategyToLib() { const nm = document.getElementById('strategyName').value.trim(); if (!nm) return alert('請輸入策略名稱。'); const lib = getStrategyLib(); lib[nm] = document.getElementById('pyCodeEditor').value; setStrategyLib(lib); document.getElementById('strategyLibSelect').value = nm; alert(`已儲存策略「${nm}」。`); }
function renameSavedStrategy() { const sel = document.getElementById('strategyLibSelect'), oldN = sel.value || document.getElementById('strategyName').value.trim(), newN = (prompt('請輸入新的策略名稱：', oldN) || '').trim(); if (!newN || newN === oldN) return; const lib = getStrategyLib(); if (sel.value && lib[sel.value] !== undefined) { if (lib[newN] !== undefined && !confirm(`策略庫已有「${newN}」，確定覆蓋？`)) return; lib[newN] = lib[sel.value]; delete lib[sel.value]; setStrategyLib(lib); sel.value = newN; } document.getElementById('strategyName').value = newN; }
function loadSavedStrategy() { const nm = document.getElementById('strategyLibSelect').value; if (!nm) return; const lib = getStrategyLib(); if (lib[nm] !== undefined) { document.getElementById('strategyName').value = nm; document.getElementById('pyCodeEditor').value = lib[nm]; parseStrategyParams(true, false); markParamsDirty(); } }
function deleteStrategyFromLib() { const nm = document.getElementById('strategyLibSelect').value; if (!nm) return alert('請先選擇要刪除的策略。'); if (!confirm(`確定刪除「${nm}」？`)) return; const lib = getStrategyLib(); delete lib[nm]; setStrategyLib(lib); }
function exportPyFile() { const nm = (document.getElementById('strategyName').value || 'strategy').trim().replace(/[\\/:*?"<>|]/g, '_'), a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([document.getElementById('pyCodeEditor').value], { type: 'text/x-python;charset=utf-8' })); a.download = `${nm}.py`; a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 1000); }
function copyStrategySpec() { navigator.clipboard.writeText(STRATEGY_SPEC_TEXT).then(() => alert('已複製策略規範！')).catch(() => alert(STRATEGY_SPEC_TEXT)); }

const getIndLib = () => { try { return JSON.parse(localStorage.getItem('py_ind_lib_v1') || '{}'); } catch (_) { return {}; } };
function setIndLib(obj) { localStorage.setItem('py_ind_lib_v1', JSON.stringify(obj)); refreshIndLibDropdown(); }
function refreshIndLibDropdown() { const lib = getIndLib(), sel = document.getElementById('indLibSelect'), cur = sel.value; sel.innerHTML = '<option value="">— 本機指標庫 —</option>' + Object.keys(lib).sort((a,b)=>a.localeCompare(b,'zh-Hant')).map(k=>`<option value="${escHtml(k)}">${escHtml(k)}</option>`).join(''); if (cur && lib[cur]) sel.value = cur; }
function loadIndPreset() { const k = document.getElementById('indPresetSel').value; if (!k || !IND_PRESETS[k]) return; document.getElementById('indName').value = IND_PRESETS[k].name; document.getElementById('indCodeEditor').value = IND_PRESETS[k].code; parseIndicatorParams(true, false); markIndDirty(); document.getElementById('indPresetSel').value = ''; }
function saveIndToLib() { const nm = document.getElementById('indName').value.trim(); if (!nm) return alert('請輸入指標名稱。'); const lib = getIndLib(); lib[nm] = document.getElementById('indCodeEditor').value; setIndLib(lib); document.getElementById('indLibSelect').value = nm; alert(`已儲存技術指標「${nm}」。`); }
function loadSavedInd() { const nm = document.getElementById('indLibSelect').value; if (!nm) return; const lib = getIndLib(); if (lib[nm] !== undefined) { document.getElementById('indName').value = nm; document.getElementById('indCodeEditor').value = lib[nm]; parseIndicatorParams(true, false); markIndDirty(); } }
function deleteIndFromLib() { const nm = document.getElementById('indLibSelect').value; if (!nm) return alert('請先選擇要刪除的指標。'); if (!confirm(`確定刪除技術指標「${nm}」？`)) return; const lib = getIndLib(); delete lib[nm]; setIndLib(lib); }
function copyIndicatorSpec() { navigator.clipboard.writeText(IND_SPEC_TEXT).then(() => alert('已複製技術指標規範！')).catch(() => alert(IND_SPEC_TEXT)); }

function alignIndicatorPanes(rawInd, barsOut) {
  if (!rawInd || !Array.isArray(rawInd.panes)) return [];
  return rawInd.panes.map(pn => ({
    id: pn.id || '0', title: pn.title || '', hlines: Array.isArray(pn.hlines) ? pn.hlines : [],
    series: (pn.series || []).map(s => {
      const vals = s.values, mapped = new Array(barsOut.length).fill(null);
      if (Array.isArray(vals)) { for (let i = 0; i < barsOut.length; i++) { const fi = barsOut[i].fullIdx; if (fi >= 0 && fi < vals.length && vals[fi] !== null && Number.isFinite(Number(vals[fi]))) mapped[i] = Number(vals[fi]); } }
      else if (vals && typeof vals === 'object') { for (let i = 0; i < barsOut.length; i++) { const v = vals[barsOut[i].date]; if (v !== null && v !== undefined && Number.isFinite(Number(v))) mapped[i] = Number(v); } }
      return { ...s, values: mapped };
    })
  }));
}
async function computeIndicatorsForReport(report) {
  const con = document.getElementById('indConsole'), enabled = document.getElementById('chkEnableInd').checked, code = (document.getElementById('indCodeEditor').value || '').trim();
  if (!enabled || !code) { currentIndicators = []; return; }
  if (code !== lastParsedIndCode) await parseIndicatorParams(false, true);
  const indParams = { ...collectParamsByAttr('data-ind-param'), StartDate: report.params.StartDate, EndDate: report.params.EndDate };
  const { result, stdout } = await callPyWorker('runInd', { code, data: ACTIVE_STOCK_BARS, index: TSE_DATA, params: indParams });
  currentIndicators = alignIndicatorPanes(result, report.bars);
  con.className = 'py-console'; con.textContent = (stdout ? `[指標 print]\n${stdout}\n\n` : '') + `✅ 技術指標計算完成：共 ${currentIndicators.length} 個同步副圖。`;
}
async function runIndicatorOnly() {
  if (!currentRes) return alert('請先執行一次回測再更新指標副圖。'); if (!pyReady) return alert('Python 環境尚在下載中，請稍候。');
  const btn = document.getElementById('btnRunIndOnly'), con = document.getElementById('indConsole'); btn.disabled = true;
  try {
    document.getElementById('chkEnableInd').checked = true; await computeIndicatorsForReport(currentRes);
    btn.classList.remove('dirty-pulse'); btn.textContent = '▶ 僅更新技術指標副圖'; drawKline();
    document.getElementById('klineShell').scrollIntoView({ behavior: 'smooth', block: 'center' });
  } catch (err) { con.className = 'py-console err'; con.textContent = `❌ 技術指標執行失敗：\n${err.message}`; document.getElementById('indConsoleDetails').open = true; }
  finally { btn.disabled = false; }
}

// =========================================================================
// 6. 回測引擎（含台股法定稅費 ＋ STEP 04 融資/融券息費、槓桿與維持率）
// =========================================================================
const calcLegFee = (amt, rate, min20) => (rate <= 0 || amt <= 0) ? 0 : (min20 ? Math.max(20, amt * rate) : amt * rate);

function buildBacktestReport(rawPy, params) {
  const start = params.StartDate, end = params.EndDate, subBars = ACTIVE_STOCK_BARS.filter(b => b.date >= start && b.date <= end);
  if (subBars.length < 2) throw new Error('所選回測區間內有效 K 線不足 2 根。');

  const dateToLocalIdx = new Map(), fullDateToIdx = new Map();
  ACTIVE_STOCK_BARS.forEach((b, i) => fullDateToIdx.set(b.date, i));
  subBars.forEach((b, i) => dateToLocalIdx.set(b.date, i));

  const isZero = params.AssetType === 'zero';
  const feeRate = isZero ? 0 : 0.001425 * (params.FeeDiscount / 10.0);
  const baseTaxRate = isZero ? 0 : (params.TaxPct / 100.0);
  const dtTaxRate = isZero ? 0 : (params.DaytradeTaxPct / 100.0);

  const useMarginLong = Boolean(params.UseMarginLong);
  const marginRatio = Math.min(0.95, Math.max(0, (params.MarginRatioPct || 0) / 100.0));
  const marginRate = Math.max(0, (params.MarginRatePct || 0) / 100.0);
  const ownLongRatio = useMarginLong ? (1.0 - marginRatio) : 1.0;

  const useShortMargin = Boolean(params.UseShortMargin);
  const shortFeeRate = useShortMargin ? Math.max(0, (params.ShortFeePct || 0) / 100.0) : 0;
  const shortMarginRatio = useShortMargin ? Math.min(1.0, Math.max(0.1, (params.ShortMarginPct || 90) / 100.0)) : 1.0;
  const shortIntRate = useShortMargin ? Math.max(0, (params.ShortInterestPct || 0) / 100.0) : 0;

  const validTrades = []; let inferredOpen = null;
  for (const rt of (Array.isArray(rawPy.trades) ? rawPy.trades : [])) {
    const ed = String(rt.entry_date || '').slice(0, 10), xd = String(rt.exit_date || '').slice(0, 10);
    const dir = (['空','short','sell','S',-1,'-1'].includes(rt.dir)) ? '空' : '多';
    const ep = Number(rt.entry_price), xp = Number(rt.exit_price), qty = Number(rt.qty) > 0 ? Number(rt.qty) : params.OrderQty;
    if (dateToLocalIdx.has(ed) && xd > end && Number.isFinite(ep) && ep > 0) { inferredOpen = { dir, entry_date: ed, entry_price: ep, entry_label: rt.entry_label, qty, extra: rt.extra }; continue; }
    if (!dateToLocalIdx.has(ed) || !dateToLocalIdx.has(xd)) continue;
    const eIdx = dateToLocalIdx.get(ed), xIdx = dateToLocalIdx.get(xd);
    if (xIdx < eIdx || !Number.isFinite(ep) || !Number.isFinite(xp) || ep <= 0 || xp <= 0) continue;

    const shares = qty * 1000, entryAmt = ep * shares, exitAmt = xp * shares, calDays = calDaysBetween(ed, xd);
    const taxRate = (!isZero && params.AutoDaytradeTax && params.AssetType !== 'etf' && ed === xd) ? dtTaxRate : baseTaxRate;
    const eFee = calcLegFee(entryAmt, feeRate, params.MinFee20), xFee = calcLegFee(exitAmt, feeRate, params.MinFee20);
    let taxNtd = 0, grossPnl = 0, ownCap = entryAmt, creditCost = 0, minMaintPct = null;

    if (dir === '多') {
      taxNtd = exitAmt * taxRate; grossPnl = exitAmt - entryAmt; ownCap = entryAmt * ownLongRatio;
      if (useMarginLong && marginRatio > 0) {
        creditCost = (entryAmt * marginRatio) * marginRate * (calDays / 365.0);
        let minL = Infinity; for (let k = eIdx; k <= xIdx; k++) if (subBars[k].low < minL) minL = subBars[k].low;
        minMaintPct = (minL / (ep * marginRatio)) * 100.0;
      }
    } else {
      taxNtd = entryAmt * taxRate; grossPnl = entryAmt - exitAmt; ownCap = entryAmt * shortMarginRatio;
      if (useShortMargin) {
        const bFee = entryAmt * shortFeeRate, coll = Math.max(0, entryAmt - eFee - taxNtd - bFee);
        creditCost = bFee - (ownCap + coll) * shortIntRate * (calDays / 365.0);
        let maxH = 0; for (let k = eIdx; k <= xIdx; k++) if (subBars[k].high > maxH) maxH = subBars[k].high;
        minMaintPct = maxH > 0 ? ((ep * (1.0 + shortMarginRatio)) / maxH) * 100.0 : null;
      }
    }
    const feeTaxNtd = eFee + xFee + taxNtd, totalCost = feeTaxNtd + creditCost, netPnl = grossPnl - totalCost;
    validTrades.push({
      no: 0, dir, tradeMode: dir === '多' ? (useMarginLong ? '融資多' : '現股多') : (useShortMargin ? '融券空' : '一般空'),
      entryDate: ed, entryPrice: ep, entryLabel: String(rt.entry_label || (dir === '多' ? '多單進場' : '空單進場')),
      exitDate: xd, exitPrice: xp, exitLabel: String(rt.exit_label || (dir === '多' ? '多單出場' : '空單回補')),
      entryLocalIdx: eIdx, exitLocalIdx: xIdx, holdBars: Math.max(1, xIdx - eIdx), calDays, qty, ownCap,
      costNtd: feeTaxNtd, creditNtd: creditCost, minMaintPct,
      retPct: ownCap > 0 ? (netPnl / ownCap) * 100.0 : 0, pnlNtd: netPnl, cumEq: 1.0,
      extra: (rt.extra && typeof rt.extra === 'object') ? rt.extra : {}
    });
  }
  validTrades.sort((a, b) => (a.exitLocalIdx - b.exitLocalIdx) || (a.entryLocalIdx - b.entryLocalIdx));
  let eqAcc = 1.0; validTrades.forEach((t, idx) => { t.no = idx + 1; eqAcc *= Math.max(0, 1.0 + t.retPct / 100.0); t.cumEq = eqAcc; });

  let openPos = null;
  const rawOpen = (rawPy.open_position && typeof rawPy.open_position === 'object') ? rawPy.open_position : inferredOpen;
  if (rawOpen) {
    const ed = String(rawOpen.entry_date || '').slice(0, 10), ep = Number(rawOpen.entry_price);
    if (dateToLocalIdx.has(ed) && Number.isFinite(ep) && ep > 0) {
      const dir = (['空','short','sell','S',-1,'-1'].includes(rawOpen.dir)) ? '空' : '多', lastB = subBars[subBars.length - 1];
      const qty = Number(rawOpen.qty) > 0 ? Number(rawOpen.qty) : params.OrderQty, eAmt = ep * qty * 1000, lAmt = lastB.close * qty * 1000;
      const cd = calDaysBetween(ed, lastB.date), ef = calcLegFee(eAmt, feeRate, params.MinFee20), xf = calcLegFee(lAmt, feeRate, params.MinFee20);
      let ownC = eAmt, credEst = 0, unPnl = 0;
      if (dir === '多') {
        ownC = eAmt * ownLongRatio; credEst = (useMarginLong && marginRatio > 0) ? (eAmt * marginRatio * marginRate * (cd / 365.0)) : 0;
        unPnl = (lAmt - eAmt) - (ef + xf + lAmt * baseTaxRate + credEst);
      } else {
        ownC = eAmt * shortMarginRatio;
        if (useShortMargin) { const bf = eAmt * shortFeeRate, coll = Math.max(0, eAmt - ef - eAmt * baseTaxRate - bf); credEst = bf - (ownC + coll) * shortIntRate * (cd / 365.0); }
        unPnl = (eAmt - lAmt) - (ef + xf + eAmt * baseTaxRate + credEst);
      }
      openPos = { dir, entryDate: ed, entryPrice: ep, entryLabel: String(rawOpen.entry_label || (dir === '多' ? '多單持有中' : '空單持有中')), entryLocalIdx: dateToLocalIdx.get(ed), lastDate: lastB.date, lastPrice: lastB.close, qty, ownCap: ownC, unRet: ownC > 0 ? (unPnl / ownC) * 100.0 : 0, unPnl, extra: (rawOpen.extra && typeof rawOpen.extra === 'object') ? rawOpen.extra : {} };
    }
  }

  let realizedEq = 1.0, trPtr = 0, peakEq = 1.0, peakBh = 1.0, longDays = 0, shortDays = 0;
  const firstC = subBars[0].close, barsOut = [], ddSeries = [], bhDdSeries = [], fullCloses = ACTIVE_STOCK_BARS.map(x => x.close);
  const calcMA = (fi, p) => { if (fi + 1 < p) return null; let s = 0; for (let k = fi - p + 1; k <= fi; k++) s += fullCloses[k]; return s / p; };

  for (let i = 0; i < subBars.length; i++) {
    const b = subBars[i], fi = fullDateToIdx.get(b.date);
    while (trPtr < validTrades.length && validTrades[trPtr].exitLocalIdx <= i) { realizedEq *= Math.max(0, 1.0 + validTrades[trPtr].retPct / 100.0); trPtr++; }
    let act = null;
    if (trPtr < validTrades.length && validTrades[trPtr].entryLocalIdx <= i && validTrades[trPtr].exitLocalIdx > i) act = validTrades[trPtr];
    else if (openPos && openPos.entryLocalIdx <= i) act = openPos;
    let mtmEq = realizedEq;
    if (act) {
      if (act.dir === '多') {
        const rr = b.close / act.entryPrice - 1.0;
        if (useMarginLong && ownLongRatio > 0) {
          const intDrag = (marginRatio / ownLongRatio) * marginRate * (calDaysBetween(act.entryDate, b.date) / 365.0);
          mtmEq = realizedEq * Math.max(0, 1.0 + rr / ownLongRatio - intDrag);
        } else mtmEq = realizedEq * (b.close / act.entryPrice);
        longDays++;
      } else {
        const sr = (act.entryPrice - b.close) / act.entryPrice;
        mtmEq = realizedEq * Math.max(0, 1.0 + (useShortMargin ? sr / shortMarginRatio : sr));
        shortDays++;
      }
    }
    const bhEq = b.close / firstC; peakEq = Math.max(peakEq, mtmEq); peakBh = Math.max(peakBh, bhEq);
    ddSeries.push(peakEq > 0 ? (mtmEq / peakEq - 1.0) * 100.0 : 0); bhDdSeries.push((bhEq / peakBh - 1.0) * 100.0);
    const prevC = i > 0 ? subBars[i - 1].close : (fi > 0 ? ACTIVE_STOCK_BARS[fi - 1].close : b.open);
    barsOut.push({ date: b.date, o: b.open, h: b.high, l: b.low, c: b.close, v: b.volume, prevC, fullIdx: fi, eq: mtmEq, bhEq, ma5: calcMA(fi, 5), ma20: calcMA(fi, 20), ma60: calcMA(fi, 60) });
  }

  const alignedOverlays = {};
  for (const [nm, ov] of Object.entries(rawPy.overlays || {})) {
    const vals = ov.values, mapped = new Array(subBars.length).fill(null);
    if (Array.isArray(vals)) { for (let i = 0; i < subBars.length; i++) { const fi = barsOut[i].fullIdx; if (fi >= 0 && fi < vals.length && vals[fi] !== null && Number.isFinite(Number(vals[fi]))) mapped[i] = Number(vals[fi]); } }
    else if (vals && typeof vals === 'object') { for (let i = 0; i < subBars.length; i++) { const v = vals[subBars[i].date]; if (v !== null && v !== undefined && Number.isFinite(Number(v))) mapped[i] = Number(v); } }
    alignedOverlays[nm] = { values: mapped, color: ov.color || null, dash: Boolean(ov.dash) };
  }

  const n = validTrades.length, rets = validTrades.map(t => t.retPct), wins = rets.filter(r => r > 0), losses = rets.filter(r => r <= 0);
  const sumWin = wins.reduce((a, b) => a + b, 0), sumLoss = Math.abs(losses.reduce((a, b) => a + b, 0));
  const endEq = barsOut[barsOut.length - 1].eq, endBh = barsOut[barsOut.length - 1].bhEq, yrs = Math.max(1 / 252, subBars.length / 252.0);
  const totalRet = (endEq - 1.0) * 100.0, cagr = (Math.pow(Math.max(1e-6, endEq), 1.0 / yrs) - 1.0) * 100.0, mdd = Math.min(0, ...ddSeries);
  const bhRet = (endBh - 1.0) * 100.0, bhCagr = (Math.pow(Math.max(1e-6, endBh), 1.0 / yrs) - 1.0) * 100.0, bhMdd = Math.min(0, ...bhDdSeries);
  const dRets = []; for (let i = 1; i < barsOut.length; i++) dRets.push(barsOut[i - 1].eq > 0 ? (barsOut[i].eq / barsOut[i - 1].eq - 1.0) : 0);
  const meanDr = dRets.length ? dRets.reduce((a, b) => a + b, 0) / dRets.length : 0;
  const stdDr = dRets.length > 1 ? Math.sqrt(dRets.reduce((a, b) => a + Math.pow(b - meanDr, 2), 0) / (dRets.length - 1)) : 0;
  const downDev = dRets.length ? Math.sqrt(dRets.reduce((a, b) => a + Math.pow(Math.min(0, b), 2), 0) / dRets.length) : 0;
  const posDr = dRets.filter(r => r > 0).reduce((a, b) => a + b, 0), negDr = Math.abs(dRets.filter(r => r < 0).reduce((a, b) => a + b, 0));
  let maxCW = 0, maxCL = 0, cw = 0, cl = 0; for (const r of rets) { if (r > 0) { cw++; cl = 0; maxCW = Math.max(maxCW, cw); } else { cl++; cw = 0; maxCL = Math.max(maxCL, cl); } }
  const maintVals = validTrades.map(t => t.minMaintPct).filter(v => v !== null && Number.isFinite(v));

  return {
    runId: runHistory.length + 1, timestamp: new Date().toLocaleTimeString('zh-TW', { hour12: false }),
    params, bars: barsOut, ddSeries, bhDdSeries, trades: validTrades, openPos, overlays: alignedOverlays,
    metrics: {
      totalTrades: n, longCount: validTrades.filter(t => t.dir === '多').length, shortCount: validTrades.filter(t => t.dir === '空').length,
      avgRet: n ? rets.reduce((a, b) => a + b, 0) / n : 0, totalRet, cagr, mdd,
      winRate: n ? (wins.length / n) * 100.0 : 0, wins: wins.length, losses: losses.length,
      avgWin: wins.length ? sumWin / wins.length : 0, avgLoss: losses.length ? losses.reduce((a, b) => a + b, 0) / losses.length : 0,
      payoff: (wins.length && losses.length && sumLoss > 0) ? (sumWin / wins.length) / (sumLoss / losses.length) : (wins.length ? Infinity : 0),
      profitFactor: sumLoss > 0 ? sumWin / sumLoss : (sumWin > 0 ? Infinity : 0),
      sharpe: stdDr > 0 ? (meanDr / stdDr) * Math.sqrt(252) : 0,
      sortino: downDev > 0 ? (meanDr / downDev) * Math.sqrt(252) : (meanDr > 0 ? Infinity : 0),
      calmar: mdd < 0 ? cagr / Math.abs(mdd) : (cagr > 0 ? Infinity : 0),
      omega: negDr > 0 ? posDr / negDr : (posDr > 0 ? Infinity : 0),
      avgHold: n ? validTrades.reduce((a, t) => a + t.holdBars, 0) / n : 0,
      totalCostNtd: validTrades.reduce((a, t) => a + t.costNtd, 0),
      totalCreditNtd: validTrades.reduce((a, t) => a + t.creditNtd, 0),
      minMaintPct: maintVals.length ? Math.min(...maintVals) : null,
      marginCallCnt: maintVals.filter(v => v < 130).length,
      totalPnlNtd: validTrades.reduce((a, t) => a + t.pnlNtd, 0),
      maxCW, maxCL, longExp: (longDays / subBars.length) * 100.0, shortExp: (shortDays / subBars.length) * 100.0, bhRet, bhCagr, bhMdd
    }
  };
}

async function runBacktestAndRender() {
  if (!ACTIVE_STOCK_BARS.length) return alert('請先於 STEP 01 上傳股票行情檔案。');
  if (!pyReady) return alert('Python 環境尚在下載中，請稍候幾秒再點擊執行。');
  const btn = document.getElementById('btnRun'), badge = document.getElementById('runStateBadge'), con = document.getElementById('pyConsole');
  btn.disabled = true; badge.textContent = '回測運算中…'; badge.className = 'badge warn';
  try {
    const code = document.getElementById('pyCodeEditor').value;
    if (code !== lastParsedCode) await parseStrategyParams(false, true);
    const params = getAllRunParams();
    const { result, stdout } = await callPyWorker('run', { code, data: ACTIVE_STOCK_BARS, index: TSE_DATA, params });
    const report = buildBacktestReport(result, params);

    if (currentRes && !isBaselinePinned) prevRes = currentRes;
    currentRes = report; runHistory.push(report);

    try { await computeIndicatorsForReport(report); } catch (iErr) {
      const ic = document.getElementById('indConsole'); ic.className = 'py-console err'; ic.textContent = `❌ 技術指標錯誤：\n${iErr.message}`;
      document.getElementById('indConsoleDetails').open = true; currentIndicators = [];
    }

    con.className = 'py-console';
    con.textContent = (stdout ? `[Python print 輸出]\n${stdout}\n\n` : '') + `✅ 回測完成：共 ${report.trades.length} 筆已平倉交易${report.openPos ? '（另有 1 筆期末未平倉）' : ''}。`;
    btn.classList.remove('dirty-pulse'); btn.textContent = '▶ 執行回測';
    const indBtn = document.getElementById('btnRunIndOnly'); indBtn.classList.remove('dirty-pulse'); indBtn.textContent = '▶ 僅更新技術指標副圖'; indBtn.disabled = false;
    badge.textContent = `已完成第 #${report.runId} 次回測 (${report.trades.length}筆)`; badge.className = 'badge ok';
    ['btnDlXlsx','btnDlCsv','btnPinBaseline'].forEach(id => document.getElementById(id).disabled = false);
    document.getElementById('emptyNotice').classList.add('hidden'); document.getElementById('resultsArea').classList.remove('hidden');

    syncOverlayCheckboxes(report); renderCustomMaUI(); renderComparisonSection(); renderKPIs(report);
    resetKlineView(); updateTopQuoteBar(report.bars.length - 1); renderTable(); renderEqCharts();
  } catch (err) {
    con.className = 'py-console err'; con.textContent = `❌ 策略執行失敗：\n${err.message}`;
    badge.textContent = '執行失敗（請檢視終端）'; badge.className = 'badge warn';
  } finally { btn.disabled = false; }
}

function togglePinBaseline() {
  if (!currentRes) return;
  const btn = document.getElementById('btnPinBaseline');
  if (!isBaselinePinned) { prevRes = currentRes; isBaselinePinned = true; btn.classList.add('pinned'); btn.textContent = `📌 已釘選 #${prevRes.runId} 為基準`; }
  else { isBaselinePinned = false; btn.classList.remove('pinned'); btn.textContent = '📌 釘選目前為基準'; }
  renderComparisonSection(); renderKPIs(currentRes); renderEqCharts();
}
function clearPrevScheme() {
  prevRes = null; isBaselinePinned = false;
  const btn = document.getElementById('btnPinBaseline'); btn.classList.remove('pinned'); btn.textContent = '📌 釘選目前為基準';
  renderComparisonSection(); if (currentRes) { renderKPIs(currentRes); renderEqCharts(); }
}
function toggleCompareTable() {
  const wrap = document.getElementById('compareTableWrap'), btn = document.getElementById('btnToggleCmpTbl');
  btn.textContent = wrap.classList.toggle('hidden') ? '展開並排比較表' : '收合並排比較表';
}

// =========================================================================
// 7. STEP 06：20 項 KPI 卡片與並排比較表
// =========================================================================
function buildMetricPicker() {
  document.getElementById('metricPicker').innerHTML = METRIC_DEFS.map(m => `<label class="metric-chk ${selectedMetrics.has(m.id)?'checked':''}"><input type="checkbox" ${selectedMetrics.has(m.id)?'checked':''} onchange="toggleMetric('${m.id}', this)" />${m.label}</label>`).join('');
}
function toggleMetric(id, el) {
  el.checked ? selectedMetrics.add(id) : selectedMetrics.delete(id); el.parentElement.classList.toggle('checked', el.checked);
  if (currentRes) { renderKPIs(currentRes); renderCompareTable(); }
}
function selectMetricPreset(preset) {
  selectedMetrics.clear();
  METRIC_DEFS.forEach(m => { if (preset === 'all' || (preset === 'core' && m.group === 'core') || (preset === 'quant' && (m.group === 'core' || m.group === 'quant'))) selectedMetrics.add(m.id); });
  buildMetricPicker(); if (currentRes) { renderKPIs(currentRes); renderCompareTable(); }
}
function getMetricCardData(res) {
  const m = res.metrics, p = res.params, hasCr = Boolean(p.UseMarginLong || p.UseShortMargin);
  const crSub = (hasCr && m.minMaintPct !== null) ? `最低維持率 ${m.minMaintPct.toFixed(1)}%（追繳<130%：${m.marginCallCnt}次）` : (hasCr ? '無信用交易紀錄' : '未啟用信用交易');
  return {
    totalTrades:    { cls: 'accent', raw: m.totalTrades, fmt: 'int', unit: '筆', label: '交易次數', val: `${m.totalTrades} 筆`, sub: `🔥 多 ${m.longCount} 筆｜❄️ 空 ${m.shortCount} 筆` },
    avgRet:         { cls: m.avgRet >= 0 ? 'up' : 'down', raw: m.avgRet, fmt: 'pct', label: '平均獲利 (單筆淨報酬)', val: fmtPct(m.avgRet), sub: hasCr ? '自備款報酬率（含息費）' : '已扣法定手續費與證交稅' },
    totalRet:       { cls: m.totalRet >= 0 ? 'up' : 'down', raw: m.totalRet, fmt: 'pct', label: '逐日複利總報酬率', val: fmtPct(m.totalRet), sub: `期末複利淨值 ${(1 + m.totalRet / 100).toFixed(2)}x` },
    cagr:           { cls: m.cagr >= 0 ? 'up' : 'down', raw: m.cagr, fmt: 'pct', label: '複利年報酬率 (CAGR)', val: fmtPct(m.cagr), sub: `B&H 年化：${fmtPct(m.bhCagr)}` },
    mdd:            { cls: 'down', raw: m.mdd, fmt: 'pct', label: '真實逐日最大回撤 (MDD)', val: fmtPct(m.mdd, false), sub: `B&H MDD：${fmtPct(m.bhMdd, false)}` },
    winRate:        { cls: '', raw: m.winRate, fmt: 'pct', label: '勝率 (勝 / 敗)', val: `${m.winRate.toFixed(2)}%`, sub: `${m.wins} 勝 / ${m.losses} 敗` },
    avgWinLoss:     { cls: '', raw: m.avgWin, fmt: 'pct', label: '均勝 / 均敗', val: fmtPct(m.avgWin), sub: `均虧：${fmtPct(m.avgLoss)}` },
    payoff:         { cls: '', raw: m.payoff, fmt: 'num', label: '賺賠比 (Payoff)', val: isFinite(m.payoff) ? m.payoff.toFixed(2) : '∞', sub: '均勝 ÷ |均敗|' },
    profitFactor:   { cls: '', raw: m.profitFactor, fmt: 'num', label: '獲利因子 (PF)', val: isFinite(m.profitFactor) ? m.profitFactor.toFixed(2) : '∞', sub: '總獲利 ÷ |總虧損|' },
    sharpe:         { cls: '', raw: m.sharpe, fmt: 'num', label: 'Sharpe Ratio', val: m.sharpe.toFixed(2), sub: '年化風險調整報酬' },
    sortino:        { cls: '', raw: m.sortino, fmt: 'num', label: 'Sortino Ratio', val: isFinite(m.sortino) ? m.sortino.toFixed(2) : '∞', sub: '僅懲罰下行波動' },
    calmar:         { cls: '', raw: m.calmar, fmt: 'num', label: 'Calmar Ratio', val: isFinite(m.calmar) ? m.calmar.toFixed(2) : '∞', sub: 'CAGR ÷ |MDD|' },
    omega:          { cls: '', raw: m.omega, fmt: 'num', label: 'Omega Ratio', val: isFinite(m.omega) ? m.omega.toFixed(2) : '∞', sub: '正日報酬 ÷ |負日報酬|' },
    avgHold:        { cls: '', raw: m.avgHold, fmt: 'num', unit: '日', label: '平均持有交易日', val: `${m.avgHold.toFixed(1)} 日`, sub: '單筆平均持倉交易日' },
    totalCostNtd:   { cls: '', raw: m.totalCostNtd, fmt: 'ntd', label: '累計交易稅費 (元)', val: `${Math.round(m.totalCostNtd).toLocaleString('zh-TW')} 元`, sub: `${p.AssetType === 'zero' ? '0成本模式' : '手續費+證交稅'}` },
    totalCreditNtd: { cls: '', raw: m.totalCreditNtd, fmt: 'ntd', label: '累計信用息費 (元)', val: `${Math.round(m.totalCreditNtd).toLocaleString('zh-TW')} 元`, sub: crSub },
    totalPnlNtd:    { cls: m.totalPnlNtd >= 0 ? 'up' : 'down', raw: m.totalPnlNtd, fmt: 'ntd', label: `累計淨損益 (${p.OrderQty}張)`, val: `${fmtNtd(m.totalPnlNtd)} 元`, sub: '已扣除全部稅費與信用息費' },
    consec:         { cls: '', raw: null, fmt: 'none', label: '最大連勝 / 連敗', val: `${m.maxCW} 連勝`, sub: `最大連續虧損：${m.maxCL} 筆` },
    exposure:       { cls: '', raw: m.longExp + m.shortExp, fmt: 'pct', label: '多空曝險時間佔比', val: `${(m.longExp + m.shortExp).toFixed(1)}%`, sub: `多 ${m.longExp.toFixed(1)}%｜空 ${m.shortExp.toFixed(1)}%` },
    bhCompare:      { cls: '', raw: null, fmt: 'none', label: 'Buy & Hold 同期報酬', val: fmtPct(m.bhRet), sub: `CAGR ${fmtPct(m.bhCagr)}｜MDD ${fmtPct(m.bhMdd, false)}` }
  };
}
function evalDelta(def, curI, prevI) {
  if (!prevI || curI.raw === null || prevI.raw === null || !isFinite(curI.raw) || !isFinite(prevI.raw)) return { text: '—', cls: 'delta-flat', judge: '—' };
  const d = curI.raw - prevI.raw; if (Math.abs(d) < 1e-6) return { text: '持平 0', cls: 'delta-flat', judge: '持平' };
  const ar = d > 0 ? '▲' : '▼';
  const text = curI.fmt === 'pct' ? `${ar} ${d>0?'+':''}${d.toFixed(2)}%` : (curI.fmt === 'ntd' ? `${ar} ${fmtNtd(d)} 元` : (curI.fmt === 'int' ? `${ar} ${d>0?'+':''}${Math.round(d)} ${curI.unit||''}` : `${ar} ${d>0?'+':''}${d.toFixed(2)}${curI.unit?' '+curI.unit:''}`));
  let cls = 'delta-flat', judge = '參考';
  if (def.higherBetter === true) { cls = d > 0 ? 'delta-good' : 'delta-bad'; judge = d > 0 ? '較優 ▲' : '較弱 ▼'; }
  else if (def.higherBetter === false) { cls = d < 0 ? 'delta-good' : 'delta-bad'; judge = d < 0 ? '較優 ▲' : '較弱 ▼'; }
  return { text, cls, judge };
}
function renderComparisonSection() {
  const badge = document.getElementById('baselineBadge'), clr = document.getElementById('btnClearPrev'), box = document.getElementById('compareBox');
  if (!prevRes || !currentRes || prevRes.runId === currentRes.runId) {
    badge.textContent = (isBaselinePinned && prevRes) ? `📌 已釘選 #${prevRes.runId} 為基準` : '比較基準：尚無前一方案';
    badge.className = isBaselinePinned ? 'badge warn' : 'badge'; clr.disabled = !prevRes; box.classList.add('hidden'); return;
  }
  const tag = isBaselinePinned ? `釘選基準 #${prevRes.runId}` : `前一方案 #${prevRes.runId}`;
  badge.textContent = `${tag} (${prevRes.params.StrategyName})`; badge.className = 'badge warn'; clr.disabled = false; box.classList.remove('hidden');
  document.getElementById('compareTitle').textContent = `📊 目前方案 #${currentRes.runId} (${currentRes.params.StrategyName}) vs ${tag} (${prevRes.params.StrategyName})`;
  document.getElementById('thPrevCol').textContent = `${tag} (${prevRes.timestamp})`; document.getElementById('thCurCol').textContent = `目前方案 #${currentRes.runId} (${currentRes.timestamp})`;
  const diffs = [];
  for (const k of new Set([...Object.keys(prevRes.params), ...Object.keys(currentRes.params)])) {
    if (String(prevRes.params[k]) !== String(currentRes.params[k])) diffs.push({ k, a: prevRes.params[k] ?? '—', b: currentRes.params[k] ?? '—' });
  }
  document.getElementById('paramDiffPills').innerHTML = diffs.length ? diffs.map(d => `<span class="diff-pill">${escHtml(d.k)}: ${escHtml(d.a)} → ${escHtml(d.b)}</span>`).join('') : '<span class="hint">兩方案參數一致。</span>';
  renderCompareTable();
}
function renderCompareTable() {
  if (!prevRes || !currentRes || prevRes.runId === currentRes.runId) return;
  const showAll = document.getElementById('chkCompareAll19').checked, pD = getMetricCardData(prevRes), cD = getMetricCardData(currentRes);
  document.getElementById('compareTableBody').innerHTML = METRIC_DEFS.filter(d => showAll || selectedMetrics.has(d.id)).map(def => {
    const ev = evalDelta(def, cD[def.id], pD[def.id]);
    return `<tr><td class="l" style="font-weight:600;">${def.label}</td><td>${pD[def.id].val}</td><td style="font-weight:700;">${cD[def.id].val}</td><td><span class="kpi-delta ${ev.cls}" style="margin:0;">${ev.text}</span></td><td class="c"><span class="kpi-delta ${ev.cls}" style="margin:0;">${ev.judge}</span></td></tr>`;
  }).join('');
}
function renderKPIs(res) {
  const cD = getMetricCardData(res), pD = (prevRes && prevRes.runId !== res.runId) ? getMetricCardData(prevRes) : null;
  document.getElementById('kpiGrid').innerHTML = METRIC_DEFS.filter(d => selectedMetrics.has(d.id)).map(d => {
    const c = cD[d.id], ev = pD ? evalDelta(d, c, pD[d.id]) : null;
    return `<div class="kpi ${c.cls}"><div class="kpi-label">${c.label}</div><div class="kpi-val">${c.val}</div><div class="kpi-sub">${c.sub}</div>${(ev && ev.text !== '—') ? `<span class="kpi-delta ${ev.cls}">${ev.text}</span>` : ''}</div>`;
  }).join('') || '<div class="hint">請至少勾選一項統計指標。</div>';
}

// =========================================================================
// 8. STEP 07：自訂均線 + XQ 風格互動 K 線 + 同步多副圖技術指標
// =========================================================================
const LINE_PALETTE = ['#f59e0b','#3b82f6','#a855f7','#10b981','#ec4899','#14b8a6'];
function computeCustomMaValues(type, period, res) {
  const full = ACTIVE_STOCK_BARS; if (!full.length || !res || !res.bars.length) return [];
  const p = Math.max(2, Math.min(500, Math.round(Number(period) || 20))), fullVals = new Array(full.length).fill(null);
  if (type === 'SMA') {
    const ck = `SMA${p}`; let sum = 0;
    for (let i = 0; i < full.length; i++) { sum += full[i].close; if (i >= p) sum -= full[i - p].close; if (i + 1 >= p) fullVals[i] = sum / p; else if (full[i][ck] !== undefined && Number.isFinite(Number(full[i][ck]))) fullVals[i] = Number(full[i][ck]); }
  } else {
    const k = 2 / (p + 1); let ema = full[0].close; fullVals[0] = ema;
    for (let i = 1; i < full.length; i++) { ema = full[i].close * k + ema * (1 - k); fullVals[i] = ema; }
  }
  return res.bars.map(b => (b.fullIdx >= 0 && b.fullIdx < fullVals.length) ? fullVals[b.fullIdx] : null);
}
function addCustomMA() {
  const type = document.getElementById('maTypeSel').value, period = Math.max(2, Math.min(500, Math.round(Number(document.getElementById('maPeriodInp').value) || 20)));
  const color = document.getElementById('maColorInp').value || CUSTOM_MA_PALETTE[customMaColorIdx % CUSTOM_MA_PALETTE.length], dash = document.getElementById('maDashChk').checked;
  const id = `${type}${period}`, ex = customMAs.find(x => x.id === id);
  if (ex) { ex.color = color; ex.dash = dash; ex.visible = true; }
  else { customMAs.push({ id, type, period, color, dash, visible: true }); customMaColorIdx = (customMaColorIdx + 1) % CUSTOM_MA_PALETTE.length; document.getElementById('maColorInp').value = CUSTOM_MA_PALETTE[customMaColorIdx]; }
  saveCustomMAs(); renderCustomMaUI(); if (currentRes) drawKline();
}
function quickToggleMA(period) {
  const type = document.getElementById('maTypeSel').value || 'SMA', id = `${type}${period}`, idx = customMAs.findIndex(x => x.id === id);
  if (idx >= 0) customMAs.splice(idx, 1);
  else { const c = CUSTOM_MA_PALETTE[customMaColorIdx % CUSTOM_MA_PALETTE.length]; customMaColorIdx = (customMaColorIdx + 1) % CUSTOM_MA_PALETTE.length; document.getElementById('maColorInp').value = CUSTOM_MA_PALETTE[customMaColorIdx]; customMAs.push({ id, type, period, color: c, dash: period >= 120, visible: true }); }
  saveCustomMAs(); renderCustomMaUI(); if (currentRes) drawKline();
}
function toggleCustomMaVisible(id, ck) { const m = customMAs.find(x => x.id === id); if (m) { m.visible = ck; saveCustomMAs(); if (currentRes) drawKline(); } }
function removeCustomMA(id) { customMAs = customMAs.filter(x => x.id !== id); saveCustomMAs(); renderCustomMaUI(); if (currentRes) drawKline(); }
function clearCustomMAs() { customMAs = []; saveCustomMAs(); renderCustomMaUI(); if (currentRes) drawKline(); }
function renderCustomMaUI() {
  const type = document.getElementById('maTypeSel').value || 'SMA';
  document.querySelectorAll('[data-qma]').forEach(btn => btn.classList.toggle('on', customMAs.some(x => x.type === type && x.period === Number(btn.dataset.qma))));
  document.getElementById('customMaChips').innerHTML = customMAs.map(m => `<span class="ma-chip"><input type="checkbox" ${m.visible?'checked':''} onchange="toggleCustomMaVisible('${m.id}', this.checked)" /><span style="display:inline-block;width:10px;height:3px;background:${m.color};border-radius:2px;"></span><span>${m.type}${m.period}${m.dash?'(虛)':''}</span><button class="ma-chip-del" onclick="removeCustomMA('${m.id}')">×</button></span>`).join('');
}
function getStrategyOverlays(res) {
  const ks = Object.keys(res.overlays || {});
  if (ks.length) return ks.map((nm, i) => ({ name: nm, values: res.overlays[nm].values, color: res.overlays[nm].color || LINE_PALETTE[i % LINE_PALETTE.length], dash: Boolean(res.overlays[nm].dash) }));
  return [{ name: '5MA', values: res.bars.map(b => b.ma5), color: '#f59e0b', dash: false }, { name: '20MA', values: res.bars.map(b => b.ma20), color: '#3b82f6', dash: false }, { name: '60MA', values: res.bars.map(b => b.ma60), color: '#a855f7', dash: true }];
}
function getAllVisibleOverlays(res) {
  return [...getStrategyOverlays(res).filter(sp => kState.overlayVisible[sp.name] !== false), ...customMAs.filter(m => m.visible).map(m => ({ name: `${m.type}${m.period}`, values: computeCustomMaValues(m.type, m.period, res), color: m.color, dash: Boolean(m.dash) }))];
}
function syncOverlayCheckboxes(res) {
  const wrap = document.getElementById('overlayToggleWrap'), nextVis = {}; wrap.innerHTML = '';
  getStrategyOverlays(res).forEach(sp => {
    nextVis[sp.name] = kState.overlayVisible[sp.name] !== undefined ? kState.overlayVisible[sp.name] : true;
    const lbl = document.createElement('label'); lbl.style.cssText = 'font-size:0.76rem;display:inline-flex;align-items:center;gap:4px;cursor:pointer;user-select:none;';
    const chk = document.createElement('input'); chk.type = 'checkbox'; chk.checked = nextVis[sp.name]; chk.onchange = () => { kState.overlayVisible[sp.name] = chk.checked; drawKline(); };
    const sw = document.createElement('span'); sw.style.cssText = `display:inline-block;width:9px;height:3px;background:${sp.color};border-radius:2px;`;
    lbl.append(chk, sw, document.createTextNode(sp.name)); wrap.appendChild(lbl);
  });
  kState.overlayVisible = nextVis;
}
function toggleChartTheme() { document.getElementById('klineShell').classList.toggle('dark-chart'); drawKline(); }
function resetKlineView() { if (!currentRes || !currentRes.bars.length) return; kState.viewCount = Math.min(130, currentRes.bars.length); kState.viewStart = Math.max(0, currentRes.bars.length - kState.viewCount); kState.pinnedTradeNo = -1; syncSlider(); drawKline(); }
function fitAllKline() { if (!currentRes) return; kState.viewStart = 0; kState.viewCount = currentRes.bars.length; syncSlider(); drawKline(); }
function panChart(d) { if (!currentRes) return; kState.viewStart = Math.max(0, Math.min(Math.max(0, currentRes.bars.length - kState.viewCount), kState.viewStart + d)); syncSlider(); drawKline(); }
function zoomChart(f, r = 0.5) { if (!currentRes) return; const total = currentRes.bars.length, oldC = kState.viewCount, newC = Math.max(25, Math.min(total, Math.round(oldC * f))); kState.viewStart = Math.max(0, Math.min(total - newC, Math.round(kState.viewStart + oldC * r - newC * r))); kState.viewCount = newC; syncSlider(); drawKline(); }
function syncSlider() { if (!currentRes || !currentRes.bars.length) return; const sl = document.getElementById('klineScroll'); sl.max = Math.max(0, currentRes.bars.length - kState.viewCount); sl.value = kState.viewStart; const sB = currentRes.bars[kState.viewStart], eB = currentRes.bars[Math.min(currentRes.bars.length - 1, kState.viewStart + kState.viewCount - 1)]; document.getElementById('klineRangeText').textContent = `${sB.date} ~ ${eB.date}（顯示 ${kState.viewCount} / ${currentRes.bars.length} 根）`; }
function onSliderScroll(v) { kState.viewStart = parseInt(v, 10) || 0; syncSlider(); drawKline(); }
function jumpToTrade(no) {
  if (!currentRes) return; const t = currentRes.trades.find(x => x.no === no); if (!t) return;
  const total = currentRes.bars.length; kState.viewCount = Math.min(total, Math.max(70, (t.exitLocalIdx - t.entryLocalIdx) + 50));
  kState.viewStart = Math.max(0, Math.min(total - kState.viewCount, Math.round((t.entryLocalIdx + t.exitLocalIdx) / 2 - kState.viewCount / 2)));
  kState.pinnedTradeNo = kState.hoverTradeNo = no; syncSlider(); drawKline();
  document.getElementById('klineShell').scrollIntoView({ behavior: 'smooth', block: 'center' });
}
function updateTopQuoteBar(bi) {
  if (!currentRes || !currentRes.bars.length) return;
  const b = currentRes.bars[(bi >= 0 && bi < currentRes.bars.length) ? bi : currentRes.bars.length - 1];
  const chg = b.c - b.prevC, pct = b.prevC > 0 ? (chg / b.prevC) * 100 : 0, cls = chg > 0 ? 'xq-up' : (chg < 0 ? 'xq-down' : 'xq-flat');
  document.getElementById('xqSymName').textContent = currentRes.params.Symbol;
  const pEl = document.getElementById('xqClose'); pEl.textContent = b.c.toFixed(2); pEl.className = `xq-price ${cls}`;
  const cEl = document.getElementById('xqChg'); cEl.textContent = `${chg>0?'▲':(chg<0?'▼':'')}${Math.abs(chg).toFixed(2)} (${pct>=0?'+':''}${pct.toFixed(2)}%)`; cEl.className = cls;
  document.getElementById('xqOhlcv').innerHTML = `<span>日期：<b>${b.date}</b></span><span>開：<b class="${b.o>=b.prevC?'xq-up':'xq-down'}">${b.o.toFixed(2)}</b></span><span>高：<b class="${b.h>=b.prevC?'xq-up':'xq-down'}">${b.h.toFixed(2)}</b></span><span>低：<b class="${b.l>=b.prevC?'xq-up':'xq-down'}">${b.l.toFixed(2)}</b></span><span>量：<b>${Math.round(b.v).toLocaleString('zh-TW')}</b></span>`;
}
function roundRect(ctx, x, y, w, h, r) {
  ctx.beginPath(); ctx.moveTo(x+r,y); ctx.lineTo(x+w-r,y); ctx.quadraticCurveTo(x+w,y,x+w,y+r); ctx.lineTo(x+w,y+h-r); ctx.quadraticCurveTo(x+w,y+h,x+w-r,y+h); ctx.lineTo(x+r,y+h); ctx.quadraticCurveTo(x,y+h,x,y+h-r); ctx.lineTo(x,y+r); ctx.quadraticCurveTo(x,y,x+r,y); ctx.closePath();
}

function drawKline() {
  const canvas = document.getElementById('klineCanvas'), wrap = document.getElementById('klineWrap');
  if (!currentRes || !currentRes.bars.length) return;
  const activeInd = (document.getElementById('chkEnableInd').checked && currentIndicators.length) ? currentIndicators : [];
  const baseH = 520, paneH = 128, paneGap = 14, totalH = baseH + activeInd.length * (paneH + paneGap);
  if (wrap.style.height !== `${totalH}px`) wrap.style.height = `${totalH}px`;

  const isDark = document.getElementById('klineShell').classList.contains('dark-chart'), dpr = window.devicePixelRatio || 1, W = wrap.clientWidth, H = totalH;
  canvas.width = Math.round(W * dpr); canvas.height = Math.round(H * dpr);
  const ctx = canvas.getContext('2d'); ctx.scale(dpr, dpr);

  const bgCol = isDark ? '#0b1220' : '#ffffff', gridCol = isDark ? 'rgba(148,163,184,0.12)' : '#e5e7eb', axisCol = isDark ? '#94a3b8' : '#475569', sepCol = isDark ? '#253659' : '#cbd5e1';
  const upCol = '#ef4444', downCol = isDark ? '#22c55e' : '#111827';
  ctx.fillStyle = bgCol; ctx.fillRect(0, 0, W, H);

  const padL = 12, padR = 64, padT = 34, padB = 26, plotW = W - padL - padR, volH = 82, priceH = (baseH - padT - padB) - volH - 12, volTop = padT + priceH + 12;
  const bottomY = activeInd.length ? (volTop + volH + activeInd.length * (paneH + paneGap)) : (volTop + volH);

  const start = kState.viewStart, count = Math.min(kState.viewCount, currentRes.bars.length - start), slice = currentRes.bars.slice(start, start + count);
  if (!slice.length) return;
  const ovSpecs = getAllVisibleOverlays(currentRes);

  let minP = Infinity, maxP = -Infinity, maxV = 1;
  for (let j = 0; j < count; j++) {
    const b = slice[j]; if (b.l < minP) minP = b.l; if (b.h > maxP) maxP = b.h; if (b.v > maxV) maxV = b.v;
    for (const sp of ovSpecs) { const v = sp.values[start + j]; if (v !== null && v !== undefined && Number.isFinite(v)) { if (v < minP) minP = v; if (v > maxP) maxP = v; } }
  }
  const span = Math.max(maxP - minP, 0.05); minP -= span * 0.14; maxP += span * 0.14;
  const stepX = plotW / count, xOf = (i) => padL + (i - start + 0.5) * stepX, yOf = (p) => padT + ((maxP - p) / (maxP - minP)) * priceH;
  kState.layout = { padL, padR, padT, padB, plotW, priceH, volTop, volH, bottomY, start, count, stepX, minP, maxP };

  ctx.font = '11px ui-monospace, Menlo, Consolas, sans-serif'; ctx.textAlign = 'left'; ctx.textBaseline = 'middle';
  for (let t = 0; t <= 6; t++) { const pv = minP + (maxP - minP) * (t / 6), y = yOf(pv); ctx.strokeStyle = gridCol; ctx.lineWidth = 1; ctx.beginPath(); ctx.moveTo(padL, y); ctx.lineTo(padL + plotW, y); ctx.stroke(); ctx.fillStyle = axisCol; ctx.fillText(pv.toFixed(2), padL + plotW + 6, y); }
  ctx.strokeStyle = sepCol; ctx.beginPath(); ctx.moveTo(padL, volTop - 4); ctx.lineTo(padL + plotW, volTop - 4); ctx.stroke();

  const xStep = Math.max(1, Math.ceil(count / 9)); ctx.textAlign = 'center'; ctx.textBaseline = 'top';
  for (let j = 0; j < count; j += xStep) { const x = padL + (j + 0.5) * stepX; ctx.strokeStyle = gridCol; ctx.beginPath(); ctx.moveTo(x, padT); ctx.lineTo(x, bottomY); ctx.stroke(); ctx.fillStyle = axisCol; ctx.fillText(slice[j].date, x, bottomY + 6); }

  const bodyW = Math.max(1.6, Math.min(14, stepX * 0.66));
  for (let j = 0; j < count; j++) {
    const b = slice[j], cx = padL + (j + 0.5) * stepX, isUp = b.c >= b.o, vh = (b.v / maxV) * (volH - 4);
    ctx.fillStyle = isUp ? 'rgba(239,68,68,0.45)' : (isDark ? 'rgba(34,197,94,0.45)' : 'rgba(22,163,74,0.45)');
    ctx.fillRect(cx - bodyW / 2, volTop + volH - vh, bodyW, vh);
    const yH = yOf(b.h), yL = yOf(b.l), yO = yOf(b.o), yC = yOf(b.c);
    ctx.strokeStyle = isUp ? upCol : downCol; ctx.lineWidth = Math.max(1, Math.min(1.6, bodyW * 0.22));
    ctx.beginPath(); ctx.moveTo(cx, yH); ctx.lineTo(cx, yL); ctx.stroke();
    const topY = Math.min(yO, yC), rH = Math.max(1.2, Math.abs(yC - yO));
    if (isUp) { ctx.fillStyle = isDark ? '#ef4444' : '#f87171'; ctx.fillRect(cx - bodyW/2, topY, bodyW, rH); ctx.strokeStyle = '#dc2626'; ctx.lineWidth = 1; ctx.strokeRect(cx - bodyW/2, topY, bodyW, rH); }
    else { ctx.fillStyle = downCol; ctx.fillRect(cx - bodyW/2, topY, bodyW, rH); }
  }

  for (const sp of ovSpecs) {
    ctx.save(); ctx.strokeStyle = sp.color; ctx.lineWidth = 1.5; if (sp.dash) ctx.setLineDash([4, 3]);
    ctx.beginPath(); let st = false;
    for (let j = 0; j < count; j++) { const val = sp.values[start + j]; if (val === null || val === undefined || !Number.isFinite(val)) { st = false; continue; } const x = padL + (j + 0.5) * stepX, y = yOf(val); if (!st) { ctx.moveTo(x, y); st = true; } else ctx.lineTo(x, y); }
    ctx.stroke(); ctx.restore();
  }
  const refIdx = (kState.hoverBar >= start && kState.hoverBar < start + count) ? kState.hoverBar : (start + count - 1);
  if (ovSpecs.length) {
    ctx.save(); ctx.font = 'bold 11px ui-monospace, Menlo, Consolas, sans-serif'; ctx.textAlign = 'left'; ctx.textBaseline = 'middle';
    let lx = padL + 6;
    for (const sp of ovSpecs) { const v = sp.values[refIdx], txt = `${sp.name}: ${v !== null && v !== undefined && Number.isFinite(v) ? v.toFixed(2) : '—'}`; const tw = ctx.measureText(txt).width; if (lx + tw > padL + plotW - 10) break; ctx.fillStyle = sp.color; ctx.fillText(txt, lx, 16); lx += tw + 14; }
    ctx.restore();
  }

  const activeNo = kState.hoverTradeNo > 0 ? kState.hoverTradeNo : kState.pinnedTradeNo;
  if (activeNo > 0) {
    const t = currentRes.trades.find(x => x.no === activeNo);
    if (t) { ctx.save(); ctx.beginPath(); ctx.rect(padL, padT, plotW, priceH); ctx.clip(); ctx.strokeStyle = t.dir === '多' ? '#dc2626' : '#0284c7'; ctx.lineWidth = 2.3; ctx.setLineDash([5, 4]); ctx.beginPath(); ctx.moveTo(xOf(t.entryLocalIdx), yOf(t.entryPrice)); ctx.lineTo(xOf(t.exitLocalIdx), yOf(t.exitPrice)); ctx.stroke(); ctx.restore(); }
  }
  const topMap = new Map(), botMap = new Map(), pushM = (mp, bi, obj) => { if (bi < start || bi >= start + count) return; (mp.get(bi) || mp.set(bi, []).get(bi)).push(obj); };
  for (const t of currentRes.trades) {
    const no = `#${String(t.no).padStart(2,'0')}`;
    if (t.dir === '多') { pushM(botMap, t.entryLocalIdx, { trade: t, kind: 'le', icon: '🔥', label: no }); pushM(topMap, t.exitLocalIdx, { trade: t, kind: 'lx', icon: '🔥', label: no }); }
    else { pushM(topMap, t.entryLocalIdx, { trade: t, kind: 'se', icon: '❄️', label: no }); pushM(botMap, t.exitLocalIdx, { trade: t, kind: 'sx', icon: '❄️', label: no }); }
  }
  if (currentRes.openPos) {
    const op = currentRes.openPos, ft = { no: 0, dir: op.dir, tradeMode: op.dir === '多' ? '未平倉多' : '未平倉空', entryDate: op.entryDate, entryPrice: op.entryPrice, entryLabel: op.entryLabel, exitDate: op.lastDate + ' (未平倉)', exitPrice: op.lastPrice, exitLabel: '期末持倉中', holdBars: currentRes.bars.length - 1 - op.entryLocalIdx, retPct: op.unRet, pnlNtd: op.unPnl, costNtd: 0, creditNtd: 0, ownCap: op.ownCap, minMaintPct: null, qty: op.qty, extra: op.extra || {} };
    if (op.dir === '多') pushM(botMap, op.entryLocalIdx, { trade: ft, kind: 'le', icon: '🔥', label: '持倉' });
    else pushM(topMap, op.entryLocalIdx, { trade: ft, kind: 'se', icon: '❄️', label: '持倉' });
  }
  kState.markerBoxes = [];
  const pW = count > 260 ? 36 : 46, pH = count > 260 ? 22 : 26;
  const drawPill = (cx, yAnc, isTop, sIdx, item) => {
    const hi = activeNo > 0 && item.trade.no === activeNo;
    const y = isTop ? Math.max(padT + 2, yAnc - 10 - (sIdx + 1) * (pH + 4)) : Math.min(padT + priceH - pH - 2, yAnc + 10 + sIdx * (pH + 4)), x = cx - pW / 2;
    let fill, stroke, txt, ptr;
    if (item.kind === 'le')      { fill = hi ? '#b91c1c' : '#dc2626'; stroke = '#fff'; txt = '#fff'; ptr = fill; }
    else if (item.kind === 'lx') { fill = hi ? '#dc2626' : (isDark ? '#2a0f14' : '#fff'); stroke = '#dc2626'; txt = hi ? '#fff' : (isDark ? '#fca5a5' : '#dc2626'); ptr = '#dc2626'; }
    else if (item.kind === 'se') { fill = hi ? '#0369a1' : '#0284c7'; stroke = '#fff'; txt = '#fff'; ptr = fill; }
    else                         { fill = hi ? '#0284c7' : (isDark ? '#0c2238' : '#fff'); stroke = '#0284c7'; txt = hi ? '#fff' : (isDark ? '#7dd3fc' : '#0284c7'); ptr = '#0284c7'; }
    ctx.save(); if (hi) { ctx.shadowColor = 'rgba(0,0,0,0.4)'; ctx.shadowBlur = 8; }
    roundRect(ctx, x, y, pW, pH, 5); ctx.fillStyle = fill; ctx.fill(); ctx.lineWidth = hi ? 2.2 : 1.6; ctx.strokeStyle = stroke; ctx.stroke();
    ctx.beginPath(); if (isTop) { ctx.moveTo(cx-4,y+pH); ctx.lineTo(cx+4,y+pH); ctx.lineTo(cx,y+pH+5); } else { ctx.moveTo(cx-4,y); ctx.lineTo(cx+4,y); ctx.lineTo(cx,y-5); }
    ctx.closePath(); ctx.fillStyle = ptr; ctx.fill(); ctx.restore();
    ctx.fillStyle = txt; ctx.textAlign = 'center'; ctx.textBaseline = 'middle'; ctx.font = count > 260 ? 'bold 10px sans-serif' : 'bold 11px sans-serif';
    ctx.fillText(`${item.icon}${item.label}`, cx, y + pH / 2 + 0.5);
    kState.markerBoxes.push({ x, y, w: pW, h: pH, trade: item.trade });
  };
  for (const [bi, list] of topMap.entries()) list.forEach((it, si) => drawPill(xOf(bi), yOf(currentRes.bars[bi].h), true, si, it));
  for (const [bi, list] of botMap.entries()) list.forEach((it, si) => drawPill(xOf(bi), yOf(currentRes.bars[bi].l), false, si, it));

  // 下方相關技術指標副圖
  activeInd.forEach((pn, pIdx) => {
    const pTop = volTop + volH + paneGap + pIdx * (paneH + paneGap);
    ctx.strokeStyle = sepCol; ctx.lineWidth = 1; ctx.beginPath(); ctx.moveTo(padL, pTop - 4); ctx.lineTo(padL + plotW, pTop - 4); ctx.stroke();
    let pMin = Infinity, pMax = -Infinity;
    for (const s of pn.series) {
      for (let j = 0; j < count; j++) { const v = s.values[start + j]; if (v !== null && v !== undefined && Number.isFinite(v)) { if (v < pMin) pMin = v; if (v > pMax) pMax = v; } }
      if (s.type === 'hist') { pMin = Math.min(pMin, 0); pMax = Math.max(pMax, 0); }
    }
    for (const hl of pn.hlines) { if (Number.isFinite(hl.value)) { if (hl.value < pMin) pMin = hl.value; if (hl.value > pMax) pMax = hl.value; } }
    if (!Number.isFinite(pMin) || !Number.isFinite(pMax)) { pMin = -1; pMax = 1; }
    const pSpan = Math.max(pMax - pMin, 1e-4); pMin -= pSpan * 0.12; pMax += pSpan * 0.12;
    const innerTop = pTop + 20, innerH = paneH - 26, yInd = (v) => innerTop + ((pMax - v) / (pMax - pMin)) * innerH;

    ctx.font = '10px ui-monospace, Menlo, Consolas, sans-serif'; ctx.textAlign = 'left'; ctx.textBaseline = 'middle';
    for (let t = 0; t <= 2; t++) { const val = pMin + (pMax - pMin) * (t / 2), yy = yInd(val); ctx.strokeStyle = gridCol; ctx.beginPath(); ctx.moveTo(padL, yy); ctx.lineTo(padL + plotW, yy); ctx.stroke(); ctx.fillStyle = axisCol; ctx.fillText(Math.abs(val) >= 100 ? val.toFixed(1) : val.toFixed(2), padL + plotW + 6, yy); }
    for (const hl of pn.hlines) {
      const yy = yInd(hl.value); ctx.save(); ctx.strokeStyle = hl.color || '#64748b'; ctx.lineWidth = 1; if (hl.dash) ctx.setLineDash([4, 3]);
      ctx.beginPath(); ctx.moveTo(padL, yy); ctx.lineTo(padL + plotW, yy); ctx.stroke();
      if (hl.label) { ctx.fillStyle = hl.color || '#94a3b8'; ctx.font = 'bold 10px sans-serif'; ctx.textAlign = 'right'; ctx.fillText(hl.label, padL + plotW - 4, yy - 6); }
      ctx.restore();
    }
    const yZero = yInd(Math.max(pMin, Math.min(pMax, 0)));
    pn.series.forEach((s, sIdx) => {
      if (s.type === 'hist') {
        for (let j = 0; j < count; j++) { const v = s.values[start + j]; if (v === null || v === undefined || !Number.isFinite(v)) continue; const cx = padL + (j + 0.5) * stepX, yv = yInd(v); ctx.fillStyle = v >= 0 ? (s.up_color || '#ef4444') : (s.down_color || '#22c55e'); ctx.globalAlpha = 0.65; ctx.fillRect(cx - bodyW / 2, Math.min(yv, yZero), bodyW, Math.max(1, Math.abs(yv - yZero))); }
        ctx.globalAlpha = 1;
      } else {
        ctx.save(); ctx.strokeStyle = s.color || LINE_PALETTE[sIdx % LINE_PALETTE.length]; ctx.lineWidth = s.width || 1.6; if (s.dash) ctx.setLineDash([4, 3]);
        ctx.beginPath(); let st = false;
        for (let j = 0; j < count; j++) { const v = s.values[start + j]; if (v === null || v === undefined || !Number.isFinite(v)) { st = false; continue; } const cx = padL + (j + 0.5) * stepX, yv = yInd(v); if (!st) { ctx.moveTo(cx, yv); st = true; } else ctx.lineTo(cx, yv); }
        ctx.stroke(); ctx.restore();
      }
    });
    ctx.save(); ctx.font = 'bold 11px ui-monospace, Menlo, Consolas, sans-serif'; ctx.textAlign = 'left'; ctx.textBaseline = 'middle';
    let lx = padL + 6, ly = pTop + 8;
    if (pn.title) { ctx.fillStyle = isDark ? '#5eead4' : '#0f766e'; ctx.fillText(`[${pn.title}]`, lx, ly); lx += ctx.measureText(`[${pn.title}]`).width + 10; }
    pn.series.forEach((s, sIdx) => { const v = s.values[refIdx], txt = `${s.name}: ${v !== null && v !== undefined && Number.isFinite(v) ? v.toFixed(2) : '—'}`, tw = ctx.measureText(txt).width; if (lx + tw > padL + plotW - 10) return; ctx.fillStyle = s.type === 'hist' ? (v >= 0 ? (s.up_color || '#ef4444') : (s.down_color || '#22c55e')) : (s.color || LINE_PALETTE[sIdx % LINE_PALETTE.length]); ctx.fillText(txt, lx, ly); lx += tw + 12; });
    ctx.restore();
  });

  if (kState.hoverBar >= start && kState.hoverBar < start + count) {
    const hb = currentRes.bars[kState.hoverBar], hx = xOf(kState.hoverBar), hy = yOf(hb.c);
    ctx.save(); ctx.strokeStyle = isDark ? 'rgba(148,163,184,0.5)' : 'rgba(71,85,105,0.5)'; ctx.lineWidth = 1; ctx.setLineDash([3, 3]);
    ctx.beginPath(); ctx.moveTo(hx, padT); ctx.lineTo(hx, bottomY); ctx.moveTo(padL, hy); ctx.lineTo(padL + plotW, hy); ctx.stroke(); ctx.restore();
    ctx.fillStyle = isDark ? '#3b82f6' : '#1e293b'; ctx.fillRect(padL + plotW + 1, hy - 9, padR - 4, 18);
    ctx.fillStyle = '#fff'; ctx.font = 'bold 11px ui-monospace, Menlo, Consolas, sans-serif'; ctx.textAlign = 'left'; ctx.textBaseline = 'middle'; ctx.fillText(hb.c.toFixed(2), padL + plotW + 5, hy);
    const dw = 76, dx = Math.max(padL, Math.min(padL + plotW - dw, hx - dw / 2));
    ctx.fillStyle = isDark ? '#3b82f6' : '#1e293b'; ctx.fillRect(dx, bottomY + 2, dw, 18); ctx.fillStyle = '#fff'; ctx.textAlign = 'center'; ctx.fillText(hb.date, dx + dw / 2, bottomY + 11);
  }
}

function showTradeTooltip(t, mx, my) {
  const tt = document.getElementById('tradeTooltip'), wrap = document.getElementById('klineWrap'), isL = t.dir === '多';
  const dCls = isL ? 'tt-long' : 'tt-short', rCls = t.retPct > 0 ? 'tt-pos' : (t.retPct < 0 ? 'tt-neg' : '');
  const ex = Object.entries(t.extra || {}), exHtml = ex.length ? `<div class="tt-sub" style="margin-top:4px;border-top:1px dotted #cbd5e1;padding-top:4px;">${ex.map(([k,v])=>`${escHtml(k)}：<b>${escHtml(v)}</b>`).join(' ｜ ')}</div>` : '';
  const mTxt = (t.minMaintPct !== null && t.minMaintPct !== undefined) ? `｜最低維持率 ${t.minMaintPct.toFixed(1)}%` : '';
  tt.innerHTML = `<div class="tt-title"><span class="${dCls}">${isL?'🔥':'❄️'} ${t.no>0?'交易 #'+String(t.no).padStart(2,'0'):'期末未平倉'}｜${escHtml(t.tradeMode||t.dir+'單')}</span><span class="tt-sub">${t.qty||currentRes.params.OrderQty} 張</span></div><div>${escHtml(t.entryDate)} <span class="${dCls}">${isL?'買進':'放空'}</span> <b>${t.entryPrice.toFixed(2)}</b></div><div class="tt-sub">進場訊息：${escHtml(t.entryLabel)}</div><div style="margin-top:4px;">${escHtml(t.exitDate)} <span class="${dCls}">${isL?'賣出':'回補'}</span> <b>${t.exitPrice.toFixed(2)}</b></div><div class="tt-sub">出場訊息：${escHtml(t.exitLabel)}</div><div class="tt-ret">淨報酬：<span class="${rCls}">${fmtPct(t.retPct)}</span> <span class="tt-sub">（${fmtNtd(t.pnlNtd)} 元｜稅費 ${Math.round(t.costNtd||0).toLocaleString('zh-TW')}｜信用息費 ${Math.round(t.creditNtd||0).toLocaleString('zh-TW')}｜持有 ${t.holdBars} 日${mTxt}）</span></div>${exHtml}`;
  tt.style.display = 'block';
  const tw = tt.offsetWidth || 300, th = tt.offsetHeight || 170;
  tt.style.left = `${Math.max(8, (mx + 16 + tw > wrap.clientWidth - 8) ? mx - tw - 16 : mx + 16)}px`;
  tt.style.top  = `${Math.max(8, Math.min(wrap.clientHeight - th - 8, my - 12))}px`;
}
const hideTradeTooltip = () => { document.getElementById('tradeTooltip').style.display = 'none'; };

function bindKlineEvents() {
  const cv = document.getElementById('klineCanvas');
  cv.addEventListener('mousemove', (e) => {
    if (!currentRes || !kState.layout) return;
    const rc = cv.getBoundingClientRect(), mx = e.clientX - rc.left, my = e.clientY - rc.top;
    if (kState.isDragging) { kState.viewStart = Math.max(0, Math.min(Math.max(0, currentRes.bars.length - kState.viewCount), kState.dragStartView + Math.round(-(mx - kState.dragStartX) / kState.layout.stepX))); syncSlider(); hideTradeTooltip(); drawKline(); return; }
    let hit = null; for (let i = kState.markerBoxes.length - 1; i >= 0; i--) { const m = kState.markerBoxes[i]; if (mx >= m.x - 2 && mx <= m.x + m.w + 2 && my >= m.y - 2 && my <= m.y + m.h + 2) { hit = m; break; } }
    const { padL, plotW, start, count, stepX } = kState.layout;
    const bi = (mx >= padL && mx <= padL + plotW) ? Math.max(start, Math.min(start + count - 1, start + Math.floor((mx - padL) / stepX))) : -1;
    const pB = kState.hoverBar, pT = kState.hoverTradeNo; kState.hoverBar = bi; kState.hoverTradeNo = hit ? hit.trade.no : -1;
    cv.style.cursor = hit ? 'pointer' : 'crosshair'; hit ? showTradeTooltip(hit.trade, mx, my) : hideTradeTooltip();
    if (bi >= 0) updateTopQuoteBar(bi); if (pB !== bi || pT !== kState.hoverTradeNo) drawKline();
  });
  cv.addEventListener('mousedown', (e) => { if (!currentRes) return; kState.isDragging = true; kState.dragStartX = e.clientX - cv.getBoundingClientRect().left; kState.dragStartView = kState.viewStart; cv.style.cursor = 'grabbing'; });
  window.addEventListener('mouseup', () => { if (kState.isDragging) { kState.isDragging = false; cv.style.cursor = 'crosshair'; } });
  cv.addEventListener('mouseleave', () => { if (!kState.isDragging) { kState.hoverBar = -1; kState.hoverTradeNo = -1; hideTradeTooltip(); drawKline(); } });
  cv.addEventListener('wheel', (e) => { if (!currentRes || !kState.layout) return; e.preventDefault(); zoomChart(e.deltaY > 0 ? 1.2 : 0.82, Math.max(0, Math.min(1, (e.clientX - cv.getBoundingClientRect().left - kState.layout.padL) / kState.layout.plotW))); }, { passive: false });
  window.addEventListener('resize', () => { if (currentRes) drawKline(); });
}

// =========================================================================
// 9. STEP 08（交易明細表與匯出）＆ STEP 09（淨值與回撤曲線）
// =========================================================================
function setTableFilter(f, btn) { currentFilter = f; document.querySelectorAll('#filterPills .btn').forEach(b => b.classList.remove('active')); btn.classList.add('active'); renderTable(); }
function sortTable(k) { if (currentSort.key === k) currentSort.asc = !currentSort.asc; else { currentSort.key = k; currentSort.asc = true; } renderTable(); }
function getExtraCols(list) { const s = new Set(); list.forEach(t => { if (t.extra) Object.keys(t.extra).forEach(k => s.add(k)); }); return Array.from(s); }
function getFilteredTrades() {
  if (!currentRes) return [];
  const q = (document.getElementById('tableSearch').value || '').trim().toLowerCase();
  const list = currentRes.trades.filter(t => !((currentFilter==='long'&&t.dir!=='多')||(currentFilter==='short'&&t.dir!=='空')||(currentFilter==='win'&&t.retPct<=0)||(currentFilter==='loss'&&t.retPct>0)||(q&&!`${t.entryDate} ${t.exitDate} ${t.entryLabel} ${t.exitLabel} ${t.dir} ${t.tradeMode} ${Object.values(t.extra||{}).join(' ')}`.toLowerCase().includes(q))));
  const k = currentSort.key, m = currentSort.asc ? 1 : -1;
  return list.sort((a, b) => { const va = a[k] !== undefined ? a[k] : (a.extra ? a.extra[k] : -999999), vb = b[k] !== undefined ? b[k] : (b.extra ? b.extra[k] : -999999); return typeof va === 'string' ? String(va).localeCompare(String(vb)) * m : ((Number(va)||0) - (Number(vb)||0)) * m; });
}
function renderTable() {
  if (!currentRes) return;
  const ob = document.getElementById('openPosBanner');
  if (currentRes.openPos) { const op = currentRes.openPos; ob.style.display = 'block'; ob.innerHTML = `<strong>${op.dir==='多'?'🔥':'❄️'} 期末未平倉：</strong>${op.dir}單（${escHtml(op.entryLabel)}）｜進場 <b>${op.entryDate} @ ${op.entryPrice.toFixed(2)}</b> → 截至 <b>${op.lastDate} @ ${op.lastPrice.toFixed(2)}</b>，未實現淨報酬 <b>${fmtPct(op.unRet)}</b>（約 ${fmtNtd(op.unPnl)} 元）。`; }
  else ob.style.display = 'none';
  const list = getFilteredTrades(), exCols = getExtraCols(currentRes.trades);
  document.getElementById('tradeCountSpan').textContent = list.length;
  const cols = [['no','#','c'],['tradeMode','交易別','c'],['entryDate','進場日','c'],['entryPrice','進場價',''],['entryLabel','進場訊息','c'],['exitDate','出場日','c'],['exitPrice','出場價',''],['exitLabel','出場訊息','c'],['holdBars','持有日',''],['ownCap','自備本金',''],['costNtd','稅費(元)',''],['creditNtd','信用息費',''],['minMaintPct','最低維持率',''],['retPct','淨報酬%',''],['pnlNtd','淨損益(元)',''],['cumEq','累積淨值','']];
  document.getElementById('tradeTableHead').innerHTML = '<tr>' + cols.map(([k,l,c]) => `<th class="${c}" onclick="sortTable('${k}')">${l}</th>`).join('') + exCols.map(ek => `<th class="c" onclick="sortTable('${escHtml(ek)}')">${escHtml(ek)}</th>`).join('') + '</tr>';
  document.getElementById('tradeTableBody').innerHTML = list.map(t => {
    const tag = t.dir === '多' ? `<span class="tag tag-long">🔥 ${escHtml(t.tradeMode)}</span>` : `<span class="tag tag-short">❄️ ${escHtml(t.tradeMode)}</span>`;
    const rc = t.retPct > 0 ? 'num-pos' : (t.retPct < 0 ? 'num-neg' : ''), mm = (t.minMaintPct !== null && Number.isFinite(t.minMaintPct)) ? (t.minMaintPct.toFixed(1) + '%') : '—';
    return `<tr onclick="jumpToTrade(${t.no})"><td class="c">#${String(t.no).padStart(2,'0')}</td><td class="c">${tag}</td><td class="c">${t.entryDate}</td><td>${t.entryPrice.toFixed(2)}</td><td class="c">${escHtml(t.entryLabel)}</td><td class="c">${t.exitDate}</td><td>${t.exitPrice.toFixed(2)}</td><td class="c">${escHtml(t.exitLabel)}</td><td>${t.holdBars}</td><td>${Math.round(t.ownCap).toLocaleString('zh-TW')}</td><td>${Math.round(t.costNtd).toLocaleString('zh-TW')}</td><td>${Math.round(t.creditNtd).toLocaleString('zh-TW')}</td><td>${mm}</td><td class="${rc}">${fmtPct(t.retPct)}</td><td class="${rc}">${fmtNtd(t.pnlNtd)}</td><td>${t.cumEq.toFixed(3)}</td>${exCols.map(ek=>`<td class="c">${escHtml(t.extra && t.extra[ek]!==undefined ? t.extra[ek] : '—')}</td>`).join('')}</tr>`;
  }).join('') || `<tr><td colspan="${cols.length + exCols.length}" class="c" style="padding:20px;color:var(--muted);">此條件下查無交易紀錄</td></tr>`;
}
function buildTradeExportRows(list) {
  const exCols = getExtraCols(list);
  return list.map(t => {
    const r = { '序號': t.no, '方向': t.dir, '交易別': t.tradeMode, '張數': t.qty, '進場日': t.entryDate, '進場價': Number(t.entryPrice.toFixed(4)), '進場訊息': t.entryLabel, '出場日': t.exitDate, '出場價': Number(t.exitPrice.toFixed(4)), '出場訊息': t.exitLabel, '持有交易日': t.holdBars, '日曆天': t.calDays, '自備本金(元)': Math.round(t.ownCap), '交易稅費(元)': Math.round(t.costNtd), '信用息費(元)': Math.round(t.creditNtd), '最低維持率(%)': t.minMaintPct !== null ? Number(t.minMaintPct.toFixed(1)) : '', '淨報酬率(%)': Number(t.retPct.toFixed(4)), '淨損益(元)': Math.round(t.pnlNtd), '累積淨值': Number(t.cumEq.toFixed(6)) };
    exCols.forEach(ek => r[ek] = (t.extra && t.extra[ek] !== undefined) ? t.extra[ek] : ''); return r;
  });
}
function exportCSV() {
  if (!currentRes) return;
  const csv = XLSX.utils.sheet_to_csv(XLSX.utils.json_to_sheet(buildTradeExportRows(getFilteredTrades()))), a = document.createElement('a'), p = currentRes.params;
  a.href = URL.createObjectURL(new Blob(['\uFEFF' + csv], { type: 'text/csv;charset=utf-8;' }));
  a.download = `${`${p.Symbol}_${p.StrategyName}`.replace(/[\\/:*?"<>|]/g,'_')}_交易明細_${p.StartDate}_${p.EndDate}.csv`; a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 1000);
}
function exportExcel() {
  if (!currentRes) return;
  const wb = XLSX.utils.book_new(), curD = getMetricCardData(currentRes), hasPrev = Boolean(prevRes && prevRes.runId !== currentRes.runId);
  if (hasPrev) {
    const prevD = getMetricCardData(prevRes), cmpRows = [
      { '類別':'方案資訊', '項目':'方案編號與時間', '前一方案/基準':`#${prevRes.runId} (${prevRes.timestamp})`, '目前方案':`#${currentRes.runId} (${currentRes.timestamp})`, '變動差值(新-舊)':'', '優劣判定':'' },
      { '類別':'方案資訊', '項目':'策略名稱', '前一方案/基準':prevRes.params.StrategyName, '目前方案':currentRes.params.StrategyName, '變動差值(新-舊)':'', '優劣判定':'' }
    ];
    METRIC_DEFS.filter(d => selectedMetrics.has(d.id)).forEach(def => { const ev = evalDelta(def, curD[def.id], prevD[def.id]); cmpRows.push({ '類別':'KPI 績效', '項目':def.label, '前一方案/基準':prevD[def.id].val, '目前方案':curD[def.id].val, '變動差值(新-舊)':ev.text, '優劣判定':ev.judge }); });
    new Set([...Object.keys(prevRes.params), ...Object.keys(currentRes.params)]).forEach(pk => { const va = prevRes.params[pk] ?? '—', vb = currentRes.params[pk] ?? '—', chg = String(va) !== String(vb); cmpRows.push({ '類別':'參數設定', '項目':pk, '前一方案/基準':String(va), '目前方案':String(vb), '變動差值(新-舊)':chg?'已變更':'相同', '優劣判定':chg?'★ 變動參數':'' }); });
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(cmpRows), '績效比較整理表');
  }
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(runHistory.map(r => ({ '次序':`#${r.runId}`, '時間':r.timestamp, '策略名稱':r.params.StrategyName, '標的':r.params.Symbol, '區間':`${r.params.StartDate}~${r.params.EndDate}`, '融資多':r.params.UseMarginLong?'開':'關', '融券空':r.params.UseShortMargin?'開':'關', '交易次數':r.metrics.totalTrades, '總報酬(%)':Number(r.metrics.totalRet.toFixed(2)), '年化CAGR(%)':Number(r.metrics.cagr.toFixed(2)), '逐日MDD(%)':Number(r.metrics.mdd.toFixed(2)), 'Sharpe':Number(r.metrics.sharpe.toFixed(2)), '勝率(%)':Number(r.metrics.winRate.toFixed(2)), '累計信用息費(元)':Math.round(r.metrics.totalCreditNtd), '累計淨損益(元)':Math.round(r.metrics.totalPnlNtd) }))), '歷次測試總覽');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(buildTradeExportRows(currentRes.trades)), '目前方案_交易明細');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet([...METRIC_DEFS.filter(d => selectedMetrics.has(d.id)).map(d => ({ '分類':'自選統計指標', '項目':d.label, '數值':curD[d.id].val, '備註':curD[d.id].sub })), ...Object.entries(currentRes.params).map(([k,v]) => ({ '分類':'回測參數', '項目':k, '數值':String(v), '備註':'' }))]), '目前方案_統計與參數');
  if (hasPrev) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(buildTradeExportRows(prevRes.trades)), '前一方案_交易明細');
  const p = currentRes.params; XLSX.writeFile(wb, `${`${p.Symbol}_${p.StrategyName}`.replace(/[\\/:*?"<>|]/g,'_')}_回測報表_${p.StartDate}_${p.EndDate}.xlsx`);
}

function renderEqCharts() {
  if (!currentRes) return;
  const bars = currentRes.bars, maxP = 1800; let idxs;
  if (bars.length <= maxP) idxs = bars.map((_, i) => i);
  else {
    const bSz = Math.ceil(bars.length / Math.max(1, Math.floor(maxP / 8))), keep = new Set([0, bars.length - 1]);
    for (let s = 0; s < bars.length; s += bSz) { const e = Math.min(bars.length, s + bSz); for (const fn of [i=>bars[i].eq, i=>bars[i].bhEq, i=>currentRes.ddSeries[i], i=>currentRes.bhDdSeries[i]]) { let mi = s, ma = s; for (let i = s + 1; i < e; i++) { if (fn(i) < fn(mi)) mi = i; if (fn(i) > fn(ma)) ma = i; } keep.add(mi); keep.add(ma); } }
    idxs = Array.from(keep).sort((a, b) => a - b);
  }
  const labels = idxs.map(i => bars[i].date), logEq = document.getElementById('chkLogEq').checked;
  const hasPrev = Boolean(prevRes && prevRes.runId !== currentRes.runId), pEq = new Map(), pDd = new Map();
  if (hasPrev) prevRes.bars.forEach((pb, i) => { pEq.set(pb.date, pb.eq); pDd.set(pb.date, prevRes.ddSeries[i]); });

  const eqDs = [{ label: `目前方案 #${currentRes.runId} (${fmtPct(currentRes.metrics.totalRet)})`, data: idxs.map(i => bars[i].eq), borderColor: '#f97316', borderWidth: 2.2, pointRadius: 0 }];
  if (hasPrev) eqDs.push({ label: `${isBaselinePinned?'釘選基準':'前一方案'} #${prevRes.runId} (${fmtPct(prevRes.metrics.totalRet)})`, data: idxs.map(i => pEq.get(bars[i].date) ?? null), borderColor: '#38bdf8', borderWidth: 1.7, borderDash: [6,3], pointRadius: 0, spanGaps: true });
  eqDs.push({ label: `Buy & Hold (${fmtPct(currentRes.metrics.bhRet)})`, data: idxs.map(i => bars[i].bhEq), borderColor: '#94a3b8', borderWidth: 1.2, borderDash: [4,4], pointRadius: 0 });
  if (eqChartInst) eqChartInst.destroy();
  eqChartInst = new Chart(document.getElementById('eqChart'), { type: 'line', data: { labels, datasets: eqDs }, options: { responsive: true, maintainAspectRatio: false, interaction: { mode: 'index', intersect: false }, plugins: { legend: { labels: { color: '#cbd5e1', font: { size: 11 } } } }, scales: { x: { ticks: { color: '#94a3b8', maxTicksLimit: 8 }, grid: { color: 'rgba(37,54,89,0.4)' } }, y: { type: logEq ? 'logarithmic' : 'linear', ticks: { color: '#94a3b8' }, grid: { color: 'rgba(37,54,89,0.4)' } } } } });

  const ddDs = [{ label: `目前回撤 (MDD ${fmtPct(currentRes.metrics.mdd, false)})`, data: idxs.map(i => currentRes.ddSeries[i]), borderColor: '#ef4444', backgroundColor: 'rgba(239,68,68,0.16)', fill: true, borderWidth: 1.6, pointRadius: 0 }];
  if (hasPrev) ddDs.push({ label: `基準回撤 (MDD ${fmtPct(prevRes.metrics.mdd, false)})`, data: idxs.map(i => pDd.get(bars[i].date) ?? null), borderColor: '#38bdf8', borderWidth: 1.5, borderDash: [5,3], fill: false, pointRadius: 0, spanGaps: true });
  ddDs.push({ label: `B&H 回撤 (MDD ${fmtPct(currentRes.metrics.bhMdd, false)})`, data: idxs.map(i => currentRes.bhDdSeries[i]), borderColor: '#64748b', backgroundColor: 'rgba(100,116,139,0.1)', fill: true, borderWidth: 1.1, pointRadius: 0 });
  if (ddChartInst) ddChartInst.destroy();
  ddChartInst = new Chart(document.getElementById('ddChart'), { type: 'line', data: { labels, datasets: ddDs }, options: { responsive: true, maintainAspectRatio: false, interaction: { mode: 'index', intersect: false }, plugins: { legend: { labels: { color: '#cbd5e1', font: { size: 11 } } } }, scales: { x: { ticks: { color: '#94a3b8', maxTicksLimit: 8 }, grid: { color: 'rgba(37,54,89,0.4)' } }, y: { max: 2, ticks: { color: '#94a3b8', callback: v => v + '%' }, grid: { color: 'rgba(37,54,89,0.4)' } } } } });
}

// =========================================================================
// 10. 初始化
// =========================================================================
function wireDropzone(zId, iId, fn) {
  const z = document.getElementById(zId), inp = document.getElementById(iId);
  inp.addEventListener('change', e => { if (e.target.files && e.target.files.length) fn(e.target.files); });
  z.addEventListener('dragover', e => { e.preventDefault(); z.classList.add('dragover'); });
  z.addEventListener('dragleave', () => z.classList.remove('dragover'));
  z.addEventListener('drop', e => { e.preventDefault(); z.classList.remove('dragover'); if (e.dataTransfer.files && e.dataTransfer.files.length) fn(e.dataTransfer.files); });
}

window.addEventListener('DOMContentLoaded', () => {
  loadCustomMAs();
  document.getElementById('maTypeSel').addEventListener('change', renderCustomMaUI);
  document.getElementById('pyCodeEditor').value = DEFAULT_PY_CODE;
  document.getElementById('indCodeEditor').value = IND_PRESETS.macd_rsi.code;
  buildMetricPicker(); refreshStrategyLibDropdown(); refreshIndLibDropdown();
  updateCostPreview(); toggleCreditInputs();
  renderCustomMaUI(); parseStrategyParams(false, false); parseIndicatorParams(false, false); bindKlineEvents();
  wireDropzone('dropStock', 'inputStockFiles', files => parseStockFiles(files));
  wireDropzone('dropIndex', 'inputIndexFile', files => parseIndexFile(files[0]));
  document.getElementById('inputPyFile').addEventListener('change', async (e) => {
    const f = e.target.files && e.target.files[0]; if (!f) return;
    document.getElementById('pyCodeEditor').value = await f.text();
    document.getElementById('strategyName').value = f.name.replace(/\.(py|txt)$/i, '');
    await parseStrategyParams(true, false); markParamsDirty(); e.target.value = '';
  });
  initPyWorker(); initDataWorker(); restoreSavedData();
});
</script>
</body>
</html>
"""

components.html(HTML_APP, height=3400, scrolling=True)
