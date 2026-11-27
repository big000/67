<!DOCTYPE html>
<html lang="zh-Hant">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>策略 B 互動回測與 K 線視覺化系統｜GitHub Pages</title>
  <script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
  <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.3/dist/chart.umd.min.js"></script>
  <script src="./strategy-engine.js" defer></script>
  <style>
    :root {
      --bg: #0b1220;
      --surface: #111b2e;
      --surface-2: #17243f;
      --border: #253659;
      --text: #e6edf7;
      --muted: #93a6c8;
      --primary: #3b82f6;
      --primary-soft: rgba(59, 130, 246, 0.16);
      --accent: #f97316;
      --accent-soft: rgba(249, 115, 22, 0.16);
      --up: #ef4444;
      --up-soft: rgba(239, 68, 68, 0.15);
      --down: #22c55e;
      --down-soft: rgba(34, 197, 94, 0.15);
      --radius: 12px;
      --shadow: 0 8px 24px rgba(0, 0, 0, 0.28);
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", "Noto Sans TC", "Microsoft JhengHei", sans-serif;
      background: var(--bg);
      color: var(--text);
      line-height: 1.5;
    }
    .container {
      max-width: 1480px;
      margin: 0 auto;
      padding: 18px 20px 56px;
    }

    /* Header */
    .header {
      display: flex;
      flex-wrap: wrap;
      justify-content: space-between;
      align-items: center;
      gap: 14px;
      padding: 18px 22px;
      background: linear-gradient(135deg, #0f1b33 0%, #17294a 100%);
      border: 1px solid var(--border);
      border-radius: var(--radius);
      margin-bottom: 18px;
      box-shadow: var(--shadow);
    }
    .header h1 {
      margin: 0;
      font-size: 1.32rem;
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 10px;
    }
    .badge {
      display: inline-flex;
      align-items: center;
      gap: 5px;
      font-size: 0.76rem;
      padding: 3px 10px;
      border-radius: 999px;
      background: var(--primary-soft);
      color: #93c5fd;
      border: 1px solid rgba(59, 130, 246, 0.35);
      font-weight: 600;
    }
    .badge.ok {
      background: var(--down-soft);
      color: #86efac;
      border-color: rgba(34, 197, 94, 0.38);
    }
    .badge.warn {
      background: var(--accent-soft);
      color: #fdba74;
      border-color: rgba(249, 115, 22, 0.4);
    }
    .sub-info {
      font-size: 0.83rem;
      color: var(--muted);
      margin-top: 4px;
    }

    /* Buttons */
    .btn {
      cursor: pointer;
      border: 1px solid var(--border);
      background: var(--surface-2);
      color: var(--text);
      padding: 7px 13px;
      border-radius: 8px;
      font-size: 0.84rem;
      font-weight: 600;
      transition: all 0.15s ease;
      display: inline-flex;
      align-items: center;
      gap: 6px;
    }
    .btn:hover { background: #203257; border-color: #3d588f; }
    .btn:disabled { opacity: 0.45; cursor: not-allowed; }
    .btn.primary { background: var(--primary); border-color: var(--primary); color: #fff; }
    .btn.primary:hover { background: #2563eb; }
    .btn.accent { background: var(--accent); border-color: var(--accent); color: #fff; }
    .btn.accent:hover { background: #ea580c; }
    .btn.sm { padding: 4px 9px; font-size: 0.77rem; }
    .btn.active { background: var(--primary); border-color: var(--primary); color: #fff; }

    /* Cards */
    .card {
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: var(--radius);
      padding: 16px 20px;
      margin-bottom: 16px;
      box-shadow: var(--shadow);
    }
    .card-header {
      display: flex;
      flex-wrap: wrap;
      justify-content: space-between;
      align-items: center;
      gap: 10px;
      margin-bottom: 14px;
      padding-bottom: 10px;
      border-bottom: 1px solid var(--border);
    }
    .card-title {
      font-size: 0.98rem;
      font-weight: 700;
      margin: 0;
      display: flex;
      align-items: center;
      gap: 8px;
    }
    .dot {
      width: 9px; height: 9px; border-radius: 50%; background: var(--accent); display: inline-block;
    }
    .hint { font-size: 0.78rem; color: var(--muted); }

    /* Upload Zone */
    .upload-grid {
      display: grid;
      grid-template-columns: 1.25fr 1fr;
      gap: 14px;
    }
    @media (max-width: 900px) { .upload-grid { grid-template-columns: 1fr; } }
    .dropzone {
      border: 2px dashed #355082;
      background: #0d162a;
      border-radius: 10px;
      padding: 16px 18px;
      transition: all 0.16s ease;
      cursor: pointer;
      position: relative;
    }
    .dropzone:hover, .dropzone.dragover {
      border-color: var(--accent);
      background: rgba(249, 115, 22, 0.08);
    }
    .dropzone-title {
      font-weight: 700;
      font-size: 0.92rem;
      margin-bottom: 4px;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
    }
    .dropzone input[type="file"] { display: none; }
    .chip-list {
      display: flex;
      flex-wrap: wrap;
      gap: 6px;
      margin-top: 10px;
    }
    .stock-chip {
      font-size: 0.76rem;
      padding: 3px 9px;
      border-radius: 6px;
      background: #182745;
      border: 1px solid #2e4573;
      color: #cbd5e1;
      display: inline-flex;
      align-items: center;
      gap: 6px;
    }
    .stock-chip.selected {
      background: var(--primary-soft);
      border-color: var(--primary);
      color: #93c5fd;
      font-weight: 700;
    }

    /* Controls & Params */
    .top-selector-bar {
      display: grid;
      grid-template-columns: 1.5fr 1fr 1fr auto;
      gap: 12px;
      align-items: end;
      margin-bottom: 14px;
      padding-bottom: 14px;
      border-bottom: 1px dashed var(--border);
    }
    @media (max-width: 960px) {
      .top-selector-bar { grid-template-columns: 1fr 1fr; }
    }
    .section-label {
      font-size: 0.77rem;
      letter-spacing: 0.6px;
      color: #93c5fd;
      font-weight: 700;
      margin: 10px 0 8px;
    }
    .param-grid {
      display: grid;
      grid-template-columns: repeat(auto-fill, minmax(188px, 1fr));
      gap: 10px;
    }
    .field {
      background: var(--surface-2);
      border: 1px solid var(--border);
      border-radius: 9px;
      padding: 9px 11px;
    }
    .field:focus-within { border-color: var(--primary); }
    .field label {
      display: block;
      font-size: 0.76rem;
      color: var(--muted);
      margin-bottom: 2px;
    }
    .field .var-name {
      font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
      font-size: 0.74rem;
      color: #fb923c;
      font-weight: 700;
      display: block;
      margin-bottom: 4px;
    }
    .field input[type="number"],
    .field input[type="date"],
    .field select {
      width: 100%;
      background: #0b1324;
      border: 1px solid #2d4066;
      color: var(--text);
      border-radius: 6px;
      padding: 6px 8px;
      font-size: 0.88rem;
      font-weight: 600;
      outline: none;
    }
    .field input:focus, .field select:focus {
      border-color: var(--primary);
      box-shadow: 0 0 0 2px rgba(59, 130, 246, 0.22);
    }

    /* Metric Picker Checkboxes */
    .metric-picker {
      display: flex;
      flex-wrap: wrap;
      gap: 8px;
      margin-bottom: 14px;
    }
    .metric-chk {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      padding: 5px 10px;
      border-radius: 7px;
      background: var(--surface-2);
      border: 1px solid var(--border);
      font-size: 0.8rem;
      cursor: pointer;
      user-select: none;
      transition: all 0.14s;
    }
    .metric-chk:hover { border-color: #4565a1; }
    .metric-chk input { accent-color: var(--accent); cursor: pointer; }
    .metric-chk.checked {
      background: rgba(59, 130, 246, 0.14);
      border-color: rgba(59, 130, 246, 0.55);
      color: #dbeafe;
    }

    /* KPI Grid */
    .kpi-grid {
      display: grid;
      grid-template-columns: repeat(auto-fill, minmax(185px, 1fr));
      gap: 10px;
    }
    .kpi {
      background: #0e182c;
      border: 1px solid var(--border);
      border-radius: 10px;
      padding: 12px 14px;
      position: relative;
      overflow: hidden;
    }
    .kpi::before {
      content: "";
      position: absolute;
      top: 0; left: 0; width: 4px; height: 100%;
      background: var(--primary);
    }
    .kpi.up::before { background: var(--up); }
    .kpi.down::before { background: var(--down); }
    .kpi.accent::before { background: var(--accent); }
    .kpi-label { font-size: 0.76rem; color: var(--muted); }
    .kpi-val {
      font-size: 1.32rem;
      font-weight: 800;
      margin: 3px 0 2px;
      font-variant-numeric: tabular-nums;
    }
    .kpi-sub { font-size: 0.74rem; color: var(--muted); font-variant-numeric: tabular-nums; }

    /* XQ-Style K-Line Chart Container */
    .kline-shell {
      border: 1px solid var(--border);
      border-radius: 10px;
      overflow: hidden;
      background: #ffffff;
      color: #111827;
      position: relative;
    }
    .kline-shell.dark-chart {
      background: #0c1322;
      color: #e2e8f0;
    }
    .xq-topbar {
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 10px;
      padding: 8px 14px;
      border-bottom: 1px solid #d1d5db;
      background: #f8fafc;
      font-variant-numeric: tabular-nums;
      font-size: 0.86rem;
    }
    .kline-shell.dark-chart .xq-topbar {
      background: #131e36;
      border-bottom-color: #253659;
    }
    .xq-quote {
      display: flex;
      flex-wrap: wrap;
      align-items: baseline;
      gap: 10px;
    }
    .xq-symbol { font-size: 1.05rem; font-weight: 800; }
    .xq-price { font-size: 1.15rem; font-weight: 800; }
    .xq-up { color: #dc2626; }
    .xq-down { color: #16a34a; }
    .xq-flat { color: #64748b; }
    .kline-shell.dark-chart .xq-up { color: #f87171; }
    .kline-shell.dark-chart .xq-down { color: #4ade80; }
    .xq-ohlcv { font-size: 0.82rem; display: flex; flex-wrap: wrap; gap: 10px; }
    .xq-toolbar { display: flex; flex-wrap: wrap; gap: 6px; align-items: center; }
    .xq-btn {
      cursor: pointer;
      border: 1px solid #cbd5e1;
      background: #fff;
      color: #1e293b;
      padding: 3px 9px;
      border-radius: 6px;
      font-size: 0.78rem;
      font-weight: 700;
    }
    .xq-btn:hover { background: #e2e8f0; }
    .kline-shell.dark-chart .xq-btn {
      background: #1a2947;
      border-color: #334a78;
      color: #e2e8f0;
    }
    .kline-canvas-wrap {
      position: relative;
      width: 100%;
      height: 520px;
      user-select: none;
    }
    #klineCanvas {
      display: block;
      width: 100%;
      height: 100%;
      cursor: crosshair;
    }
    .kline-slider-bar {
      display: flex;
      align-items: center;
      gap: 12px;
      padding: 8px 14px;
      background: #f1f5f9;
      border-top: 1px solid #d1d5db;
      font-size: 0.78rem;
      color: #475569;
    }
    .kline-shell.dark-chart .kline-slider-bar {
      background: #101a2f;
      border-top-color: #253659;
      color: #94a3b8;
    }
    .kline-slider-bar input[type="range"] {
      flex: 1;
      accent-color: #3b82f6;
      cursor: pointer;
    }

    /* Floating XQ Trade Tooltip Card */
    .trade-tooltip {
      display: none;
      position: absolute;
      z-index: 20;
      min-width: 270px;
      max-width: 340px;
      background: rgba(255, 255, 255, 0.97);
      color: #111827;
      border: 1.5px solid #94a3b8;
      border-radius: 8px;
      padding: 11px 14px;
      box-shadow: 0 12px 28px rgba(0, 0, 0, 0.24);
      font-size: 0.82rem;
      line-height: 1.55;
      pointer-events: none;
      font-variant-numeric: tabular-nums;
    }
    .trade-tooltip .tt-title {
      font-weight: 800;
      font-size: 0.9rem;
      padding-bottom: 5px;
      margin-bottom: 6px;
      border-bottom: 1px solid #e2e8f0;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
    }
    .trade-tooltip .tt-buy { color: #dc2626; font-weight: 800; }
    .trade-tooltip .tt-sell { color: #16a34a; font-weight: 800; }
    .trade-tooltip .tt-ret {
      margin-top: 5px;
      padding-top: 5px;
      border-top: 1px dashed #cbd5e1;
      font-weight: 800;
      font-size: 0.86rem;
    }
    .trade-tooltip .tt-sub { color: #475569; font-size: 0.78rem; }

    /* Equity charts */
    .eq-grid {
      display: grid;
      grid-template-columns: 1.4fr 1fr;
      gap: 16px;
    }
    @media (max-width: 1000px) { .eq-grid { grid-template-columns: 1fr; } }
    .chart-box { position: relative; height: 270px; width: 100%; }

    /* Trade Table */
    .table-controls {
      display: flex;
      flex-wrap: wrap;
      justify-content: space-between;
      align-items: center;
      gap: 10px;
      margin-bottom: 10px;
    }
    .filter-pills { display: flex; flex-wrap: wrap; gap: 6px; }
    .search-input {
      background: #0b1324;
      border: 1px solid var(--border);
      color: var(--text);
      border-radius: 7px;
      padding: 6px 10px;
      font-size: 0.83rem;
      min-width: 220px;
      outline: none;
    }
    .table-scroll {
      overflow-x: auto;
      max-height: 520px;
      border: 1px solid var(--border);
      border-radius: 9px;
    }
    table {
      width: 100%;
      border-collapse: collapse;
      font-size: 0.82rem;
      font-variant-numeric: tabular-nums;
      white-space: nowrap;
    }
    thead th {
      position: sticky;
      top: 0;
      z-index: 2;
      background: #162440;
      color: #cbd5e1;
      padding: 9px 10px;
      border-bottom: 1px solid var(--border);
      cursor: pointer;
      user-select: none;
      text-align: right;
    }
    thead th:nth-child(1), thead th:nth-child(2), thead th:nth-child(3),
    thead th:nth-child(4), thead th:nth-child(6), thead th:nth-child(7),
    thead th:nth-child(9) { text-align: center; }
    tbody td {
      padding: 8px 10px;
      border-bottom: 1px solid rgba(37, 54, 89, 0.65);
      text-align: right;
    }
    tbody td:nth-child(1), tbody td:nth-child(2), tbody td:nth-child(3),
    tbody td:nth-child(4), tbody td:nth-child(6), tbody td:nth-child(7),
    tbody td:nth-child(9) { text-align: center; }
    tbody tr { cursor: pointer; }
    tbody tr:nth-child(even) { background: rgba(255, 255, 255, 0.018); }
    tbody tr:hover { background: rgba(59, 130, 246, 0.16); }

    .tag {
      display: inline-block;
      padding: 2px 7px;
      border-radius: 5px;
      font-size: 0.74rem;
      font-weight: 700;
    }
    .tag-long { background: var(--up-soft); color: #fca5a5; border: 1px solid rgba(239, 68, 68, 0.35); }
    .tag-short { background: var(--down-soft); color: #86efac; border: 1px solid rgba(34, 197, 94, 0.35); }
    .num-pos { color: #f87171; font-weight: 700; }
    .num-neg { color: #4ade80; font-weight: 700; }

    /* Empty state */
    .empty-state {
      text-align: center;
      padding: 46px 20px;
      color: var(--muted);
      border: 1px dashed var(--border);
      border-radius: 10px;
      background: rgba(15, 27, 51, 0.45);
    }
    .empty-state h3 { color: var(--text); margin: 0 0 8px; font-size: 1.05rem; }

    /* Open pos banner */
    .open-banner {
      display: none;
      padding: 10px 14px;
      border-radius: 8px;
      background: rgba(245, 158, 11, 0.13);
      border: 1px solid rgba(245, 158, 11, 0.45);
      color: #fde68a;
      font-size: 0.84rem;
      margin-bottom: 10px;
    }

    /* Modal */
    .modal-backdrop {
      display: none;
      position: fixed;
      inset: 0;
      background: rgba(5, 10, 20, 0.76);
      z-index: 99;
      align-items: center;
      justify-content: center;
      padding: 16px;
    }
    .modal-backdrop.open { display: flex; }
    .modal {
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: var(--radius);
      max-width: 760px;
      width: 100%;
      max-height: 88vh;
      overflow-y: auto;
      padding: 18px 22px;
      box-shadow: 0 20px 50px rgba(0, 0, 0, 0.55);
    }
    .modal pre {
      background: #080f1d;
      border: 1px solid var(--border);
      border-radius: 8px;
      padding: 14px;
      overflow-x: auto;
      font-size: 0.8rem;
      color: #cbd5e1;
      max-height: 440px;
    }
    .strategy-source {
      width: 100%; min-height: 230px; resize: vertical; padding: 12px 14px;
      border: 1px solid var(--border); border-radius: 9px; background: #080f1d;
      color: #dbeafe; font: 0.82rem/1.55 ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
      tab-size: 2;
    }
    .strategy-source:focus { outline: 2px solid rgba(59,130,246,.45); border-color: var(--primary); }
    .strategy-status { margin-top: 10px; font-size: .82rem; color: var(--muted); white-space: pre-wrap; }
    .strategy-status.ok { color: #86efac; }
    .strategy-status.error { color: #fca5a5; }
    .strategy-toolbar { display:flex; gap:8px; flex-wrap:wrap; margin-bottom:10px; }
    .progress-note { color:#93c5fd; font-size:.78rem; margin-left:8px; }
    .hidden { display: none !important; }
  </style>
</head>
<body>
<div class="container">
  <!-- Header -->
  <div class="header">
    <div>
      <h1>
        策略 B 互動回測與 K 線視覺化平台
        <span class="badge" id="statusStockBadge">尚未上傳股票資料</span>
        <span class="badge warn" id="statusIndexBadge">大盤指數：未上傳</span>
      </h1>
      <div class="sub-info">
        純前端瀏覽器運算（行情資料留在本機）｜背景解析、多檔／多工作表匯入、IndexedDB 快取、自訂策略回測、仿 XQ K 線圖（🐂多單 / 🐻空單）與交易明細下載。
      </div>
    </div>
    <div style="display:flex; gap:8px; flex-wrap:wrap;">
      <button class="btn" id="btnExportXScript" onclick="openCodeModal()">匯出 Strategy B XScript</button>
      <button class="btn primary" id="btnDlXlsx" onclick="exportExcel()" disabled>下載 Excel (.xlsx)</button>
      <button class="btn accent" id="btnDlCsv" onclick="exportCSV()" disabled>下載 CSV</button>
    </div>
  </div>

  <!-- Step 1: Data Upload -->
  <div class="card">
    <div class="card-header">
      <h2 class="card-title"><span class="dot"></span>步驟 1｜上傳歷史資料檔案（Excel / CSV）</h2>
      <div style="display:flex; gap:8px; align-items:center;">
        <span class="hint" id="uploadMsg">支援 XQ 匯出格式與 TEJ 格式（可一次選取多檔，或單檔多工作表／多證券代碼）</span>
        <button class="btn sm" onclick="clearAllData()">清空已載入資料</button>
      </div>
    </div>
    <div class="upload-grid">
      <div class="dropzone" id="dropStock" onclick="document.getElementById('inputStockFiles').click()">
        <input type="file" id="inputStockFiles" accept=".xlsx,.xls,.csv" multiple />
        <div class="dropzone-title">
          <span>📂 上傳股票 / ETF 歷史日線檔（必填・可多檔）</span>
          <span class="btn sm primary" style="pointer-events:none;">選擇檔案</span>
        </div>
        <div class="hint">
          自動讀取檔案內所有工作表與「證券代碼」欄位（例：<code>正2-2015-11-2026-11.xlsx</code> 或多檔個股合併表）。需含：時間/年月日、開、高、低、收。
        </div>
        <div class="chip-list" id="loadedStockChips"></div>
      </div>

      <div class="dropzone" id="dropIndex" onclick="document.getElementById('inputIndexFile').click()">
        <input type="file" id="inputIndexFile" accept=".xlsx,.xls,.csv" />
        <div class="dropzone-title">
          <span>📈 上傳大盤加權指數檔（選填・反手空濾網用）</span>
          <span class="btn sm" style="pointer-events:none;">選擇檔案</span>
        </div>
        <div class="hint">
          對應腳本 <code>TSE.TW</code>（例：<code>大盤.xlsx</code>），用於計算 20MA 偏空與理論 2 倍報酬。若未上傳將自動以純多模式執行。
        </div>
        <div class="chip-list" id="loadedIndexChip"></div>
      </div>
    </div>
  </div>


  <!-- Strategy code import: parser is intentionally restricted and does not eval arbitrary code. -->
  <div class="card" id="strategyImportCard">
    <div class="card-header">
      <h2 class="card-title"><span class="dot"></span>策略程式碼匯入器</h2>
      <span class="hint">貼上 XScript 或本平台支援的策略規格</span>
    </div>
    <div class="hint" style="margin-bottom:10px;">
      可直接貼上本平台舊版 Strategy B XScript，或「策略 B 強化版：報酬區間反手空」原始 XScript；系統會擷取 input 變數並自動建立參數區，並呼叫對應的安全回測引擎。其他自訂策略使用下方安全規格：input: 參數宣告 + rules: 進出場條件。系統不會執行任意 JavaScript / Python / 未知 XScript 指令。
    </div>
    <textarea id="strategySourceInput" class="strategy-source" spellcheck="false" placeholder="貼上策略程式碼……"></textarea>
    <div class="strategy-toolbar" style="margin-top:10px;">
      <button class="btn primary" id="btnImportStrategy" type="button" onclick="importStrategySource()">解析程式碼並建立參數區</button>
      <button class="btn" type="button" onclick="loadStrategyExample()">載入自訂策略範例</button>
      <button class="btn" type="button" onclick="useBuiltInStrategyB()">切回原本 Strategy B</button>
    </div>
    <div id="strategyImportStatus" class="strategy-status">目前使用內建 Strategy B 回測引擎。</div>
  </div>

  <!-- Step 2: Stock Picker, Backtest Time & Parameters -->
  <div class="card">
    <div class="card-header">
      <h2 class="card-title"><span class="dot"></span>步驟 2｜選擇股票、回測時間與策略參數設定</h2>
      <div style="display:flex; gap:6px; flex-wrap:wrap;">
        <button class="btn sm" onclick="applyPreset('pasted')">預設：貼上原碼 (1.04/5%/20%/CD=1)</button>
        <button class="btn sm" onclick="applyPreset('fixed')">原碼＋修正 theory_2x 對齊當日</button>
        <button class="btn sm" onclick="applyPreset('sensitive')">高頻組 (1.03/3%/12%/CD=0)</button>
        <button class="btn sm primary" id="btnRun" onclick="runBacktestAndRender()" disabled>執行回測</button>
      </div>
    </div>

    <!-- 功能一 & 功能四：股票選擇 + 回測時間 -->
    <div class="top-selector-bar">
      <div class="field">
        <label>選擇要檢視與回測的股票（自動從上傳檔案擷取）</label>
        <span class="var-name">Target_Symbol</span>
        <select id="selStock" onchange="onStockChange()" disabled>
          <option value="">— 請先於步驟 1 上傳股票資料檔 —</option>
        </select>
      </div>
      <div class="field">
        <label>回測開始時間</label>
        <span class="var-name">Start_Date</span>
        <input type="date" id="p_StartDate" onchange="runBacktestAndRender()" disabled />
      </div>
      <div class="field">
        <label>回測結束時間</label>
        <span class="var-name">End_Date</span>
        <input type="date" id="p_EndDate" onchange="runBacktestAndRender()" disabled />
      </div>
      <div style="display:flex; flex-wrap:wrap; gap:6px; padding-bottom:4px;">
        <button class="btn sm" onclick="quickRange('all')">全區間</button>
        <button class="btn sm" onclick="quickRange('2020')">2020起</button>
        <button class="btn sm" onclick="quickRange('5y')">近5年</button>
        <button class="btn sm" onclick="quickRange('3y')">近3年</button>
        <button class="btn sm" onclick="quickRange('1y')">近1年</button>
      </div>
    </div>

    <div id="legacyParamPanel">
    <!-- XScript 原始 input 變數 -->
    <div class="section-label">XScript 原始變數（input:）</div>
    <div class="param-grid">
      <div class="field">
        <label>均線期數</label>
        <span class="var-name">MA_Len</span>
        <input type="number" id="p_MA_Len" value="5" min="1" max="60" step="1" onchange="runBacktestAndRender()">
      </div>
      <div class="field">
        <label>強勢進場：前日均線乘數</label>
        <span class="var-name">Entry_Mult</span>
        <input type="number" id="p_Entry_Mult" value="1.04" min="1.00" max="1.30" step="0.005" onchange="runBacktestAndRender()">
      </div>
      <div class="field">
        <label>強勢出場：前日均線乘數</label>
        <span class="var-name">Exit_Mult</span>
        <input type="number" id="p_Exit_Mult" value="0.98" min="0.80" max="1.05" step="0.005" onchange="runBacktestAndRender()">
      </div>
      <div class="field">
        <label>強勢停損百分比 (%)</label>
        <span class="var-name">StopLoss_Pct</span>
        <input type="number" id="p_StopLoss_Pct" value="5.0" min="0.5" max="30" step="0.5" onchange="runBacktestAndRender()">
      </div>
      <div class="field">
        <label>弱勢停利百分比 (%)</label>
        <span class="var-name">TP_Regime1</span>
        <input type="number" id="p_TP_Regime1" value="20.0" min="2" max="100" step="1" onchange="runBacktestAndRender()">
      </div>
      <div class="field">
        <label>弱勢停損百分比 (%)</label>
        <span class="var-name">SL_Regime1</span>
        <input type="number" id="p_SL_Regime1" value="3.0" min="0.5" max="30" step="0.5" onchange="runBacktestAndRender()">
      </div>
      <div class="field">
        <label>出場後冷卻交易日</label>
        <span class="var-name">Cooldown_Days</span>
        <input type="number" id="p_Cooldown_Days" value="1" min="0" max="30" step="1" onchange="runBacktestAndRender()">
      </div>
      <div class="field">
        <label>每次進場張數</label>
        <span class="var-name">OrderQty</span>
        <input type="number" id="p_OrderQty" value="1" min="1" max="1000" step="1" onchange="runBacktestAndRender()">
      </div>
    </div>

    <!-- 進階口徑微調 -->
    <div class="section-label" style="margin-top:14px;">執行口徑、大盤濾網與交易成本設定</div>
    <div class="param-grid">
      <div class="field">
        <label>撮合執行模式</label>
        <span class="var-name">Exec_Mode</span>
        <select id="p_ExecMode" onchange="runBacktestAndRender()">
          <option value="intraday" selected>日線＋逐筆洗價 (OHLC觸價)</option>
          <option value="close">日線收盤價執行 (Close)</option>
        </select>
      </div>
      <div class="field">
        <label>反手空與 theory_2x 口徑</label>
        <span class="var-name">Short_Mode</span>
        <select id="p_ShortMode" onchange="runBacktestAndRender()">
          <option value="pasted" selected>開啟反手空（嚴格原碼第3節）</option>
          <option value="fixed">開啟反手空（修正對齊當日大盤）</option>
          <option value="long_only">關閉反手空（純多模式）</option>
        </select>
      </div>
      <div class="field">
        <label>大盤空頭均線 / 斜率天數</label>
        <span class="var-name">TSE_MA / Lag</span>
        <div style="display:flex; gap:6px;">
          <input type="number" id="p_TseMA" value="20" min="5" max="60" step="1" onchange="runBacktestAndRender()">
          <input type="number" id="p_TseLag" value="5" min="1" max="20" step="1" onchange="runBacktestAndRender()">
        </div>
      </div>
      <div class="field">
        <label>相對強度最低門檻 (%)</label>
        <span class="var-name">Min_RS_Pct</span>
        <input type="number" id="p_MinRS" value="0.0" min="-20" max="20" step="0.5" onchange="runBacktestAndRender()">
      </div>
      <div class="field">
        <label>空單硬停損 % (0=關閉)</label>
        <span class="var-name">Short_SL_Pct</span>
        <input type="number" id="p_ShortSL" value="0.0" min="0" max="30" step="0.5" onchange="runBacktestAndRender()">
      </div>
      <div class="field">
        <label>單邊交易成本 (%)</label>
        <span class="var-name">Fee_Pct</span>
        <input type="number" id="p_FeePct" value="0.00" min="0" max="1" step="0.05" onchange="runBacktestAndRender()">
      </div>
    </div>
    </div><!-- /legacyParamPanel -->

    <div id="dynamicParamPanel" class="hidden">
      <div class="section-label">由策略程式碼自動產生的參數</div>
      <div class="param-grid" id="dynamicParamGrid"></div>
    </div>
  </div>

  <!-- Placeholder before data upload -->
  <div id="emptyNotice" class="empty-state">
    <h3>尚未載入歷史行情資料</h3>
    <p style="margin:0;">請於上方「步驟 1」拖曳或選取你的股票／ETF Excel 檔（以及選填的大盤指數檔），系統將立即自動解析股票清單、執行策略 B 回測，並繪製含 🐂多單 / 🐻空單 標記的互動 K 線圖。</p>
  </div>

  <!-- Results Wrapper (shown once data is loaded) -->
  <div id="resultsArea" class="hidden">

    <!-- Step 3: Custom Statistics Selector + KPI Cards (功能二) -->
    <div class="card">
      <div class="card-header">
        <h2 class="card-title"><span class="dot"></span>步驟 3｜自選統計數據面板（勾選想顯示與匯出的績效指標）</h2>
        <div style="display:flex; gap:6px; flex-wrap:wrap;">
          <button class="btn sm" onclick="selectMetricPreset('core')">精簡核心</button>
          <button class="btn sm" onclick="selectMetricPreset('quant')">進階量化</button>
          <button class="btn sm" onclick="selectMetricPreset('all')">全部勾選</button>
        </div>
      </div>
      <div class="metric-picker" id="metricPicker"></div>
      <div class="kpi-grid" id="kpiGrid"></div>
    </div>

    <!-- Step 4: XQ-Style Interactive K-Line Chart with Bull/Bear Markers (功能四) -->
    <div class="card">
      <div class="card-header">
        <h2 class="card-title"><span class="dot"></span>步驟 4｜互動 K 線進出場檢視（🐂 多單 / 🐻 空單・游標移至符號顯示交易詳情）</h2>
        <div class="hint">操作提示：滾輪縮放 K 線、左鍵拖曳平移、滑鼠移到 🐂/🐻 符號上查看交易卡片並高亮進出場連線、點擊下方交易列可直接跳轉。</div>
      </div>

      <div class="kline-shell" id="klineShell">
        <!-- XQ Top Quote Bar -->
        <div class="xq-topbar">
          <div class="xq-quote">
            <span class="xq-symbol" id="xqSymName">—</span>
            <span class="xq-price" id="xqClose">—</span>
            <span id="xqChg">—</span>
            <div class="xq-ohlcv" id="xqOhlcv"></div>
          </div>
          <div class="xq-toolbar">
            <label style="font-size:0.78rem; display:inline-flex; align-items:center; gap:4px; cursor:pointer;">
              <input type="checkbox" id="chkKlineMA" checked onchange="drawKline()"> 均線(5/10/240)
            </label>
            <button class="xq-btn" onclick="panChart(-25)" title="往左移動">◀</button>
            <button class="xq-btn" onclick="panChart(25)" title="往右移動">▶</button>
            <button class="xq-btn" onclick="zoomChart(0.75)" title="放大 K 棒">＋</button>
            <button class="xq-btn" onclick="zoomChart(1.35)" title="縮小 K 棒">－</button>
            <button class="xq-btn" onclick="resetKlineView()">預設視角</button>
            <button class="xq-btn" onclick="fitAllKline()">全區間</button>
            <button class="xq-btn" onclick="toggleChartTheme()">深/淺色底</button>
          </div>
        </div>

        <!-- Main Canvas + Floating Trade Card -->
        <div class="kline-canvas-wrap" id="klineWrap">
          <canvas id="klineCanvas"></canvas>
          <div class="trade-tooltip" id="tradeTooltip"></div>
        </div>

        <!-- Bottom Timeline Scrollbar & Legend -->
        <div class="kline-slider-bar">
          <span id="klineRangeText">—</span>
          <input type="range" id="klineScroll" min="0" max="100" value="100" oninput="onSliderScroll(this.value)" />
          <span>🐂 紅底=多單進場 / 綠框=多單出場 ｜ 🐻 紫橘=空單進場 / 藍框=空單回補</span>
        </div>
      </div>
    </div>

    <!-- Equity & Drawdown Summary Charts -->
    <div class="card">
      <div class="card-header">
        <h2 class="card-title"><span class="dot"></span>複利淨值曲線與回撤對照（策略 vs 標的 Buy &amp; Hold）</h2>
        <label class="hint" style="cursor:pointer;"><input type="checkbox" id="chkLogEq" checked onchange="renderEqCharts()"> 淨值對數座標</label>
      </div>
      <div class="eq-grid">
        <div class="chart-box"><canvas id="eqChart"></canvas></div>
        <div class="chart-box"><canvas id="ddChart"></canvas></div>
      </div>
    </div>

    <!-- Step 5: Trade Log Table & Download (功能三) -->
    <div class="card">
      <div class="card-header">
        <h2 class="card-title"><span class="dot"></span>步驟 5｜逐筆交易紀錄（共 <span id="tradeCountSpan">0</span> 筆・點擊任意列立即定位 K 線）</h2>
        <div style="display:flex; gap:8px; flex-wrap:wrap;">
          <button class="btn sm primary" onclick="exportExcel()">下載完整 Excel (.xlsx)</button>
          <button class="btn sm accent" onclick="exportCSV()">下載明細 CSV</button>
        </div>
      </div>

      <div class="open-banner" id="openPosBanner"></div>

      <div class="table-controls">
        <div class="filter-pills" id="filterPills">
          <button class="btn sm active" onclick="setTableFilter('all', this)">全部</button>
          <button class="btn sm" onclick="setTableFilter('long', this)">🐂 僅多單</button>
          <button class="btn sm" onclick="setTableFilter('short', this)">🐻 僅空單</button>
          <button class="btn sm" onclick="setTableFilter('win', this)">僅獲利</button>
          <button class="btn sm" onclick="setTableFilter('loss', this)">僅虧損</button>
        </div>
        <input type="text" class="search-input" id="tableSearch" placeholder="搜尋日期或進出場訊息..." oninput="renderTable()">
      </div>

      <div class="table-scroll">
        <table>
          <thead>
            <tr>
              <th onclick="sortTable('no')">#</th>
              <th onclick="sortTable('dir')">方向</th>
              <th onclick="sortTable('regime')">模式</th>
              <th onclick="sortTable('entryDate')">進場日</th>
              <th onclick="sortTable('entryPrice')">進場價</th>
              <th onclick="sortTable('entryLabel')">進場訊息</th>
              <th onclick="sortTable('exitDate')">出場日</th>
              <th onclick="sortTable('exitPrice')">出場價</th>
              <th onclick="sortTable('exitLabel')">出場訊息</th>
              <th onclick="sortTable('holdBars')">持有日</th>
              <th onclick="sortTable('retPct')">報酬率%</th>
              <th onclick="sortTable('pnlNtd')">預估損益(元)</th>
              <th onclick="sortTable('theory2xPct')">theory_2x%</th>
              <th onclick="sortTable('cumEq')">累積淨值</th>
            </tr>
          </thead>
          <tbody id="tradeTableBody"></tbody>
        </table>
      </div>
    </div>
  </div>
</div>

<!-- Modal: XScript Export -->
<div class="modal-backdrop" id="codeModal" onclick="if(event.target===this) closeCodeModal()">
  <div class="modal">
    <div class="card-header">
      <h3 class="card-title"><span class="dot"></span>目前參數對應之 XScript 程式碼</h3>
      <div style="display:flex; gap:8px;">
        <button class="btn sm primary" onclick="copyXScript()">複製程式碼</button>
        <button class="btn sm" onclick="closeCodeModal()">關閉</button>
      </div>
    </div>
    <pre id="xscriptOutput"></pre>
  </div>
</div>

<script>
// =========================================================================
// 全域狀態管理
// =========================================================================
const STOCK_META = new Map(); // symbol -> {count,minDate,maxDate}; OHLCV stays in IndexedDB until selected
let ACTIVE_STOCK_BARS = [];   // Only the selected ticker is held in page memory
let TSE_DATA = [];            // Loaded alongside the selected ticker
let dataWorker = null;
let workerRequestId = 0;
const workerPending = new Map();
let activeLoadToken = 0;
let activeStrategyMode = 'strategyB';
let activeStrategyDefinition = null;
let TSE_NAME = '';

let currentRes = null;
let currentFilter = 'all';
let currentSort = { key: 'no', asc: true };
let eqChartInst = null;
let ddChartInst = null;

// K-Line 視窗與互動狀態
const kState = {
  viewStart: 0,
  viewCount: 120,
  hoverBar: -1,
  hoverTradeNo: -1,
  pinnedTradeNo: -1,
  isDragging: false,
  dragStartX: 0,
  dragStartView: 0,
  markerBoxes: [], // [{x, y, w, h, tradeNo, type, barIdx}]
  layout: null
};

// 可自選統計指標清單（功能二）
const METRIC_DEFS = [
  { id: 'totalTrades', label: '交易次數', group: 'core', checked: true },
  { id: 'avgRet',      label: '平均獲利 (單筆均報酬)', group: 'core', checked: true },
  { id: 'totalRet',    label: '複利總報酬率', group: 'core', checked: true },
  { id: 'cagr',        label: '複利年報酬率 (CAGR)', group: 'core', checked: true },
  { id: 'mdd',         label: '最大回撤率 (MDD)', group: 'core', checked: true },
  { id: 'winRate',     label: '勝率 (勝/敗)', group: 'core', checked: true },
  { id: 'avgWinLoss',  label: '均勝 / 均敗', group: 'quant', checked: true },
  { id: 'payoff',      label: '賺賠比', group: 'quant', checked: true },
  { id: 'profitFactor',label: '獲利因子 (PF)', group: 'quant', checked: true },
  { id: 'sharpe',      label: 'Sharpe Ratio', group: 'quant', checked: true },
  { id: 'sortino',     label: 'Sortino Ratio', group: 'quant', checked: false },
  { id: 'calmar',      label: 'Calmar Ratio', group: 'quant', checked: false },
  { id: 'omega',       label: 'Omega Ratio (vs 0)', group: 'quant', checked: false },
  { id: 'avgHold',     label: '平均持有交易日', group: 'core', checked: true },
  { id: 'totalPnlNtd', label: '累計單利損益 (元)', group: 'quant', checked: false },
  { id: 'consec',      label: '最大連勝 / 連敗', group: 'quant', checked: false },
  { id: 'exposure',    label: '多空曝險時間佔比', group: 'quant', checked: false },
  { id: 'bhCompare',   label: '標的 Buy & Hold 對照', group: 'core', checked: true }
];
const selectedMetrics = new Set(METRIC_DEFS.filter(m => m.checked).map(m => m.id));

// =========================================================================
// 1. 檔案上傳與多股票自動解析（支援多檔、多工作表、TEJ 多股合併格式）
// =========================================================================
function normalizeDate(val) {
  if (val instanceof Date && !isNaN(val)) {
    const y = val.getFullYear();
    const m = String(val.getMonth() + 1).padStart(2, '0');
    const d = String(val.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }
  if (typeof val === 'number') {
    if (val > 19000101 && val < 21000101) {
      const s = String(Math.round(val));
      return `${s.slice(0, 4)}-${s.slice(4, 6)}-${s.slice(6, 8)}`;
    }
    const utc = new Date(Math.round((val - 25569) * 86400 * 1000));
    if (!isNaN(utc)) return utc.toISOString().slice(0, 10);
  }
  const s = String(val || '').trim().replace(/\//g, '-').replace(/\./g, '-');
  if (/^\d{8}$/.test(s)) return `${s.slice(0, 4)}-${s.slice(4, 6)}-${s.slice(6, 8)}`;
  const m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
  return '';
}

function pickField(row, keys) {
  for (const k of keys) {
    if (row[k] !== undefined && row[k] !== null && row[k] !== '') return row[k];
  }
  // 容錯：去空白比對
  const rowKeys = Object.keys(row);
  for (const rk of rowKeys) {
    const clean = rk.replace(/\s+/g, '').toLowerCase();
    for (const k of keys) {
      if (clean === k.replace(/\s+/g, '').toLowerCase()) {
        if (row[rk] !== undefined && row[rk] !== null && row[rk] !== '') return row[rk];
      }
    }
  }
  return undefined;
}

function toNum(v) {
  if (v === undefined || v === null || v === '') return NaN;
  if (typeof v === 'number') return v;
  return parseFloat(String(v).replace(/,/g, ''));
}

function initDataWorker() {
  if (dataWorker) return dataWorker;
  if (!window.Worker) throw new Error('瀏覽器不支援 Web Worker，無法啟用背景資料解析');
  dataWorker = new Worker('./data-worker.js');
  dataWorker.onmessage = (event) => {
    const msg = event.data || {};
    const pending = workerPending.get(msg.id);
    if (!pending) return;
    if (msg.progress) {
      if (pending.onProgress) pending.onProgress(msg);
      return;
    }
    workerPending.delete(msg.id);
    if (msg.ok) pending.resolve(msg.result);
    else pending.reject(new Error(msg.error || '資料工作失敗'));
  };
  dataWorker.onerror = (event) => {
    const error = new Error(event.message || '資料背景工作發生錯誤');
    dataWorker = null;
    for (const item of workerPending.values()) item.reject(error);
    workerPending.clear();
  };
  return dataWorker;
}

function workerRequest(type, payload = {}, onProgress = null) {
  const worker = initDataWorker();
  const id = ++workerRequestId;
  return new Promise((resolve, reject) => {
    workerPending.set(id, { resolve, reject, onProgress });
    worker.postMessage({ id, type, ...payload });
  });
}

async function parseStockFiles(fileList) {
  const msg = document.getElementById('uploadMsg');
  msg.textContent = '資料已交給背景工作執行緒解析；頁面仍可操作……';
  try {
    const result = await workerRequest('parseStocks', { files: Array.from(fileList) }, p => {
      msg.textContent = `${p.message}｜已處理 ${Number(p.rows || 0).toLocaleString('zh-TW')} 筆有效資料`;
    });
    STOCK_META.clear();
    for (const item of result.symbols) STOCK_META.set(item.symbol, item);
    refreshStockDropdown();
    msg.textContent = `完成：${STOCK_META.size} 檔標的、約 ${Number(result.totalRows).toLocaleString('zh-TW')} 筆有效列已寫入本機 IndexedDB。切換股票時才載入該檔資料。`;
    if (STOCK_META.size) await onStockChange();
  } catch (error) {
    STOCK_META.clear();
    ACTIVE_STOCK_BARS = [];
    try { await workerRequest('clearStocks'); } catch (_) {}
    refreshStockDropdown();
    msg.textContent = `資料解析失敗：${error.message}`;
    console.error(error);
  }
}

async function parseIndexFile(file) {
  if (!file) return;
  const msg = document.getElementById('uploadMsg');
  msg.textContent = '正在背景解析大盤資料……';
  try {
    const result = await workerRequest('parseIndex', { file }, p => {
      msg.textContent = `${p.message}｜已讀取 ${Number(p.rows || 0).toLocaleString('zh-TW')} 筆`;
    });
    TSE_NAME = result.fileName;
    document.getElementById('statusIndexBadge').textContent = `大盤指數：${result.minDate} ~ ${result.maxDate} (${result.count}日)`;
    document.getElementById('statusIndexBadge').className = 'badge ok';
    document.getElementById('loadedIndexChip').textContent = `📈 ${result.fileName} (${result.count}筆，已存本機)`;
    msg.textContent = `大盤資料已寫入 IndexedDB，共 ${result.count.toLocaleString('zh-TW')} 個交易日。`;
    if (document.getElementById('selStock').value) await onStockChange();
  } catch (error) {
    TSE_DATA = [];
    document.getElementById('statusIndexBadge').textContent = '大盤指數：未上傳';
    document.getElementById('statusIndexBadge').className = 'badge warn';
    msg.textContent = `大盤資料解析失敗：${error.message}`;
    console.error(error);
  }
}

async function restoreSavedData() {
  try {
    const result = await workerRequest('listSymbols');
    STOCK_META.clear();
    for (const item of result.symbols || []) STOCK_META.set(item.symbol, item);
    if (result.index && result.index.count >= 30) {
      document.getElementById('statusIndexBadge').textContent = `大盤指數：${result.index.minDate} ~ ${result.index.maxDate} (${result.index.count}日)`;
      document.getElementById('statusIndexBadge').className = 'badge ok';
      document.getElementById('loadedIndexChip').textContent = `📈 已保存的大盤資料 (${result.index.count}筆)`;
    }
    if (STOCK_META.size) {
      refreshStockDropdown();
      document.getElementById('uploadMsg').textContent = `已從本機 IndexedDB 還原 ${STOCK_META.size} 檔標的；無須重新上傳。`;
      await onStockChange();
    }
  } catch (error) {
    console.warn('本機資料還原失敗', error);
  }
}

function refreshStockDropdown() {
  const sel = document.getElementById('selStock');
  const prev = sel.value;
  sel.innerHTML = '';
  const names = Array.from(STOCK_META.keys()).sort((a,b)=>a.localeCompare(b,'zh-Hant'));
  for (const nm of names) {
    const meta = STOCK_META.get(nm);
    const opt = document.createElement('option');
    opt.value = nm;
    opt.textContent = `${nm}（${meta.minDate} ~ ${meta.maxDate}｜${meta.count.toLocaleString('zh-TW')} 日）`;
    sel.appendChild(opt);
  }
  if (prev && STOCK_META.has(prev)) sel.value = prev;
  else if (names.length) sel.value = names[0];
  sel.disabled = names.length === 0;
  document.getElementById('p_StartDate').disabled = names.length === 0;
  document.getElementById('p_EndDate').disabled = names.length === 0;
  document.getElementById('btnRun').disabled = names.length === 0;
  document.getElementById('statusStockBadge').textContent = names.length ? `已載入 ${names.length} 檔標的（本機資料庫）` : '尚未上傳股票資料';
  document.getElementById('statusStockBadge').className = names.length ? 'badge ok' : 'badge';
  renderStockChips();
}

function renderStockChips() {
  const wrap = document.getElementById('loadedStockChips');
  const cur = document.getElementById('selStock').value;
  wrap.replaceChildren();
  for (const [nm, meta] of STOCK_META.entries()) {
    const chip = document.createElement('span');
    chip.className = `stock-chip ${nm === cur ? 'selected' : ''}`;
    chip.textContent = `${nm} (${meta.count.toLocaleString('zh-TW')}日)`;
    chip.addEventListener('click', (event) => { event.stopPropagation(); selectStockByChip(nm); });
    wrap.appendChild(chip);
  }
}

function selectStockByChip(nm) {
  document.getElementById('selStock').value = nm;
  onStockChange();
}

function syncDateBoundsForCurrentStock(resetRange) {
  const arr = ACTIVE_STOCK_BARS;
  if (!arr.length) return;
  const minD = arr[Math.min(2, arr.length - 1)].date;
  const maxD = arr[arr.length - 1].date;
  const sEl = document.getElementById('p_StartDate');
  const eEl = document.getElementById('p_EndDate');
  sEl.min = arr[0].date; sEl.max = maxD;
  eEl.min = arr[0].date; eEl.max = maxD;
  if (resetRange || !sEl.value || sEl.value < arr[0].date || sEl.value > maxD) sEl.value = minD;
  if (resetRange || !eEl.value || eEl.value > maxD || eEl.value < arr[0].date) eEl.value = maxD;
}

async function onStockChange() {
  const sym = document.getElementById('selStock').value;
  if (!sym || !STOCK_META.has(sym)) return;
  const token = ++activeLoadToken;
  document.getElementById('uploadMsg').textContent = `正在從 IndexedDB 載入 ${sym}……`;
  try {
    const result = await workerRequest('loadSelection', { symbol: sym });
    if (token !== activeLoadToken) return;
    ACTIVE_STOCK_BARS = result.bars || [];
    TSE_DATA = result.tse || [];
    if (!ACTIVE_STOCK_BARS.length) throw new Error(`本機資料庫找不到 ${sym} 的行情資料`);
    renderStockChips();
    syncDateBoundsForCurrentStock(true);
    document.getElementById('uploadMsg').textContent = `${sym} 已載入 ${ACTIVE_STOCK_BARS.length.toLocaleString('zh-TW')} 根 K 線${TSE_DATA.length ? `，另載入大盤 ${TSE_DATA.length.toLocaleString('zh-TW')} 筆` : ''}。`;
    runBacktestAndRender();
  } catch (error) {
    document.getElementById('uploadMsg').textContent = `載入股票失敗：${error.message}`;
    console.error(error);
  }
}

function quickRange(type) {
  const arr = ACTIVE_STOCK_BARS;
  if (!arr.length) return;
  const maxD = arr[arr.length - 1].date;
  const minD = arr[Math.min(2, arr.length - 1)].date;
  let start = minD;
  if (type === '2020') start = '2020-01-01' > minD ? '2020-01-01' : minD;
  else if (type === '5y' || type === '3y' || type === '1y') {
    const yrs = parseInt(type,10);
    const d = new Date(maxD);
    d.setFullYear(d.getFullYear() - yrs);
    const iso = d.toISOString().slice(0, 10);
    start = iso > minD ? iso : minD;
  }
  document.getElementById('p_StartDate').value = start;
  document.getElementById('p_EndDate').value = maxD;
  runBacktestAndRender();
}

async function clearAllData() {
  activeLoadToken++;
  STOCK_META.clear();
  ACTIVE_STOCK_BARS = [];
  TSE_DATA = [];
  TSE_NAME = '';
  currentRes = null;
  document.getElementById('inputStockFiles').value = '';
  document.getElementById('inputIndexFile').value = '';
  document.getElementById('loadedIndexChip').innerHTML = '';
  document.getElementById('statusIndexBadge').textContent = '大盤指數：未上傳';
  document.getElementById('statusIndexBadge').className = 'badge warn';
  document.getElementById('resultsArea').classList.add('hidden');
  document.getElementById('emptyNotice').classList.remove('hidden');
  refreshStockDropdown();
  try { await workerRequest('clearAll'); } catch (error) { console.error(error); }
  document.getElementById('uploadMsg').textContent = '已清空頁面資料與本機 IndexedDB。';
}

// =========================================================================
// 2. 策略 B 核心回測引擎
// =========================================================================
function getParams() {
  return {
    Symbol: document.getElementById('selStock').value,
    MA_Len: Math.max(1, parseInt(document.getElementById('p_MA_Len').value) || 5),
    Entry_Mult: parseFloat(document.getElementById('p_Entry_Mult').value) || 1.04,
    Exit_Mult: parseFloat(document.getElementById('p_Exit_Mult').value) || 0.98,
    StopLoss_Pct: parseFloat(document.getElementById('p_StopLoss_Pct').value) || 5.0,
    TP_Regime1: parseFloat(document.getElementById('p_TP_Regime1').value) || 20.0,
    SL_Regime1: parseFloat(document.getElementById('p_SL_Regime1').value) || 3.0,
    Cooldown_Days: Math.max(0, parseInt(document.getElementById('p_Cooldown_Days').value) || 0),
    OrderQty: Math.max(1, parseInt(document.getElementById('p_OrderQty').value) || 1),
    StartDate: document.getElementById('p_StartDate').value,
    EndDate: document.getElementById('p_EndDate').value,
    ExecMode: document.getElementById('p_ExecMode').value,
    ShortMode: document.getElementById('p_ShortMode').value,
    TseMA: Math.max(2, parseInt(document.getElementById('p_TseMA').value) || 20),
    TseLag: Math.max(1, parseInt(document.getElementById('p_TseLag').value) || 5),
    MinRS: parseFloat(document.getElementById('p_MinRS').value) || 0.0,
    ShortSL: Math.max(0, parseFloat(document.getElementById('p_ShortSL').value) || 0.0),
    FeePct: Math.max(0, parseFloat(document.getElementById('p_FeePct').value) || 0.0)
  };
}

function applyPreset(name) {
  activeStrategyMode = 'strategyB';
  activeStrategyDefinition = null;
  document.getElementById('btnExportXScript').disabled = false;
  document.getElementById('legacyParamPanel').classList.remove('hidden');
  document.getElementById('dynamicParamPanel').classList.add('hidden');
  if (name === 'pasted') {
    document.getElementById('p_MA_Len').value = 5;
    document.getElementById('p_Entry_Mult').value = 1.04;
    document.getElementById('p_Exit_Mult').value = 0.98;
    document.getElementById('p_StopLoss_Pct').value = 5.0;
    document.getElementById('p_TP_Regime1').value = 20.0;
    document.getElementById('p_SL_Regime1').value = 3.0;
    document.getElementById('p_Cooldown_Days').value = 1;
    document.getElementById('p_ExecMode').value = 'intraday';
    document.getElementById('p_ShortMode').value = 'pasted';
    document.getElementById('p_MinRS').value = 0.0;
    document.getElementById('p_ShortSL').value = 0.0;
  } else if (name === 'fixed') {
    applyPreset('pasted');
    document.getElementById('p_ShortMode').value = 'fixed';
  } else if (name === 'sensitive') {
    document.getElementById('p_MA_Len').value = 5;
    document.getElementById('p_Entry_Mult').value = 1.03;
    document.getElementById('p_Exit_Mult').value = 0.98;
    document.getElementById('p_StopLoss_Pct').value = 3.0;
    document.getElementById('p_TP_Regime1').value = 12.0;
    document.getElementById('p_SL_Regime1').value = 3.0;
    document.getElementById('p_Cooldown_Days').value = 0;
    document.getElementById('p_ExecMode').value = 'intraday';
    document.getElementById('p_ShortMode').value = 'fixed';
    document.getElementById('p_MinRS').value = 0.0;
    document.getElementById('p_ShortSL').value = 0.0;
  }
  runBacktestAndRender();
}

// =========================================================================
// 3. 統計指標勾選器與 KPI 卡片渲染（功能二）
// =========================================================================
function fmtPct(v, sign = true) {
  if (v === null || v === undefined || isNaN(v)) return '—';
  if (!isFinite(v)) return '∞';
  return (sign && v > 0 ? '+' : '') + v.toFixed(2) + '%';
}

function fmtNtd(v) {
  return (v > 0 ? '+' : '') + Math.round(v).toLocaleString('zh-TW');
}

function buildMetricPicker() {
  const wrap = document.getElementById('metricPicker');
  wrap.innerHTML = METRIC_DEFS.map(m => {
    const ck = selectedMetrics.has(m.id);
    return `<label class="metric-chk ${ck ? 'checked' : ''}">
      <input type="checkbox" ${ck ? 'checked' : ''} onchange="toggleMetric('${m.id}', this)" />
      ${m.label}
    </label>`;
  }).join('');
}

function toggleMetric(id, el) {
  if (el.checked) selectedMetrics.add(id);
  else selectedMetrics.delete(id);
  el.parentElement.classList.toggle('checked', el.checked);
  if (currentRes) renderKPIs(currentRes);
}

function selectMetricPreset(preset) {
  selectedMetrics.clear();
  for (const m of METRIC_DEFS) {
    if (preset === 'all' || (preset === 'core' && m.group === 'core') || (preset === 'quant' && (m.group === 'core' || m.group === 'quant'))) {
      selectedMetrics.add(m.id);
    }
  }
  buildMetricPicker();
  if (currentRes) renderKPIs(currentRes);
}

function getMetricCardData(res) {
  const m = res.metrics;
  return {
    totalTrades:  { cls: 'accent', label: '交易次數', val: `${m.totalTrades} 筆`, sub: `🐂 多單 ${m.longCount} 筆｜🐻 空單 ${m.shortCount} 筆` },
    avgRet:       { cls: m.avgRet >= 0 ? 'up' : 'down', label: '平均獲利 (單筆均報酬)', val: fmtPct(m.avgRet), sub: `所有已平倉交易算術平均` },
    totalRet:     { cls: m.totalRet >= 0 ? 'up' : 'down', label: '複利總報酬率', val: fmtPct(m.totalRet), sub: `期末複利淨值 ${(1 + m.totalRet / 100).toFixed(2)}x` },
    cagr:         { cls: m.cagr >= 0 ? 'up' : 'down', label: '複利年報酬率 (CAGR)', val: fmtPct(m.cagr), sub: `標的 B&H 年化：${fmtPct(m.bhCagr)}` },
    mdd:          { cls: 'down', label: '最大回撤率 (MDD)', val: fmtPct(m.mdd, false), sub: `標的 B&H MDD：${fmtPct(m.bhMdd, false)}` },
    winRate:      { cls: '', label: '勝率 (勝 / 敗)', val: `${m.winRate.toFixed(2)}%`, sub: `${m.wins} 勝 / ${m.losses} 敗` },
    avgWinLoss:   { cls: '', label: '平均獲利 / 平均虧損', val: `${fmtPct(m.avgWin)}`, sub: `均虧：${fmtPct(m.avgLoss)}` },
    payoff:       { cls: '', label: '賺賠比 (Payoff)', val: m.payoff.toFixed(2), sub: `均勝 ÷ |均敗|` },
    profitFactor: { cls: '', label: '獲利因子 (PF)', val: isFinite(m.profitFactor) ? m.profitFactor.toFixed(2) : '∞', sub: `總獲利 ÷ |總虧損|` },
    sharpe:       { cls: '', label: 'Sharpe Ratio', val: m.sharpe.toFixed(2), sub: `年化風險調整報酬` },
    sortino:      { cls: '', label: 'Sortino Ratio', val: m.sortino.toFixed(2), sub: `僅懲罰下行波動` },
    calmar:       { cls: '', label: 'Calmar Ratio', val: m.calmar.toFixed(2), sub: `CAGR ÷ |MDD|` },
    omega:        { cls: '', label: 'Omega Ratio', val: isFinite(m.omega) ? m.omega.toFixed(2) : '∞', sub: `正日報酬總和 ÷ 負日報酬總和` },
    avgHold:      { cls: '', label: '平均持有交易日', val: `${m.avgHold.toFixed(1)} 日`, sub: `每筆交易平均持倉天數` },
    totalPnlNtd:  { cls: m.totalPnlNtd >= 0 ? 'up' : 'down', label: `累計單利損益 (${res.params.OrderQty}張)`, val: `${fmtNtd(m.totalPnlNtd)} 元`, sub: `依設定張數與成本估算` },
    consec:       { cls: '', label: '最大連勝 / 連敗', val: `${m.maxCW} 連勝`, sub: `最大連續虧損：${m.maxCL} 筆` },
    exposure:     { cls: '', label: '多空曝險時間佔比', val: `${(m.longExp + m.shortExp).toFixed(1)}%`, sub: `多 ${m.longExp.toFixed(1)}%｜空 ${m.shortExp.toFixed(1)}%` },
    bhCompare:    { cls: '', label: 'Buy & Hold 同期報酬', val: fmtPct(m.bhRet), sub: `CAGR ${fmtPct(m.bhCagr)}｜MDD ${fmtPct(m.bhMdd, false)}` }
  };
}

function renderKPIs(res) {
  const dict = getMetricCardData(res);
  const grid = document.getElementById('kpiGrid');
  const html = METRIC_DEFS
    .filter(d => selectedMetrics.has(d.id))
    .map(d => {
      const c = dict[d.id];
      return `<div class="kpi ${c.cls}">
        <div class="kpi-label">${c.label}</div>
        <div class="kpi-val">${c.val}</div>
        <div class="kpi-sub">${c.sub}</div>
      </div>`;
    }).join('');
  grid.innerHTML = html || '<div class="hint">請至少勾選一項統計數據。</div>';
}

// =========================================================================
// 4. 仿 XQ 專業互動 K 線圖引擎（🐂多單 / 🐻空單 + Hover 交易詳情卡片）
// =========================================================================
function toggleChartTheme() {
  document.getElementById('klineShell').classList.toggle('dark-chart');
  drawKline();
}

function resetKlineView() {
  if (!currentRes || !currentRes.bars.length) return;
  const total = currentRes.bars.length;
  kState.viewCount = Math.min(130, total);
  kState.viewStart = Math.max(0, total - kState.viewCount);
  kState.pinnedTradeNo = -1;
  syncSlider();
  drawKline();
}

function fitAllKline() {
  if (!currentRes || !currentRes.bars.length) return;
  kState.viewStart = 0;
  kState.viewCount = currentRes.bars.length;
  syncSlider();
  drawKline();
}

function panChart(delta) {
  if (!currentRes || !currentRes.bars.length) return;
  const maxStart = Math.max(0, currentRes.bars.length - kState.viewCount);
  kState.viewStart = Math.max(0, Math.min(maxStart, kState.viewStart + delta));
  syncSlider();
  drawKline();
}

function zoomChart(factor, anchorRatio = 0.5) {
  if (!currentRes || !currentRes.bars.length) return;
  const total = currentRes.bars.length;
  const oldCount = kState.viewCount;
  const newCount = Math.max(25, Math.min(total, Math.round(oldCount * factor)));
  const anchorBar = kState.viewStart + oldCount * anchorRatio;
  let newStart = Math.round(anchorBar - newCount * anchorRatio);
  newStart = Math.max(0, Math.min(total - newCount, newStart));
  kState.viewCount = newCount;
  kState.viewStart = newStart;
  syncSlider();
  drawKline();
}

function syncSlider() {
  if (!currentRes || !currentRes.bars.length) return;
  const sl = document.getElementById('klineScroll');
  const maxStart = Math.max(0, currentRes.bars.length - kState.viewCount);
  sl.max = maxStart;
  sl.value = kState.viewStart;
  const sBar = currentRes.bars[kState.viewStart];
  const eBar = currentRes.bars[Math.min(currentRes.bars.length - 1, kState.viewStart + kState.viewCount - 1)];
  document.getElementById('klineRangeText').textContent = `${sBar.date} ~ ${eBar.date}（顯示 ${kState.viewCount} / ${currentRes.bars.length} 根）`;
}

function onSliderScroll(val) {
  kState.viewStart = parseInt(val) || 0;
  syncSlider();
  drawKline();
}

function jumpToTrade(tradeNo) {
  if (!currentRes) return;
  const t = currentRes.trades.find(x => x.no === tradeNo);
  if (!t) return;
  const total = currentRes.bars.length;
  const span = Math.max(40, (t.exitLocalIdx - t.entryLocalIdx) + 50);
  kState.viewCount = Math.min(total, Math.max(70, span));
  const center = Math.round((t.entryLocalIdx + t.exitLocalIdx) / 2);
  kState.viewStart = Math.max(0, Math.min(total - kState.viewCount, center - Math.round(kState.viewCount / 2)));
  kState.pinnedTradeNo = tradeNo;
  kState.hoverTradeNo = tradeNo;
  syncSlider();
  drawKline();
  document.getElementById('klineShell').scrollIntoView({ behavior: 'smooth', block: 'center' });
}

function updateTopQuoteBar(barIdx) {
  if (!currentRes || !currentRes.bars.length) return;
  const idx = (barIdx >= 0 && barIdx < currentRes.bars.length) ? barIdx : currentRes.bars.length - 1;
  const b = currentRes.bars[idx];
  const chg = b.c - b.prevC;
  const chgPct = b.prevC > 0 ? (chg / b.prevC) * 100 : 0;
  const cls = chg > 0 ? 'xq-up' : (chg < 0 ? 'xq-down' : 'xq-flat');
  const arrow = chg > 0 ? '▲' : (chg < 0 ? '▼' : '');

  document.getElementById('xqSymName').textContent = currentRes.params.Symbol;
  const priceEl = document.getElementById('xqClose');
  priceEl.textContent = b.c.toFixed(2);
  priceEl.className = `xq-price ${cls}`;

  const chgEl = document.getElementById('xqChg');
  chgEl.textContent = `${arrow}${Math.abs(chg).toFixed(2)} (${chgPct >= 0 ? '+' : ''}${chgPct.toFixed(2)}%)`;
  chgEl.className = cls;

  document.getElementById('xqOhlcv').innerHTML = `
    <span>日期：<b>${b.date}</b></span>
    <span>開：<b class="${b.o >= b.prevC ? 'xq-up' : 'xq-down'}">${b.o.toFixed(2)}</b></span>
    <span>高：<b class="${b.h >= b.prevC ? 'xq-up' : 'xq-down'}">${b.h.toFixed(2)}</b></span>
    <span>低：<b class="${b.l >= b.prevC ? 'xq-up' : 'xq-down'}">${b.l.toFixed(2)}</b></span>
    <span>量：<b>${Math.round(b.v).toLocaleString('zh-TW')}</b></span>
  `;
}

function drawRoundedRect(ctx, x, y, w, h, r) {
  ctx.beginPath();
  ctx.moveTo(x + r, y);
  ctx.lineTo(x + w - r, y);
  ctx.quadraticCurveTo(x + w, y, x + w, y + r);
  ctx.lineTo(x + w, y + h - r);
  ctx.quadraticCurveTo(x + w, y + h, x + w - r, y + h);
  ctx.lineTo(x + r, y + h);
  ctx.quadraticCurveTo(x, y + h, x, y + h - r);
  ctx.lineTo(x, y + r);
  ctx.quadraticCurveTo(x, y, x + r, y);
  ctx.closePath();
}

function drawKline() {
  const canvas = document.getElementById('klineCanvas');
  const wrap = document.getElementById('klineWrap');
  if (!currentRes || !currentRes.bars.length) return;

  const isDark = document.getElementById('klineShell').classList.contains('dark-chart');
  const dpr = window.devicePixelRatio || 1;
  const W = wrap.clientWidth;
  const H = wrap.clientHeight;
  canvas.width = Math.round(W * dpr);
  canvas.height = Math.round(H * dpr);

  const ctx = canvas.getContext('2d');
  ctx.scale(dpr, dpr);

  const bgCol = isDark ? '#0c1322' : '#ffffff';
  const gridCol = isDark ? 'rgba(148,163,184,0.12)' : '#e5e7eb';
  const axisCol = isDark ? '#94a3b8' : '#475569';
  const upCol = '#ef4444';
  const downCol = isDark ? '#22c55e' : '#111827';
  const downVolCol = isDark ? 'rgba(34,197,94,0.45)' : 'rgba(22,163,74,0.45)';
  const upVolCol = 'rgba(239,68,68,0.45)';

  ctx.fillStyle = bgCol;
  ctx.fillRect(0, 0, W, H);

  const padL = 12, padR = 64, padT = 36, padB = 28;
  const plotW = W - padL - padR;
  const volH = Math.round((H - padT - padB) * 0.17);
  const priceH = (H - padT - padB) - volH - 12;
  const volTop = padT + priceH + 12;

  const start = kState.viewStart;
  const count = Math.min(kState.viewCount, currentRes.bars.length - start);
  const slice = currentRes.bars.slice(start, start + count);
  if (!slice.length) return;

  // 計算價格區間（預留上下空間給牛/熊標籤）
  let minP = Infinity, maxP = -Infinity, maxV = 1;
  const showMA = document.getElementById('chkKlineMA').checked;
  for (const b of slice) {
    if (b.l < minP) minP = b.l;
    if (b.h > maxP) maxP = b.h;
    if (showMA) {
      if (b.ma5 !== null) { minP = Math.min(minP, b.ma5); maxP = Math.max(maxP, b.ma5); }
      if (b.ma240 !== null) { minP = Math.min(minP, b.ma240); maxP = Math.max(maxP, b.ma240); }
    }
    if (b.v > maxV) maxV = b.v;
  }
  const pSpan = Math.max(maxP - minP, 0.05);
  minP -= pSpan * 0.14;
  maxP += pSpan * 0.14;

  const stepX = plotW / count;
  const xOf = (localI) => padL + (localI - start + 0.5) * stepX;
  const yOf = (price) => padT + ((maxP - price) / (maxP - minP)) * priceH;

  kState.layout = { padL, padR, padT, padB, plotW, priceH, volTop, volH, start, count, stepX, minP, maxP };

  // 水平網格與右側價格刻度
  ctx.font = '11px ui-monospace, Menlo, Consolas, sans-serif';
  ctx.textAlign = 'left';
  ctx.textBaseline = 'middle';
  const yTicks = 6;
  for (let t = 0; t <= yTicks; t++) {
    const pVal = minP + (maxP - minP) * (t / yTicks);
    const y = yOf(pVal);
    ctx.strokeStyle = gridCol;
    ctx.lineWidth = 1;
    ctx.beginPath();
    ctx.moveTo(padL, y);
    ctx.lineTo(padL + plotW, y);
    ctx.stroke();

    ctx.fillStyle = axisCol;
    ctx.fillText(pVal.toFixed(2), padL + plotW + 6, y);
  }

  // 成交量分隔線
  ctx.strokeStyle = isDark ? '#253659' : '#cbd5e1';
  ctx.beginPath();
  ctx.moveTo(padL, volTop - 4);
  ctx.lineTo(padL + plotW, volTop - 4);
  ctx.stroke();

  // 垂直時間軸刻度
  const xLabelStep = Math.max(1, Math.ceil(count / 9));
  ctx.textAlign = 'center';
  ctx.textBaseline = 'top';
  for (let j = 0; j < count; j += xLabelStep) {
    const x = padL + (j + 0.5) * stepX;
    ctx.strokeStyle = gridCol;
    ctx.beginPath();
    ctx.moveTo(x, padT);
    ctx.lineTo(x, volTop + volH);
    ctx.stroke();

    ctx.fillStyle = axisCol;
    ctx.fillText(slice[j].date, x, volTop + volH + 6);
  }

  // 繪製成交量與 K 棒
  const bodyW = Math.max(1.6, Math.min(14, stepX * 0.66));
  for (let j = 0; j < count; j++) {
    const b = slice[j];
    const cx = padL + (j + 0.5) * stepX;
    const isUp = b.c >= b.o;

    // 成交量柱
    const vh = (b.v / maxV) * (volH - 4);
    ctx.fillStyle = isUp ? upVolCol : downVolCol;
    ctx.fillRect(cx - bodyW / 2, volTop + volH - vh, bodyW, vh);

    // K 棒上下影線
    const yH = yOf(b.h), yL = yOf(b.l), yO = yOf(b.o), yC = yOf(b.c);
    ctx.strokeStyle = isUp ? upCol : downCol;
    ctx.lineWidth = Math.max(1, Math.min(1.6, bodyW * 0.22));
    ctx.beginPath();
    ctx.moveTo(cx, yH);
    ctx.lineTo(cx, yL);
    ctx.stroke();

    // K 棒實體
    const topY = Math.min(yO, yC);
    const rectH = Math.max(1.2, Math.abs(yC - yO));
    if (isUp) {
      ctx.fillStyle = isDark ? '#ef4444' : '#f87171';
      ctx.fillRect(cx - bodyW / 2, topY, bodyW, rectH);
      ctx.strokeStyle = '#dc2626';
      ctx.lineWidth = 1;
      ctx.strokeRect(cx - bodyW / 2, topY, bodyW, rectH);
    } else {
      ctx.fillStyle = downCol;
      ctx.fillRect(cx - bodyW / 2, topY, bodyW, rectH);
    }
  }

  // 均線 (5MA / 10MA / 240MA)
  if (showMA) {
    const drawMA = (prop, color, dash = []) => {
      ctx.save();
      ctx.strokeStyle = color;
      ctx.lineWidth = 1.3;
      ctx.setLineDash(dash);
      ctx.beginPath();
      let started = false;
      for (let j = 0; j < count; j++) {
        const val = slice[j][prop];
        if (val === null || val === undefined) continue;
        const x = padL + (j + 0.5) * stepX;
        const y = yOf(val);
        if (!started) { ctx.moveTo(x, y); started = true; }
        else ctx.lineTo(x, y);
      }
      ctx.stroke();
      ctx.restore();
    };
    drawMA('ma5', '#f59e0b');
    drawMA('ma10', '#3b82f6');
    drawMA('ma240', '#a855f7', [4, 3]);
  }

  // 高亮目前滑鼠懸停或鎖定交易的進出場連線
  const activeTradeNo = kState.hoverTradeNo > 0 ? kState.hoverTradeNo : kState.pinnedTradeNo;
  if (activeTradeNo > 0) {
    const t = currentRes.trades.find(x => x.no === activeTradeNo);
    if (t) {
      const x1 = xOf(t.entryLocalIdx), y1 = yOf(t.entryPrice);
      const x2 = xOf(t.exitLocalIdx), y2 = yOf(t.exitPrice);
      ctx.save();
      ctx.beginPath();
      ctx.rect(padL, padT, plotW, priceH);
      ctx.clip();
      ctx.strokeStyle = t.dir === '多' ? '#dc2626' : '#f97316';
      ctx.lineWidth = 2.2;
      ctx.setLineDash([5, 4]);
      ctx.beginPath();
      ctx.moveTo(x1, y1);
      ctx.lineTo(x2, y2);
      ctx.stroke();
      ctx.restore();
    }
  }

  // 收集視窗內的所有進出場符號，並按「同根K棒＋上方/下方」分組堆疊防重疊
  const stackedTop = new Map();    // barIdx -> Array<marker>
  const stackedBottom = new Map(); // barIdx -> Array<marker>

  const pushMarker = (map, barIdx, obj) => {
    if (barIdx < start || barIdx >= start + count) return;
    if (!map.has(barIdx)) map.set(barIdx, []);
    map.get(barIdx).push(obj);
  };

  for (const t of currentRes.trades) {
    if (t.dir === '多') {
      // 多單：進場在下方（紅底🐂），出場在上方（綠框🐂）
      pushMarker(stackedBottom, t.entryLocalIdx, { trade: t, kind: 'long_entry', icon: '🐂', label: `#${String(t.no).padStart(2, '0')}` });
      pushMarker(stackedTop, t.exitLocalIdx, { trade: t, kind: 'long_exit', icon: '🐂', label: `#${String(t.no).padStart(2, '0')}` });
    } else {
      // 空單：進場在上方（橘紫🐻），出場在下方（藍框🐻）
      pushMarker(stackedTop, t.entryLocalIdx, { trade: t, kind: 'short_entry', icon: '🐻', label: `#${String(t.no).padStart(2, '0')}` });
      pushMarker(stackedBottom, t.exitLocalIdx, { trade: t, kind: 'short_exit', icon: '🐻', label: `#${String(t.no).padStart(2, '0')}` });
    }
  }
  // 若有期末未平倉部位，也標記在 K 線圖上
  if (currentRes.openPos) {
    const op = currentRes.openPos;
    const fakeTrade = {
      no: 0, dir: op.dir, regime: '持有中',
      entryDate: op.entryDate, entryPrice: op.entryPrice, entryLabel: op.entryLabel,
      exitDate: op.lastDate + ' (未平倉)', exitPrice: op.lastPrice, exitLabel: '期末持倉中',
      holdBars: currentRes.bars.length - 1 - op.entryLocalIdx,
      retPct: op.unRet, pnlNtd: op.unPnl, theory2xPct: null
    };
    if (op.dir === '多') {
      pushMarker(stackedBottom, op.entryLocalIdx, { trade: fakeTrade, kind: 'long_entry', icon: '🐂', label: '持倉' });
    } else {
      pushMarker(stackedTop, op.entryLocalIdx, { trade: fakeTrade, kind: 'short_entry', icon: '🐻', label: '持倉' });
    }
  }

  // 繪製牛/熊符號標籤並記錄碰撞盒供滑鼠懸停感測
  kState.markerBoxes = [];
  const pillW = count > 260 ? 34 : 44;
  const pillH = count > 260 ? 22 : 26;

  const renderMarkerPill = (cx, yAnchor, isTop, stackIdx, item) => {
    const isHi = (activeTradeNo > 0 && item.trade.no === activeTradeNo);
    const gap = 4;
    const y = isTop
      ? Math.max(padT + 2, yAnchor - 10 - (stackIdx + 1) * (pillH + gap))
      : Math.min(padT + priceH - pillH - 2, yAnchor + 10 + stackIdx * (pillH + gap));
    const x = cx - pillW / 2;

    let fill, stroke, txtCol;
    if (item.kind === 'long_entry') {
      fill = isHi ? '#b91c1c' : '#dc2626'; stroke = '#ffffff'; txtCol = '#ffffff';
    } else if (item.kind === 'long_exit') {
      fill = isHi ? '#15803d' : (isDark ? '#0f291e' : '#ffffff'); stroke = '#16a34a'; txtCol = isHi ? '#ffffff' : '#16a34a';
    } else if (item.kind === 'short_entry') {
      fill = isHi ? '#c2410c' : '#ea580c'; stroke = '#ffffff'; txtCol = '#ffffff';
    } else {
      fill = isHi ? '#1d4ed8' : (isDark ? '#172554' : '#ffffff'); stroke = '#2563eb'; txtCol = isHi ? '#ffffff' : '#2563eb';
    }

    ctx.save();
    if (isHi) {
      ctx.shadowColor = 'rgba(0,0,0,0.35)';
      ctx.shadowBlur = 8;
    }
    drawRoundedRect(ctx, x, y, pillW, pillH, 5);
    ctx.fillStyle = fill;
    ctx.fill();
    ctx.lineWidth = isHi ? 2.2 : 1.5;
    ctx.strokeStyle = stroke;
    ctx.stroke();

    // 指向 K 棒的小三角形指針
    ctx.beginPath();
    if (isTop) {
      ctx.moveTo(cx - 4, y + pillH);
      ctx.lineTo(cx + 4, y + pillH);
      ctx.lineTo(cx, y + pillH + 5);
    } else {
      ctx.moveTo(cx - 4, y);
      ctx.lineTo(cx + 4, y);
      ctx.lineTo(cx, y - 5);
    }
    ctx.closePath();
    ctx.fillStyle = stroke === '#ffffff' ? fill : stroke;
    ctx.fill();
    ctx.restore();

    // 繪製牛/熊符號 + 交易編號
    ctx.fillStyle = txtCol;
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.font = count > 260 ? 'bold 10px sans-serif' : 'bold 11px sans-serif';
    ctx.fillText(`${item.icon}${item.label}`, cx, y + pillH / 2 + 0.5);

    kState.markerBoxes.push({ x, y, w: pillW, h: pillH, trade: item.trade, kind: item.kind });
  };

  for (const [bIdx, list] of stackedTop.entries()) {
    const cx = xOf(bIdx);
    const yH = yOf(currentRes.bars[bIdx].h);
    list.forEach((item, sIdx) => renderMarkerPill(cx, yH, true, sIdx, item));
  }
  for (const [bIdx, list] of stackedBottom.entries()) {
    const cx = xOf(bIdx);
    const yL = yOf(currentRes.bars[bIdx].l);
    list.forEach((item, sIdx) => renderMarkerPill(cx, yL, false, sIdx, item));
  }

  // 十字游標（Crosshair）
  if (kState.hoverBar >= start && kState.hoverBar < start + count) {
    const hb = currentRes.bars[kState.hoverBar];
    const hx = xOf(kState.hoverBar);
    const hy = yOf(hb.c);

    ctx.save();
    ctx.strokeStyle = isDark ? 'rgba(148,163,184,0.5)' : 'rgba(71,85,105,0.5)';
    ctx.lineWidth = 1;
    ctx.setLineDash([3, 3]);
    ctx.beginPath();
    ctx.moveTo(hx, padT);
    ctx.lineTo(hx, volTop + volH);
    ctx.moveTo(padL, hy);
    ctx.lineTo(padL + plotW, hy);
    ctx.stroke();
    ctx.restore();

    // 右側收盤價浮標
    ctx.fillStyle = isDark ? '#3b82f6' : '#1e293b';
    ctx.fillRect(padL + plotW + 1, hy - 9, padR - 4, 18);
    ctx.fillStyle = '#ffffff';
    ctx.font = 'bold 11px ui-monospace, Menlo, Consolas, sans-serif';
    ctx.textAlign = 'left';
    ctx.textBaseline = 'middle';
    ctx.fillText(hb.c.toFixed(2), padL + plotW + 5, hy);

    // 底部日期浮標
    const dw = 76;
    ctx.fillStyle = isDark ? '#3b82f6' : '#1e293b';
    ctx.fillRect(Math.max(padL, Math.min(padL + plotW - dw, hx - dw / 2)), volTop + volH + 2, dw, 18);
    ctx.fillStyle = '#ffffff';
    ctx.textAlign = 'center';
    ctx.fillText(hb.date, Math.max(padL + dw / 2, Math.min(padL + plotW - dw / 2, hx)), volTop + volH + 11);
  }
}

function showTradeTooltip(trade, mouseX, mouseY) {
  const tt = document.getElementById('tradeTooltip');
  const wrap = document.getElementById('klineWrap');
  const icon = trade.dir === '多' ? '🐂' : '🐻';
  const actionIn = trade.dir === '多' ? '買進' : '放空';
  const actionOut = trade.dir === '多' ? '賣出' : '回補';
  const retCls = trade.retPct > 0 ? 'tt-buy' : (trade.retPct < 0 ? 'tt-sell' : '');
  const noStr = trade.no > 0 ? `交易(#${String(trade.no).padStart(2, '0')})` : '期末未平倉部位';
  const thLine = (trade.theory2xPct !== null && trade.theory2xPct !== undefined)
    ? `<div class="tt-sub">同期理論 2x 大盤：${fmtPct(trade.theory2xPct)}</div>` : '';

  tt.innerHTML = `
    <div class="tt-title">
      <span>${icon} ${noStr}｜${trade.dir}單</span>
      <span class="tt-sub">${trade.regime}</span>
    </div>
    <div>${trade.entryDate} <span class="${trade.dir === '多' ? 'tt-buy' : 'tt-sell'}">${actionIn}</span> <b>${trade.entryPrice.toFixed(2)}</b></div>
    <div class="tt-sub">進場訊息：${trade.entryLabel}</div>
    <div style="margin-top:4px;">${trade.exitDate} <span class="${trade.dir === '多' ? 'tt-sell' : 'tt-buy'}">${actionOut}</span> <b>${trade.exitPrice.toFixed(2)}</b></div>
    <div class="tt-sub">出場訊息：${trade.exitLabel}</div>
    <div class="tt-ret">
      報酬率：<span class="${retCls}">${fmtPct(trade.retPct)}</span>
      <span class="tt-sub">（${fmtNtd(trade.pnlNtd)} 元｜持有 ${trade.holdBars} 日）</span>
    </div>
    ${thLine}
  `;
  tt.style.display = 'block';

  // 自動防超出畫布邊界
  const ttW = tt.offsetWidth || 280;
  const ttH = tt.offsetHeight || 160;
  let left = mouseX + 16;
  let top = mouseY - 12;
  if (left + ttW > wrap.clientWidth - 8) left = mouseX - ttW - 16;
  if (top + ttH > wrap.clientHeight - 8) top = wrap.clientHeight - ttH - 8;
  if (top < 8) top = 8;
  if (left < 8) left = 8;
  tt.style.left = `${left}px`;
  tt.style.top = `${top}px`;
}

function hideTradeTooltip() {
  document.getElementById('tradeTooltip').style.display = 'none';
}

function bindKlineEvents() {
  const canvas = document.getElementById('klineCanvas');

  canvas.addEventListener('mousemove', (e) => {
    if (!currentRes || !kState.layout) return;
    const rect = canvas.getBoundingClientRect();
    const mx = e.clientX - rect.left;
    const my = e.clientY - rect.top;

    if (kState.isDragging) {
      const dx = mx - kState.dragStartX;
      const shiftBars = Math.round(-dx / kState.layout.stepX);
      const maxStart = Math.max(0, currentRes.bars.length - kState.viewCount);
      kState.viewStart = Math.max(0, Math.min(maxStart, kState.dragStartView + shiftBars));
      syncSlider();
      hideTradeTooltip();
      drawKline();
      return;
    }

    // 偵測是否滑鼠移到牛/熊符號上（從後往前檢查最上層）
    let hit = null;
    for (let i = kState.markerBoxes.length - 1; i >= 0; i--) {
      const mb = kState.markerBoxes[i];
      if (mx >= mb.x - 2 && mx <= mb.x + mb.w + 2 && my >= mb.y - 2 && my <= mb.y + mb.h + 2) {
        hit = mb;
        break;
      }
    }

    const { padL, plotW, start, count, stepX } = kState.layout;
    let barIdx = -1;
    if (mx >= padL && mx <= padL + plotW) {
      const rel = Math.floor((mx - padL) / stepX);
      barIdx = Math.max(start, Math.min(start + count - 1, start + rel));
    }

    const prevHoverBar = kState.hoverBar;
    const prevHoverTrade = kState.hoverTradeNo;
    kState.hoverBar = barIdx;
    kState.hoverTradeNo = hit ? hit.trade.no : -1;

    canvas.style.cursor = hit ? 'pointer' : 'crosshair';
    if (hit) showTradeTooltip(hit.trade, mx, my);
    else hideTradeTooltip();

    if (barIdx >= 0) updateTopQuoteBar(barIdx);
    if (prevHoverBar !== kState.hoverBar || prevHoverTrade !== kState.hoverTradeNo) drawKline();
  });

  canvas.addEventListener('mousedown', (e) => {
    if (!currentRes) return;
    const rect = canvas.getBoundingClientRect();
    kState.isDragging = true;
    kState.dragStartX = e.clientX - rect.left;
    kState.dragStartView = kState.viewStart;
    canvas.style.cursor = 'grabbing';
  });

  window.addEventListener('mouseup', () => {
    if (kState.isDragging) {
      kState.isDragging = false;
      canvas.style.cursor = 'crosshair';
    }
  });

  canvas.addEventListener('mouseleave', () => {
    if (!kState.isDragging) {
      kState.hoverBar = -1;
      kState.hoverTradeNo = -1;
      hideTradeTooltip();
      drawKline();
    }
  });

  canvas.addEventListener('wheel', (e) => {
    if (!currentRes || !kState.layout) return;
    e.preventDefault();
    const rect = canvas.getBoundingClientRect();
    const mx = e.clientX - rect.left;
    const ratio = Math.max(0, Math.min(1, (mx - kState.layout.padL) / kState.layout.plotW));
    zoomChart(e.deltaY > 0 ? 1.2 : 0.82, ratio);
  }, { passive: false });

  window.addEventListener('resize', () => { if (currentRes) drawKline(); });
}

// =========================================================================
// 5. 淨值與回撤圖表 (Chart.js)
// =========================================================================
function renderEqCharts() {
  if (!currentRes) return;
  const bars = currentRes.bars;
  // Preserve local peaks/troughs while limiting chart rendering to at most ~1,800 points.
  const maxPoints = 1800;
  let chartIndices;
  if (bars.length <= maxPoints) chartIndices = bars.map((_, i) => i);
  else {
    const bucketCount = Math.max(1, Math.floor(maxPoints / 8));
    const bucketSize = Math.ceil(bars.length / bucketCount);
    const keep = new Set([0, bars.length - 1]);
    for (let start = 0; start < bars.length; start += bucketSize) {
      const end = Math.min(bars.length, start + bucketSize);
      const keys = [
        i => bars[i].eq, i => bars[i].bhEq,
        i => currentRes.ddSeries[i], i => currentRes.bhDdSeries[i]
      ];
      for (const valueAt of keys) {
        let minI = start, maxI = start;
        for (let i = start + 1; i < end; i++) {
          if (valueAt(i) < valueAt(minI)) minI = i;
          if (valueAt(i) > valueAt(maxI)) maxI = i;
        }
        keep.add(minI); keep.add(maxI);
      }
    }
    chartIndices = Array.from(keep).sort((a, b) => a - b);
  }
  const labels = chartIndices.map(i => bars[i].date);
  const logEq = document.getElementById('chkLogEq').checked;

  if (eqChartInst) eqChartInst.destroy();
  eqChartInst = new Chart(document.getElementById('eqChart'), {
    type: 'line',
    data: {
      labels,
      datasets: [
        { label: `策略淨值 (${fmtPct(currentRes.metrics.totalRet)})`, data: chartIndices.map(i => bars[i].eq), borderColor: '#f97316', borderWidth: 2, pointRadius: 0 },
        { label: `Buy & Hold (${fmtPct(currentRes.metrics.bhRet)})`, data: chartIndices.map(i => bars[i].bhEq), borderColor: '#94a3b8', borderWidth: 1.3, borderDash: [5, 4], pointRadius: 0 }
      ]
    },
    options: {
      responsive: true, maintainAspectRatio: false,
      interaction: { mode: 'index', intersect: false },
      plugins: { legend: { labels: { color: '#cbd5e1' } } },
      scales: {
        x: { ticks: { color: '#94a3b8', maxTicksLimit: 8 }, grid: { color: 'rgba(37,54,89,0.4)' } },
        y: { type: logEq ? 'logarithmic' : 'linear', ticks: { color: '#94a3b8' }, grid: { color: 'rgba(37,54,89,0.4)' } }
      }
    }
  });

  if (ddChartInst) ddChartInst.destroy();
  ddChartInst = new Chart(document.getElementById('ddChart'), {
    type: 'line',
    data: {
      labels,
      datasets: [
        { label: `策略回撤 (MDD ${fmtPct(currentRes.metrics.mdd, false)})`, data: chartIndices.map(i => currentRes.ddSeries[i]), borderColor: '#ef4444', backgroundColor: 'rgba(239,68,68,0.16)', fill: true, borderWidth: 1.5, pointRadius: 0 },
        { label: `B&H 回撤 (MDD ${fmtPct(currentRes.metrics.bhMdd, false)})`, data: chartIndices.map(i => currentRes.bhDdSeries[i]), borderColor: '#64748b', backgroundColor: 'rgba(100,116,139,0.12)', fill: true, borderWidth: 1.1, pointRadius: 0 }
      ]
    },
    options: {
      responsive: true, maintainAspectRatio: false,
      interaction: { mode: 'index', intersect: false },
      plugins: { legend: { labels: { color: '#cbd5e1' } } },
      scales: {
        x: { ticks: { color: '#94a3b8', maxTicksLimit: 8 }, grid: { color: 'rgba(37,54,89,0.4)' } },
        y: { max: 2, ticks: { color: '#94a3b8', callback: v => v + '%' }, grid: { color: 'rgba(37,54,89,0.4)' } }
      }
    }
  });
}

// =========================================================================
// 6. 交易紀錄表與下載 (功能三)
// =========================================================================
function setTableFilter(f, btn) {
  currentFilter = f;
  document.querySelectorAll('#filterPills .btn').forEach(b => b.classList.remove('active'));
  btn.classList.add('active');
  renderTable();
}

function sortTable(key) {
  if (currentSort.key === key) currentSort.asc = !currentSort.asc;
  else { currentSort.key = key; currentSort.asc = true; }
  renderTable();
}

function getFilteredTrades() {
  if (!currentRes) return [];
  const q = (document.getElementById('tableSearch').value || '').trim().toLowerCase();
  const list = currentRes.trades.filter(t => {
    if (currentFilter === 'long' && t.dir !== '多') return false;
    if (currentFilter === 'short' && t.dir !== '空') return false;
    if (currentFilter === 'win' && t.retPct <= 0) return false;
    if (currentFilter === 'loss' && t.retPct > 0) return false;
    if (q) {
      const hay = `${t.entryDate} ${t.exitDate} ${t.entryLabel} ${t.exitLabel} ${t.dir} ${t.regime}`.toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });
  const k = currentSort.key, mult = currentSort.asc ? 1 : -1;
  list.sort((a, b) => {
    const va = a[k] ?? -999999, vb = b[k] ?? -999999;
    return typeof va === 'string' ? va.localeCompare(vb) * mult : (va - vb) * mult;
  });
  return list;
}

function renderTable() {
  if (!currentRes) return;
  const openBanner = document.getElementById('openPosBanner');
  if (currentRes.openPos) {
    const op = currentRes.openPos;
    const icon = op.dir === '多' ? '🐂' : '🐻';
    openBanner.style.display = 'block';
    openBanner.innerHTML = `<strong>${icon} 期末尚有未平倉部位：</strong>${op.dir}單（${op.entryLabel}）｜進場 <b>${op.entryDate} @ ${op.entryPrice.toFixed(2)}</b> → 截至 <b>${op.lastDate} @ ${op.lastPrice.toFixed(2)}</b>，未實現報酬 <b>${fmtPct(op.unRet)}</b>（約 ${fmtNtd(op.unPnl)} 元）。`;
  } else {
    openBanner.style.display = 'none';
  }

  const list = getFilteredTrades();
  document.getElementById('tradeCountSpan').textContent = list.length;
  const tbody = document.getElementById('tradeTableBody');
  tbody.innerHTML = list.map(t => {
    const dirTag = t.dir === '多' ? '<span class="tag tag-long">🐂 多</span>' : '<span class="tag tag-short">🐻 空</span>';
    const retCls = t.retPct > 0 ? 'num-pos' : (t.retPct < 0 ? 'num-neg' : '');
    const thStr = t.theory2xPct === null ? '—' : fmtPct(t.theory2xPct);
    return `<tr onclick="jumpToTrade(${t.no})" title="點擊於 K 線圖定位第 #${t.no} 筆交易">
      <td>#${String(t.no).padStart(2, '0')}</td>
      <td>${dirTag}</td>
      <td>${t.regime}</td>
      <td>${t.entryDate}</td>
      <td>${t.entryPrice.toFixed(2)}</td>
      <td>${t.entryLabel}</td>
      <td>${t.exitDate}</td>
      <td>${t.exitPrice.toFixed(2)}</td>
      <td>${t.exitLabel}</td>
      <td>${t.holdBars}</td>
      <td class="${retCls}">${fmtPct(t.retPct)}</td>
      <td class="${retCls}">${fmtNtd(t.pnlNtd)}</td>
      <td>${thStr}</td>
      <td>${t.cumEq.toFixed(2)}</td>
    </tr>`;
  }).join('') || '<tr><td colspan="14" style="text-align:center;padding:20px;color:var(--muted);">此區間查無符合條件之交易紀錄</td></tr>';
}

function exportCSV() {
  if (!currentRes) return;
  const list = getFilteredTrades();
  const headers = ['序號','方向','模式','進場日','進場價','進場訊息','出場日','出場價','出場訊息','持有交易日','報酬率(%)','預估損益(元)','theory_2x(%)','大盤偏空','累積淨值'];
  const lines = [headers.join(',')];
  for (const t of list) {
    lines.push([
      t.no, t.dir, t.regime, t.entryDate, t.entryPrice.toFixed(4), `"${t.entryLabel}"`,
      t.exitDate, t.exitPrice.toFixed(4), `"${t.exitLabel}"`, t.holdBars,
      t.retPct.toFixed(4), Math.round(t.pnlNtd),
      t.theory2xPct === null ? '' : t.theory2xPct.toFixed(4),
      t.marketWeak ? 'TRUE' : 'FALSE', t.cumEq.toFixed(6)
    ].join(','));
  }
  const blob = new Blob(['\uFEFF' + lines.join('\n')], { type: 'text/csv;charset=utf-8;' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  const safeSym = currentRes.params.Symbol.replace(/[\\/:*?"<>|]/g, '_');
  a.download = `${safeSym}_交易紀錄_${currentRes.params.StartDate}_${currentRes.params.EndDate}.csv`;
  a.click();
}

function exportExcel() {
  if (!currentRes) return;
  const wb = XLSX.utils.book_new();

  // Sheet 1: 交易明細
  const tradeRows = currentRes.trades.map(t => ({
    '序號': t.no,
    '方向': t.dir,
    '模式': t.regime,
    '進場日': t.entryDate,
    '進場價': t.entryPrice,
    '進場訊息': t.entryLabel,
    '出場日': t.exitDate,
    '出場價': t.exitPrice,
    '出場訊息': t.exitLabel,
    '持有交易日': t.holdBars,
    '報酬率(%)': Number(t.retPct.toFixed(4)),
    '預估損益(元)': Math.round(t.pnlNtd),
    'theory_2x(%)': t.theory2xPct === null ? '' : Number(t.theory2xPct.toFixed(4)),
    '大盤偏空': t.marketWeak ? 'TRUE' : 'FALSE',
    '累積淨值': Number(t.cumEq.toFixed(6))
  }));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(tradeRows), '交易明細');

  // Sheet 2: 自選統計摘要
  const dict = getMetricCardData(currentRes);
  const statRows = METRIC_DEFS
    .filter(d => selectedMetrics.has(d.id))
    .map(d => ({ '統計指標': d.label, '數值': dict[d.id].val, '說明': dict[d.id].sub }));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(statRows), '統計數據摘要');

  // Sheet 3: 參數設定
  const p = currentRes.params;
  const paramRows = Object.entries(p).map(([k, v]) => ({ '參數名稱': k, '設定值': String(v) }));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(paramRows), '回測參數');

  const safeSym = p.Symbol.replace(/[\\/:*?"<>|]/g, '_');
  XLSX.writeFile(wb, `${safeSym}_策略B回測報表_${p.StartDate}_${p.EndDate}.xlsx`);
}

function setStrategyStatus(message, kind = '') {
  const el = document.getElementById('strategyImportStatus');
  el.textContent = message;
  el.className = `strategy-status ${kind}`.trim();
}

function renderDynamicStrategyParams(definition) {
  const grid = document.getElementById('dynamicParamGrid');
  grid.innerHTML = '';
  for (const def of definition.parameters) {
    const field = document.createElement('div');
    field.className = 'field';
    const label = document.createElement('label'); label.textContent = def.label;
    const varName = document.createElement('span'); varName.className = 'var-name'; varName.textContent = def.name;
    const input = document.createElement('input'); input.id = `custom-param-${def.name}`;
    if (def.type === 'boolean') {
      input.type = 'checkbox'; input.checked = Boolean(def.defaultValue);
    } else {
      input.type = 'number'; input.value = String(def.defaultValue);
      if (def.min !== undefined) input.min = String(def.min);
      if (def.max !== undefined) input.max = String(def.max);
      input.step = String(def.step || 0.01);
      input.addEventListener('change', () => { if (currentRes) runBacktestAndRender(); });
    }
    if (def.type === 'boolean') input.addEventListener('change', () => { if (currentRes) runBacktestAndRender(); });
    field.append(label,varName,input); grid.appendChild(field);
  }
}

function importStrategySource() {
  try {
    const definition = BacktestCore.parseStrategySource(document.getElementById('strategySourceInput').value);
    activeStrategyDefinition = definition;
    if (definition.engine === 'strategyB') {
      activeStrategyMode = 'strategyBImported';
      document.getElementById('btnExportXScript').disabled = false;
      document.getElementById('legacyParamPanel').classList.remove('hidden');
      document.getElementById('dynamicParamPanel').classList.add('hidden');
      const ids = {
        MA_Len:'p_MA_Len', Entry_Mult:'p_Entry_Mult', Exit_Mult:'p_Exit_Mult',
        StopLoss_Pct:'p_StopLoss_Pct', TP_Regime1:'p_TP_Regime1', SL_Regime1:'p_SL_Regime1',
        Cooldown_Days:'p_Cooldown_Days', OrderQty:'p_OrderQty'
      };
      for (const def of definition.parameters) {
        const id = ids[def.name];
        const el = id ? document.getElementById(id) : null;
        if (el) el.value = String(def.defaultValue);
      }
      setStrategyStatus(`已辨識 ${definition.name}。成功擷取 ${definition.parameters.length} 個 input 變數，並帶入 Strategy B 參數欄位。貼上的原始碼不會被直接執行。`, 'ok');
    } else if (definition.engine === 'strategyBRangeShort') {
      activeStrategyMode = 'strategyBRangeShortImported';
      document.getElementById('btnExportXScript').disabled = true;
      document.getElementById('legacyParamPanel').classList.add('hidden');
      document.getElementById('dynamicParamPanel').classList.remove('hidden');
      renderDynamicStrategyParams(definition);
      setStrategyStatus(`已辨識「${definition.name}」：${definition.parameters.length} 個 XScript input 變數已轉成可調參數。多單報酬落在下限～上限（含端點）才反手空；空單不設停損／停利，直到下一次多單訊號才翻多。注意：本版以每根 K 線的 Close 模擬觸發與成交；目前匯入器以交易日期整理資料，尚不能直接用分鐘／Tick 檔完成精確逐筆回測。若要還原盤中首次觸價，還需擴充時間戳匯入與逐筆撮合引擎。`, 'ok');
    } else {
      activeStrategyMode = 'custom';
      document.getElementById('btnExportXScript').disabled = true;
      document.getElementById('legacyParamPanel').classList.add('hidden');
      document.getElementById('dynamicParamPanel').classList.remove('hidden');
      renderDynamicStrategyParams(definition);
      setStrategyStatus(`已解析「${definition.name}」：${definition.parameters.length} 個可調參數、4 個進出場規則槽位。訊號以昨日收盤確認、今日開盤撮合；停損停利以當日 OHLC 檢查。`, 'ok');
    }
    if (ACTIVE_STOCK_BARS.length) runBacktestAndRender();
  } catch (error) {
    setStrategyStatus(`策略解析失敗：${error.message}`, 'error');
  }
}

function loadStrategyExample() {
  document.getElementById('strategySourceInput').value = `strategy: 雙均線交叉策略
input:
  Fast_Len(5, "短均線期數", 2, 60, 1),
  Slow_Len(20, "長均線期數", 3, 240, 1),
  StopLoss_Pct(8, "停損百分比（0=關閉）", 0, 50, 0.5),
  TakeProfit_Pct(0, "停利百分比（0=關閉）", 0, 100, 1),
  Cooldown_Days(0, "出場後冷卻日數", 0, 30, 1),
  OrderQty(1, "每次進場張數", 1, 1000, 1),
  Fee_Pct(0, "單邊交易成本（%）", 0, 1, 0.01);
rules:
  entry_long = CROSSOVER(SMA(close, Fast_Len), SMA(close, Slow_Len));
  exit_long = CROSSUNDER(SMA(close, Fast_Len), SMA(close, Slow_Len));
  entry_short = false;
  exit_short = false;`;
  importStrategySource();
}

function useBuiltInStrategyB() {
  activeStrategyMode = 'strategyB';
  activeStrategyDefinition = null;
  document.getElementById('btnExportXScript').disabled = false;
  document.getElementById('legacyParamPanel').classList.remove('hidden');
  document.getElementById('dynamicParamPanel').classList.add('hidden');
  setStrategyStatus('目前使用內建 Strategy B 回測引擎。');
  if (ACTIVE_STOCK_BARS.length) runBacktestAndRender();
}

// =========================================================================
// 7. 主流程驅動與 XScript 匯出
// =========================================================================
function runBacktestAndRender() {
  const sym = document.getElementById('selStock').value;
  if (!sym || !ACTIVE_STOCK_BARS.length || !window.BacktestCore) return;
  try {
    let params;
    if ((activeStrategyMode === 'custom' || activeStrategyMode === 'strategyBRangeShortImported') && activeStrategyDefinition) {
      params = getParams();
      for (const def of activeStrategyDefinition.parameters) {
        const el = document.getElementById(`custom-param-${def.name}`);
        if (!el) continue;
        if (def.type === 'boolean') params[def.name] = el.checked;
        else {
          const value = Number(el.value);
          if (!Number.isFinite(value)) throw new Error(`參數 ${def.name} 必須是有效數字`);
          if (def.min !== undefined && value < def.min) throw new Error(`參數 ${def.name} 不可小於 ${def.min}`);
          if (def.max !== undefined && value > def.max) throw new Error(`參數 ${def.name} 不可大於 ${def.max}`);
          params[def.name] = value;
        }
      }
      if (activeStrategyMode === 'strategyBRangeShortImported') {
        currentRes = BacktestCore.runStrategyBRangeShort(ACTIVE_STOCK_BARS, params);
      } else {
        currentRes = BacktestCore.runCustomStrategy(ACTIVE_STOCK_BARS, params, activeStrategyDefinition);
      }
      currentRes.params.StrategyName = activeStrategyDefinition.name;
    } else {
      params = getParams();
      currentRes = BacktestCore.runStrategyB(ACTIVE_STOCK_BARS, params, TSE_DATA);
      currentRes.params.StrategyName = activeStrategyMode === 'strategyBImported' ? '匯入 XScript Strategy B' : '內建 Strategy B';
    }
    document.getElementById('emptyNotice').classList.add('hidden');
    document.getElementById('resultsArea').classList.remove('hidden');
    renderKPIs(currentRes);
    resetKlineView();
    updateTopQuoteBar(currentRes.bars.length - 1);
    renderEqCharts();
    renderTable();
  } catch (error) {
    const status = document.getElementById('strategyImportStatus');
    status.textContent = `回測失敗：${error.message}`;
    status.className = 'strategy-status error';
    console.error(error);
  }
}

function openCodeModal() {
  if (activeStrategyMode === 'custom') {
    setStrategyStatus('XScript 匯出目前只支援 Strategy B；自訂策略請保留策略程式碼輸入框中的 DSL 原碼。', 'error');
    return;
  }
  const p = getParams();
  const code = `// =====================================================
// 策略 B：多單停損條件式反手空單 (日線 + 逐筆洗價版)
// 標的：${p.Symbol || '00631L'}
// =====================================================

input:
    MA_Len(${p.MA_Len}, "均線期數"),
    Entry_Mult(${p.Entry_Mult}, "強勢進場：前日均線乘數"),
    Exit_Mult(${p.Exit_Mult}, "強勢出場：前日均線乘數"),
    StopLoss_Pct(${p.StopLoss_Pct.toFixed(1)}, "強勢停損百分比 (%)"),

    TP_Regime1(${p.TP_Regime1.toFixed(1)}, "弱勢停利百分比 (%)"),
    SL_Regime1(${p.SL_Regime1.toFixed(1)}, "弱勢停損百分比 (%)"),

    Cooldown_Days(${p.Cooldown_Days}, "出場後冷卻交易日"),
    OrderQty(${p.OrderQty}, "每次進場張數");

var:
    ma5(0), ma10(0), ma240(0), ma_prev(0),
    stop_loss_price(0), take_profit_price(0), exit_price_ma(0),
    tse_close(0), market_ma20(0), market_weak(false),
    long_return(0), market_daily_return(0), short_filter(false),
    long_signal(false), long_signal_regime(0);

var: intrabarpersist last_exit_bar(-9999);
var: intrabarpersist entry_regime(0);
var: intrabarpersist prev_pos(0);
var: intrabarpersist last_market_date(0);
var: intrabarpersist theory_2x(1);

ma5 = Average(Close, 5);
ma10 = Average(Close, 10);
ma240 = Average(Close, 240);
ma_prev = Average(Close[1], MA_Len);

if prev_pos <> 0 and Position = 0 then begin
    last_exit_bar = CurrentBar;
    entry_regime = 0;
end;
prev_pos = Position;

tse_close = GetSymbolField("TSE.TW", "收盤價", "D");
market_ma20 = Average(tse_close, ${p.TseMA});

if Date <> last_market_date then begin
    if last_market_date <> 0 and tse_close[2] > 0 then begin
        market_daily_return = (tse_close[1] / tse_close[2]) - 1;
        theory_2x = theory_2x * (1 + 2 * market_daily_return);
    end;
    last_market_date = Date;
end;

market_weak =
    tse_close[1] < market_ma20[1]
    and market_ma20[1] < market_ma20[${1 + p.TseLag}];

long_signal = false;
long_signal_regime = 0;

if ma5[1] < ma240[1] then begin
    if ma5[1] > ma10[1] and ma5[2] <= ma10[2] then begin
        long_signal = true;
        long_signal_regime = 1;
    end;
end
else if ma5[1] >= ma240[1] then begin
    if Close >= (ma_prev * Entry_Mult) then begin
        long_signal = true;
        long_signal_regime = 2;
    end;
end;

if FilledAvgPrice > 0 then
    long_return = (Close / FilledAvgPrice) - 1
else
    long_return = 0;

short_filter =
    market_weak
    and (long_return - (theory_2x - 1)) > ${(p.MinRS / 100).toFixed(4)};

if Position > 0 then begin
    if entry_regime = 1 then begin
        take_profit_price = FilledAvgPrice * (1 + (TP_Regime1 / 100));
        stop_loss_price = FilledAvgPrice * (1 - (SL_Regime1 / 100));
        if Close >= take_profit_price then begin
            SetPosition(0, MARKET, label := "弱勢停利");
        end
        else if Close <= stop_loss_price then begin
            if short_filter then begin
                SetPosition(-OrderQty, MARKET, label := "弱勢停損反手空");
                entry_regime = 3;
            end
            else begin
                SetPosition(0, MARKET, label := "弱勢停損不反手");
            end;
        end;
    end
    else if entry_regime = 2 then begin
        stop_loss_price = FilledAvgPrice * (1 - (StopLoss_Pct / 100));
        exit_price_ma = ma_prev * Exit_Mult;
        if Close < FilledAvgPrice and Close <= stop_loss_price then begin
            if short_filter then begin
                SetPosition(-OrderQty, MARKET, label := "強勢停損反手空");
                entry_regime = 3;
            end
            else begin
                SetPosition(0, MARKET, label := "強勢停損不反手");
            end;
        end
        else if Close > FilledAvgPrice and Close <= exit_price_ma then begin
            SetPosition(0, MARKET, label := "強勢均線出場");
        end;
    end;
end;

if Position < 0 then begin
    if long_signal then begin
        if long_signal_regime = 1 then begin
            SetPosition(OrderQty, MARKET, label := "空轉多_弱勢訊號");
            entry_regime = 1;
            theory_2x = 1;
        end
        else if long_signal_regime = 2 then begin
            SetPosition(OrderQty, MARKET, label := "空轉多_強勢訊號");
            entry_regime = 2;
            theory_2x = 1;
        end;
    end;
end;

if Position = 0 and (CurrentBar - last_exit_bar) > Cooldown_Days then begin
    if long_signal then begin
        if long_signal_regime = 1 then begin
            SetPosition(OrderQty, MARKET, label := "弱勢多單進場");
            entry_regime = 1;
            theory_2x = 1;
        end
        else if long_signal_regime = 2 then begin
            SetPosition(OrderQty, MARKET, label := "強勢多單進場");
            entry_regime = 2;
            theory_2x = 1;
        end;
    end;
end;`;
  document.getElementById('xscriptOutput').textContent = code;
  document.getElementById('codeModal').classList.add('open');
}

function closeCodeModal() { document.getElementById('codeModal').classList.remove('open'); }
function copyXScript() {
  navigator.clipboard.writeText(document.getElementById('xscriptOutput').textContent)
    .then(() => alert('已複製 XScript 程式碼至剪貼簿！'));
}

// =========================================================================
// 8. 拖曳與檔案事件初始化
// =========================================================================
function wireDropzone(zoneId, inputId, handler) {
  const zone = document.getElementById(zoneId);
  const input = document.getElementById(inputId);
  input.addEventListener('change', (e) => {
    if (e.target.files && e.target.files.length) handler(e.target.files);
  });
  zone.addEventListener('dragover', (e) => { e.preventDefault(); zone.classList.add('dragover'); });
  zone.addEventListener('dragleave', () => zone.classList.remove('dragover'));
  zone.addEventListener('drop', (e) => {
    e.preventDefault();
    zone.classList.remove('dragover');
    if (e.dataTransfer.files && e.dataTransfer.files.length) handler(e.dataTransfer.files);
  });
}

window.addEventListener('DOMContentLoaded', () => {
  buildMetricPicker();
  bindKlineEvents();
  wireDropzone('dropStock', 'inputStockFiles', (files) => parseStockFiles(files));
  wireDropzone('dropIndex', 'inputIndexFile', (files) => parseIndexFile(files[0]));
  try { initDataWorker(); restoreSavedData(); }
  catch (error) { document.getElementById('uploadMsg').textContent = error.message; }
});
</script>
</body>
</html>
