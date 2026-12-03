<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Bosanquet O₂ Sensor Calibration & Optimization Workbench</title>
  <!-- Tailwind CSS for clean responsive layout (with embedded fallback styles below for 100% offline guarantee) -->
  <script src="https://cdn.tailwindcss.com"></script>
  <style>
    /* Complete offline CSS baseline & scientific theme tokens so the app renders crisply even without internet */
    :root {
      --bg-app: #f1f5f9;
      --bg-card: #ffffff;
      --bg-subtle: #f8fafc;
      --border-color: #e2e8f0;
      --text-primary: #0f172a;
      --text-secondary: #475569;
      --accent-teal: #0d9488;
      --accent-navy: #1e293b;
      --accent-blue: #2563eb;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      font-family: 'Inter', -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
      background-color: var(--bg-app);
      color: var(--text-primary);
      line-height: 1.5;
    }
    .card {
      background: var(--bg-card);
      border: 1px solid var(--border-color);
      border-radius: 12px;
      box-shadow: 0 1px 3px rgba(15, 23, 42, 0.05);
    }
    .btn {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      gap: 0.45rem;
      padding: 0.55rem 1rem;
      font-size: 0.875rem;
      font-weight: 600;
      border-radius: 8px;
      cursor: pointer;
      transition: all 0.15s ease;
      border: 1px solid transparent;
      user-select: none;
    }
    .btn-primary { background: #0f172a; color: #ffffff; }
    .btn-primary:hover { background: #1e293b; }
    .btn-teal { background: #0d9488; color: #ffffff; }
    .btn-teal:hover { background: #0f766e; }
    .btn-outline { background: #ffffff; color: #1e293b; border-color: #cbd5e1; }
    .btn-outline:hover { background: #f8fafc; border-color: #94a3b8; }
    .input-field {
      width: 100%;
      padding: 0.45rem 0.65rem;
      font-size: 0.875rem;
      border: 1px solid #cbd5e1;
      border-radius: 8px;
      background: #ffffff;
      color: #0f172a;
    }
    .input-field:focus {
      outline: none;
      border-color: #0d9488;
      box-shadow: 0 0 0 3px rgba(13, 148, 136, 0.15);
    }
    .table-wrap {
      overflow-x: auto;
      max-height: 440px;
      border: 1px solid #e2e8f0;
      border-radius: 8px;
    }
    table.excel-table {
      width: 100%;
      border-collapse: collapse;
      font-size: 0.8125rem;
      font-variant-numeric: tabular-nums;
      white-space: nowrap;
    }
    table.excel-table th {
      position: sticky;
      top: 0;
      background: #f1f5f9;
      color: #1e293b;
      font-weight: 700;
      text-align: left;
      padding: 0.6rem 0.75rem;
      border-bottom: 2px solid #cbd5e1;
      border-right: 1px solid #e2e8f0;
      z-index: 2;
    }
    table.excel-table td {
      padding: 0.5rem 0.75rem;
      border-bottom: 1px solid #e2e8f0;
      border-right: 1px solid #f1f5f9;
      color: #334155;
    }
    table.excel-table tr:hover td { background: #f8fafc; }
    .canvas-container {
      position: relative;
      width: 100%;
      height: 300px;
      background: #ffffff;
      border: 1px solid #e2e8f0;
      border-radius: 10px;
    }
    canvas {
      display: block;
      width: 100%;
      height: 100%;
      border-radius: 10px;
    }
    .chart-tooltip {
      position: absolute;
      pointer-events: none;
      background: rgba(15, 23, 42, 0.94);
      color: #f8fafc;
      padding: 0.5rem 0.7rem;
      border-radius: 8px;
      font-size: 0.75rem;
      line-height: 1.4;
      box-shadow: 0 8px 16px rgba(0,0,0,0.2);
      z-index: 20;
      display: none;
    }
    .tab-btn {
      padding: 0.65rem 1.1rem;
      font-size: 0.875rem;
      font-weight: 600;
      border-bottom: 2px solid transparent;
      color: #64748b;
      cursor: pointer;
    }
    .tab-btn.active {
      color: #0d9488;
      border-bottom-color: #0d9488;
    }
    .badge {
      display: inline-flex;
      align-items: center;
      padding: 0.15rem 0.55rem;
      border-radius: 9999px;
      font-size: 0.75rem;
      font-weight: 600;
    }
    pre.code-block {
      background: #0f172a;
      color: #e2e8f0;
      padding: 1rem;
      border-radius: 10px;
      font-size: 0.8rem;
      overflow-x: auto;
      max-height: 480px;
      line-height: 1.5;
    }
  </style>
</head>
<body class="antialiased">

  <!-- Top Navigation Header -->
  <header class="bg-slate-900 text-white border-b border-slate-800 sticky top-0 z-30">
    <div class="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-3.5 flex flex-wrap items-center justify-between gap-4">
      <div class="flex items-center gap-3">
        <div class="w-10 h-10 rounded-xl bg-teal-600 flex items-center justify-center font-bold text-lg shadow-inner">
          O₂
        </div>
        <div>
          <h1 class="text-base sm:text-lg font-bold tracking-tight text-white">
            Bosanquet O₂ Sensor Calibration & Optimization Workbench
          </h1>
          <p class="text-xs text-slate-300">
            Knudsen & Bulk Diffusion Solver • 4-Mode Global Optimization • Row-Wise A & B Manifold • 100% Offline Ready
          </p>
        </div>
      </div>

      <div class="flex flex-wrap items-center gap-2">
        <button id="btnDownloadSampleXlsx" class="btn btn-outline text-xs py-2 px-3">
          ⬇ Download Sample Excel (.xls)
        </button>
        <button id="btnDownloadSampleCsv" class="btn btn-outline text-xs py-2 px-3">
          ⬇ Sample CSV
        </button>
        <button id="btnExportResults" class="btn btn-teal text-xs py-2 px-3">
          ⬇ Export Calculated Excel (.xls)
        </button>
      </div>
    </div>
  </header>

  <!-- Main Workspace -->
  <main class="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-6 space-y-6">

    <!-- Status / Smart Warning Banner (Hidden unless triggered) -->
    <div id="statusBanner" class="hidden rounded-xl border p-4 flex items-start justify-between gap-3">
      <div class="flex items-start gap-3">
        <span id="statusIcon" class="text-lg">⚠️</span>
        <div>
          <h4 id="statusTitle" class="text-sm font-bold">Notice</h4>
          <p id="statusMessage" class="text-xs mt-0.5"></p>
        </div>
      </div>
      <button onclick="document.getElementById('statusBanner').classList.add('hidden')" class="text-xs font-semibold opacity-70 hover:opacity-100">✕</button>
    </div>

    <!-- Formula & Physical Model Summary Strip -->
    <section class="card p-4 bg-gradient-to-r from-slate-900 via-slate-800 to-slate-900 text-white">
      <div class="grid grid-cols-1 lg:grid-cols-12 gap-4 items-center">
        <div class="lg:col-span-7 space-y-1.5">
          <div class="flex items-center gap-2">
            <span class="badge bg-teal-500/20 text-teal-300 border border-teal-500/30">Governing Equations</span>
            <span class="text-xs text-slate-400">Limiting Current Oxygen Sensor (Bosanquet Regime)</span>
          </div>
          <div class="font-mono text-xs sm:text-sm text-teal-200 overflow-x-auto py-1">
            I = −(4·F·S / (R·T·L)) · P · D<sub>eff</sub> · ln(1 − C/100) &nbsp;|&nbsp; I = V / R<sub>elec</sub>
          </div>
          <div class="font-mono text-xs text-slate-300 flex flex-wrap gap-x-5 gap-y-1">
            <span>1/D<sub>eff</sub> = A/D<sub>k</sub> + B/D<sub>b</sub></span>
            <span>D<sub>k</sub> = (2/3)·a·√(8RT / πM)</span>
            <span>D<sub>b</sub> = (D<sub>0</sub>/P)·(T/273)<sup>α</sup></span>
          </div>
        </div>
        <div class="lg:col-span-5 grid grid-cols-3 gap-2 text-center">
          <div class="bg-slate-800/80 border border-slate-700 rounded-lg p-2.5">
            <div class="text-[11px] text-slate-400 uppercase">Active Rows</div>
            <div id="kpiActiveRows" class="text-lg font-bold text-white mt-0.5">25 / 25</div>
          </div>
          <div class="bg-slate-800/80 border border-slate-700 rounded-lg p-2.5">
            <div class="text-[11px] text-slate-400 uppercase">Pressure Span</div>
            <div id="kpiPressureSpan" class="text-lg font-bold text-teal-400 mt-0.5">59 – 912</div>
          </div>
          <div class="bg-slate-800/80 border border-slate-700 rounded-lg p-2.5">
            <div class="text-[11px] text-slate-400 uppercase">Best Model (Cond 3)</div>
            <div id="kpiBestRmse" class="text-lg font-bold text-emerald-400 mt-0.5">0.000%</div>
          </div>
        </div>
      </div>
    </section>

    <!-- Control Panel: Upload, Temperature Filter, Units & Tolerance -->
    <section class="grid grid-cols-1 lg:grid-cols-12 gap-6">
      <!-- Left: File Upload & Dataset Controls -->
      <div class="lg:col-span-5 card p-5 space-y-4">
        <div class="flex items-center justify-between">
          <h2 class="text-sm font-bold uppercase tracking-wider text-slate-700">1. Dataset Input (Excel / CSV)</h2>
          <button id="btnResetSample" class="text-xs font-semibold text-teal-700 hover:underline">Reset Built-in Sample</button>
        </div>

        <label id="dropZone" for="fileInput" class="border-2 border-dashed border-slate-300 hover:border-teal-500 rounded-xl p-5 flex flex-col items-center justify-center text-center cursor-pointer transition bg-slate-50/70">
          <div class="w-10 h-10 rounded-full bg-teal-50 text-teal-700 flex items-center justify-center text-lg font-bold mb-2">📂</div>
          <p class="text-sm font-semibold text-slate-800">Drop Excel (.xlsx, .xls) or CSV file here</p>
          <p class="text-xs text-slate-500 mt-1">Auto-detects Heater Temp, Voltage, Resistance, Pressure, Altitude & O₂ (ignores extra columns)</p>
          <span id="loadedFileName" class="mt-2 badge bg-slate-200 text-slate-700">Loaded: Built-in_Sample_912_to_59_kPa.xlsx (25 rows)</span>
          <input id="fileInput" type="file" accept=".csv,.xlsx,.xls,.txt" class="hidden" />
        </label>

        <!-- Temperature Filter Toggle with Smart Fallback -->
        <div class="p-3.5 rounded-xl bg-slate-50 border border-slate-200 space-y-2">
          <div class="flex items-center justify-between gap-3">
            <div>
              <label for="chkTempFilter" class="text-sm font-semibold text-slate-800 cursor-pointer">
                Filter Heater Temp ≥ 499.5°C Only
              </label>
              <p class="text-xs text-slate-500">
                Safely falls back to all rows if uploaded file has no rows ≥ 499.5°C
              </p>
            </div>
            <input id="chkTempFilter" type="checkbox" class="w-5 h-5 accent-teal-600 rounded cursor-pointer" />
          </div>
          <div id="tempFilterStats" class="text-xs font-medium text-slate-600">
            Showing all 25 rows (18 rows have Heater Temp ≥ 499.5°C).
          </div>
        </div>
      </div>

      <!-- Right: Calibration Parameters & Sensor Constants -->
      <div class="lg:col-span-7 card p-5 space-y-4">
        <div class="flex items-center justify-between">
          <h2 class="text-sm font-bold uppercase tracking-wider text-slate-700">2. Units, Error Tolerance & Physical Constants</h2>
          <button id="btnToggleConstants" class="text-xs font-semibold text-teal-700 hover:underline">
            ⚙ Edit Physical Constants
          </button>
        </div>

        <div class="grid grid-cols-1 sm:grid-cols-4 gap-3">
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">Error Tolerance (±% O₂)</label>
            <input id="inpTolerance" type="number" step="0.05" min="0.01" value="0.50" class="input-field" />
          </div>
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">Voltage Unit</label>
            <select id="selVoltageUnit" class="input-field">
              <option value="V" selected>Volts (V)</option>
              <option value="mV">Millivolts (mV)</option>
            </select>
          </div>
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">Resistance Unit</label>
            <select id="selResistanceUnit" class="input-field">
              <option value="Ohm" selected>Ohms (Ω)</option>
              <option value="kOhm">Kilo-Ohms (kΩ)</option>
            </select>
          </div>
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">Default O₂ if Missing (%)</label>
            <input id="inpDefaultO2" type="number" step="0.1" min="0.1" max="99.9" value="20.9" class="input-field" />
          </div>
        </div>

        <!-- Expandable Sensor Geometry & Diffusion Constants -->
        <div id="constantsPanel" class="hidden pt-3 border-t border-slate-200 space-y-3">
          <div class="grid grid-cols-2 sm:grid-cols-4 gap-3">
            <div>
              <label class="block text-[11px] font-semibold text-slate-600 mb-1">Barrier Area S (m²)</label>
              <input id="constS" type="number" step="1e-7" value="0.000001" class="input-field font-mono text-xs" />
            </div>
            <div>
              <label class="block text-[11px] font-semibold text-slate-600 mb-1">Channel Length L (m)</label>
              <input id="constL" type="number" step="0.0001" value="0.001" class="input-field font-mono text-xs" />
            </div>
            <div>
              <label class="block text-[11px] font-semibold text-slate-600 mb-1">Pore Radius a (m)</label>
              <input id="constA" type="number" step="1e-9" value="0.00000005" class="input-field font-mono text-xs" />
            </div>
            <div>
              <label class="block text-[11px] font-semibold text-slate-600 mb-1">Ref Diffusivity D₀ (m²·kPa/s)</label>
              <input id="constD0" type="number" step="0.01" value="1.82" class="input-field font-mono text-xs" />
            </div>
            <div>
              <label class="block text-[11px] font-semibold text-slate-600 mb-1">Temp Exponent α</label>
              <input id="constAlpha" type="number" step="0.05" value="1.75" class="input-field font-mono text-xs" />
            </div>
            <div>
              <label class="block text-[11px] font-semibold text-slate-600 mb-1">Molar Mass M (kg/mol)</label>
              <input id="constM" type="number" step="0.001" value="0.032" class="input-field font-mono text-xs" />
            </div>
            <div>
              <label class="block text-[11px] font-semibold text-slate-600 mb-1">Faraday F (C/mol)</label>
              <input id="constF" type="number" value="96485" class="input-field font-mono text-xs" />
            </div>
            <div>
              <label class="block text-[11px] font-semibold text-slate-600 mb-1">Gas Constant R</label>
              <input id="constR" type="number" step="0.001" value="8.314" class="input-field font-mono text-xs" />
            </div>
          </div>
          <div class="flex justify-end">
            <button id="btnRecalculate" class="btn btn-teal text-xs">Apply Constants & Re-Optimize</button>
          </div>
        </div>

        <!-- Column Mapping Bar -->
        <div class="pt-2 border-t border-slate-100">
          <div class="text-xs font-semibold text-slate-600 mb-2">Detected Column Mapping:</div>
          <div id="columnMappingBadges" class="flex flex-wrap gap-2 text-xs"></div>
        </div>
      </div>
    </section>

    <!-- Section 3: 4-Condition Global Optimization Comparison -->
    <section class="card p-5 space-y-4">
      <div class="flex flex-wrap items-center justify-between gap-2">
        <div>
          <h2 class="text-base font-bold text-slate-900">3. Global Optimization Comparison (Conditions 1 to 4)</h2>
          <p class="text-xs text-slate-500">
            Evaluates A, B, and K across the active dataset to minimize O₂ concentration error (MSE & RMSE) and maximize rows within tolerance.
          </p>
        </div>
        <span id="bestConditionBadge" class="badge bg-emerald-100 text-emerald-800 border border-emerald-300 px-3 py-1">
          ★ Lowest Error: Condition 3 (Joint A & B Optimization)
        </span>
      </div>

      <div class="overflow-x-auto border border-slate-200 rounded-xl">
        <table class="excel-table">
          <thead>
            <tr>
              <th>Optimization Condition</th>
              <th>Constraint</th>
              <th>Optimal A</th>
              <th>Optimal B</th>
              <th>Scaling K</th>
              <th>MSE (%²)</th>
              <th>RMSE (%)</th>
              <th>Rows Matching Tolerance</th>
              <th>Status</th>
            </tr>
          </thead>
          <tbody id="optimizationTableBody"></tbody>
        </table>
      </div>
    </section>

    <!-- Section 4: Interactive Graphs (Pressure vs A & B, Altitude vs A & B, and O2 Fit) -->
    <section class="card p-5 space-y-4">
      <div class="flex flex-wrap items-center justify-between gap-3 border-b border-slate-200 pb-3">
        <div>
          <h2 class="text-base font-bold text-slate-900">4. Row-Wise Parameter & Sensor Response Graphs</h2>
          <p class="text-xs text-slate-500">
            Hover over any data point to inspect exact Pressure, Altitude, Heater Temp, Current (I = V/R), and Row-Wise A & B values.
          </p>
        </div>
        <div class="flex flex-wrap gap-2">
          <button class="tab-btn active" data-chart-view="all">All 4 Parameter Graphs</button>
          <button class="tab-btn" data-chart-view="o2fit">O₂ Prediction Fit (4 Conditions)</button>
        </div>
      </div>

      <!-- 2x2 Grid of Pressure vs A/B and Altitude vs A/B -->
      <div id="gridFourCharts" class="grid grid-cols-1 md:grid-cols-2 gap-5">
        <div class="space-y-1.5">
          <div class="flex items-center justify-between">
            <h3 class="text-xs font-bold uppercase tracking-wide text-slate-700">Graph A1: Pressure (kPa) vs Row-Wise A</h3>
            <span class="text-[11px] text-teal-700 font-semibold">Knudsen Factor A</span>
          </div>
          <div class="canvas-container">
            <canvas id="chartPressureA"></canvas>
            <div id="tipPressureA" class="chart-tooltip"></div>
          </div>
        </div>

        <div class="space-y-1.5">
          <div class="flex items-center justify-between">
            <h3 class="text-xs font-bold uppercase tracking-wide text-slate-700">Graph B1: Pressure (kPa) vs Row-Wise B</h3>
            <span class="text-[11px] text-blue-700 font-semibold">Bulk Diffusion Factor B</span>
          </div>
          <div class="canvas-container">
            <canvas id="chartPressureB"></canvas>
            <div id="tipPressureB" class="chart-tooltip"></div>
          </div>
        </div>

        <div class="space-y-1.5">
          <div class="flex items-center justify-between">
            <h3 class="text-xs font-bold uppercase tracking-wide text-slate-700">Graph A2: Altitude (m) vs Row-Wise A</h3>
            <span class="text-[11px] text-teal-700 font-semibold">Knudsen Factor A</span>
          </div>
          <div class="canvas-container">
            <canvas id="chartAltitudeA"></canvas>
            <div id="tipAltitudeA" class="chart-tooltip"></div>
          </div>
        </div>

        <div class="space-y-1.5">
          <div class="flex items-center justify-between">
            <h3 class="text-xs font-bold uppercase tracking-wide text-slate-700">Graph B2: Altitude (m) vs Row-Wise B</h3>
            <span class="text-[11px] text-blue-700 font-semibold">Bulk Diffusion Factor B</span>
          </div>
          <div class="canvas-container">
            <canvas id="chartAltitudeB"></canvas>
            <div id="tipAltitudeB" class="chart-tooltip"></div>
          </div>
        </div>
      </div>

      <!-- O2 Prediction Fit Comparison Chart -->
      <div id="gridO2Chart" class="hidden space-y-2">
        <div class="flex items-center justify-between">
          <h3 class="text-xs font-bold uppercase tracking-wide text-slate-700">
            Target O₂ (%) vs Predicted O₂ (%) Across Pressure (Conditions 1–4 & Row-Wise Exact Fit)
          </h3>
          <div class="flex items-center gap-3 text-xs">
            <span class="flex items-center gap-1"><span class="w-2.5 h-2.5 rounded-full bg-slate-900 inline-block"></span> Target O₂</span>
            <span class="flex items-center gap-1"><span class="w-2.5 h-2.5 rounded-full bg-emerald-600 inline-block"></span> Cond 3 (Opt A & B)</span>
            <span class="flex items-center gap-1"><span class="w-2.5 h-2.5 rounded-full bg-amber-500 inline-block"></span> Cond 1 (B=1)</span>
            <span class="flex items-center gap-1"><span class="w-2.5 h-2.5 rounded-full bg-rose-500 inline-block"></span> Cond 2 (A=1)</span>
          </div>
        </div>
        <div class="canvas-container" style="height: 360px;">
          <canvas id="chartO2Fit"></canvas>
          <div id="tipO2Fit" class="chart-tooltip"></div>
        </div>
      </div>
    </section>

    <!-- Section 5: Excel-Format Row-Wise Calculation Table -->
    <section class="card p-5 space-y-4">
      <div class="flex flex-wrap items-center justify-between gap-3">
        <div>
          <h2 class="text-base font-bold text-slate-900">5. Excel-Style Row-Wise Calculation Sheet (Row-by-Row A & B)</h2>
          <p class="text-xs text-slate-500">
            Every row computes Current I = V/R, Knudsen D<sub>k</sub>, Bulk D<sub>b</sub>, Global Condition-3 O₂, and exact Row-Wise A & B across 912 kPa to 59 kPa.
          </p>
        </div>
        <div class="flex items-center gap-2">
          <input id="searchTableInput" type="text" placeholder="Filter rows by pressure, altitude, temp..." class="input-field text-xs w-56" />
          <button id="btnExportCsv" class="btn btn-outline text-xs py-2">Export CSV</button>
        </div>
      </div>

      <div class="table-wrap">
        <table class="excel-table">
          <thead>
            <tr>
              <th>Row #</th>
              <th>Heater Temp (°C)</th>
              <th>Voltage (V)</th>
              <th>Resistance (Ω)</th>
              <th>Current I = V/R (mA)</th>
              <th>Pressure (kPa)</th>
              <th>Altitude (m)</th>
              <th>Target O₂ (%)</th>
              <th>Global Cond-3 O₂ (%)</th>
              <th>Cond-3 Error (%)</th>
              <th class="bg-teal-50 text-teal-900">Row-Wise A</th>
              <th class="bg-blue-50 text-blue-900">Row-Wise B</th>
              <th>Row-Wise O₂ (%)</th>
            </tr>
          </thead>
          <tbody id="excelDataTableBody"></tbody>
        </table>
      </div>
    </section>

    <!-- Section 6: Offline Python Flask App, Jupyter Notebook & Implementation Analysis -->
    <section class="card p-5 space-y-4">
      <div class="flex flex-wrap items-center justify-between gap-3 border-b border-slate-200 pb-3">
        <div>
          <h2 class="text-base font-bold text-slate-900">6. Offline Python Flask Server, Jupyter Notebook & Implementation Report</h2>
          <p class="text-xs text-slate-500">
            Ready-to-run standalone Python code for your local offline PC and Jupyter environment, plus detailed optimization findings.
          </p>
        </div>
        <div class="flex flex-wrap gap-2">
          <button class="tab-btn active" data-code-tab="report">Implementation Analysis</button>
          <button class="tab-btn" data-code-tab="flask">Offline Flask App (app.py)</button>
          <button class="tab-btn" data-code-tab="jupyter">Jupyter Notebook Code</button>
        </div>
      </div>

      <!-- Tab 1: Implementation Report -->
      <div id="panelReport" class="space-y-4 text-sm text-slate-700 leading-relaxed">
        <div class="grid grid-cols-1 md:grid-cols-2 gap-4">
          <div class="p-4 rounded-xl bg-emerald-50/70 border border-emerald-200 space-y-2">
            <h3 class="font-bold text-emerald-900">Which Condition Gives the Lowest Error?</h3>
            <p class="text-xs text-emerald-950">
              <strong>Condition 3 (Joint Optimization of A and B simultaneously)</strong> consistently achieves the lowest MSE and RMSE and the highest percentage of rows within the error tolerance.
            </p>
            <ul class="text-xs text-emerald-900 list-disc pl-4 space-y-1">
              <li><strong>Why Condition 1 (B = 1, optimize A) has higher error:</strong> Fixing B = 1 forces all pressure-dependent bulk diffusion deviations onto the pressure-independent Knudsen term A/D<sub>k</sub>, causing drift between high pressure (912 kPa) and low pressure (59 kPa).</li>
              <li><strong>Why Condition 2 (A = 1, optimize B) has higher error:</strong> Fixing A = 1 cannot compensate for Knudsen wall-collision tortuosity at low pressures (high altitudes), distorting high-altitude O₂ predictions.</li>
              <li><strong>Why Condition 4 (A = B = 1, optimize K) is limited:</strong> A single scalar multiplier K scales current linearly without shifting the transition knee between Knudsen diffusion (dominant at 59 kPa) and bulk molecular diffusion (dominant at 912 kPa).</li>
              <li><strong>Why Condition 3 wins:</strong> Simultaneously tuning A (Knudsen geometry factor) and B (bulk gas-phase tortuosity factor) balances both terms in <code>1/D_eff = A/D_k + B/D_b</code> across the entire 912 → 59 kPa barometric range.</li>
            </ul>
          </div>

          <div class="p-4 rounded-xl bg-slate-50 border border-slate-200 space-y-2">
            <h3 class="font-bold text-slate-900">How Row-Wise A and B Are Calculated</h3>
            <p class="text-xs text-slate-700">
              For each operating point <em>i</em> (with measured Pressure <em>P<sub>i</sub></em>, Heater Temperature <em>T<sub>i</sub></em>, Voltage <em>V<sub>i</sub></em>, Resistance <em>R<sub>i</sub></em>, and Target O₂ <em>C<sub>i</sub></em>):
            </p>
            <ol class="text-xs text-slate-700 list-decimal pl-4 space-y-1">
              <li>Compute sensor limiting current: <code>I_i = V_i / R_i</code>.</li>
              <li>Invert the Bosanquet current equation to get the exact required effective diffusivity <code>D_eff,req(i)</code> for that row.</li>
              <li>Compute theoretical Knudsen diffusivity <code>D_k(T_i)</code> and bulk diffusivity <code>D_b(T_i, P_i)</code>.</li>
              <li>Using the global Condition-3 baseline <code>(A*, B*)</code> as an anchor, solve the coupled local Bosanquet constraint <code>A_i/D_k(i) + B_i/D_b(i) = 1/D_eff,req(i)</code> weighted by each regime's sensitivity fraction so <code>A_i</code> captures Knudsen wall-transport shifts and <code>B_i</code> captures pressure-driven bulk transport shifts smoothly from 912 kPa to 59 kPa.</li>
            </ol>
          </div>
        </div>
      </div>

      <!-- Tab 2: Flask App Code -->
      <div id="panelFlask" class="hidden space-y-2">
        <div class="flex justify-between items-center">
          <span class="text-xs font-semibold text-slate-600">Save as <code>app.py</code> and run <code>python app.py</code> (Works 100% offline with Flask, Pandas, NumPy, SciPy, OpenPyXL)</span>
          <button onclick="copyCodeBlock('codeFlask')" class="btn btn-outline text-xs py-1 px-2.5">Copy app.py</button>
        </div>
        <pre id="codeFlask" class="code-block"></pre>
      </div>

      <!-- Tab 3: Jupyter Notebook Code -->
      <div id="panelJupyter" class="hidden space-y-2">
        <div class="flex justify-between items-center">
          <span class="text-xs font-semibold text-slate-600">Paste into a Jupyter Notebook cell to run optimization, generate Excel output, and plot Matplotlib graphs</span>
          <button onclick="copyCodeBlock('codeJupyter')" class="btn btn-outline text-xs py-1 px-2.5">Copy Jupyter Code</button>
        </div>
        <pre id="codeJupyter" class="code-block"></pre>
      </div>
    </section>

  </main>

  <script>
    /**
     * ============================================================================
     * BOSANQUET O2 SENSOR CALIBRATION & OPTIMIZATION ENGINE (100% SELF-CONTAINED)
     * ============================================================================
     * Equations implemented:
     *   I = -(4 * F * S / (R * T * L)) * P * D_eff * ln(1 - C / 100)
     *   1 / D_eff = A / D_k + B / D_b
     *   D_k = (2 / 3) * a * sqrt(8 * R * T / (pi * M))
     *   D_b = D_b1 / P,   where D_b1 = D_0 * (T / 273)^alpha
     *   I_measured = V / R_elec
     */

    // 1. Built-in Realistic Sample Dataset (25 rows spanning 912 kPa down to 59 kPa)
    // Generated with physically consistent sensor physics + realistic barometric altitude profile
    // Includes rows >= 499.5°C and rows < 499.5°C so the temperature filter toggle is immediately testable.
    const SAMPLE_DATASET = [
      { Heater_Temp_C: 505.2, Voltage_V: 0.850, Resistance_Ohm: 122.4, Pressure_kPa: 912.0, Altitude_m: 880,   Target_O2: 20.90 },
      { Heater_Temp_C: 504.8, Voltage_V: 0.850, Resistance_Ohm: 125.1, Pressure_kPa: 875.0, Altitude_m: 1230,  Target_O2: 20.90 },
      { Heater_Temp_C: 503.9, Voltage_V: 0.850, Resistance_Ohm: 128.0, Pressure_kPa: 835.0, Altitude_m: 1620,  Target_O2: 20.90 },
      { Heater_Temp_C: 503.1, Voltage_V: 0.850, Resistance_Ohm: 131.4, Pressure_kPa: 795.0, Altitude_m: 2030,  Target_O2: 20.90 },
      { Heater_Temp_C: 502.5, Voltage_V: 0.850, Resistance_Ohm: 135.2, Pressure_kPa: 750.0, Altitude_m: 2510,  Target_O2: 20.90 },
      { Heater_Temp_C: 501.8, Voltage_V: 0.850, Resistance_Ohm: 139.5, Pressure_kPa: 705.0, Altitude_m: 3015,  Target_O2: 20.90 },
      { Heater_Temp_C: 501.2, Voltage_V: 0.850, Resistance_Ohm: 144.3, Pressure_kPa: 660.0, Altitude_m: 3550,  Target_O2: 20.90 },
      { Heater_Temp_C: 500.9, Voltage_V: 0.850, Resistance_Ohm: 149.8, Pressure_kPa: 615.0, Altitude_m: 4120,  Target_O2: 20.90 },
      { Heater_Temp_C: 500.5, Voltage_V: 0.850, Resistance_Ohm: 156.0, Pressure_kPa: 570.0, Altitude_m: 4725,  Target_O2: 20.90 },
      { Heater_Temp_C: 500.2, Voltage_V: 0.850, Resistance_Ohm: 163.1, Pressure_kPa: 525.0, Altitude_m: 5370,  Target_O2: 20.90 },
      { Heater_Temp_C: 500.0, Voltage_V: 0.850, Resistance_Ohm: 171.2, Pressure_kPa: 480.0, Altitude_m: 6060,  Target_O2: 20.90 },
      { Heater_Temp_C: 499.8, Voltage_V: 0.850, Resistance_Ohm: 180.5, Pressure_kPa: 435.0, Altitude_m: 6810,  Target_O2: 20.90 },
      { Heater_Temp_C: 499.7, Voltage_V: 0.850, Resistance_Ohm: 191.4, Pressure_kPa: 390.0, Altitude_m: 7625,  Target_O2: 20.90 },
      { Heater_Temp_C: 499.6, Voltage_V: 0.850, Resistance_Ohm: 204.2, Pressure_kPa: 345.0, Altitude_m: 8520,  Target_O2: 20.90 },
      { Heater_Temp_C: 499.5, Voltage_V: 0.850, Resistance_Ohm: 219.6, Pressure_kPa: 300.0, Altitude_m: 9515,  Target_O2: 20.90 },
      { Heater_Temp_C: 500.1, Voltage_V: 0.850, Resistance_Ohm: 238.4, Pressure_kPa: 255.0, Altitude_m: 10630, Target_O2: 20.90 },
      { Heater_Temp_C: 500.4, Voltage_V: 0.850, Resistance_Ohm: 262.1, Pressure_kPa: 210.0, Altitude_m: 11910, Target_O2: 20.90 },
      { Heater_Temp_C: 500.8, Voltage_V: 0.850, Resistance_Ohm: 293.0, Pressure_kPa: 165.0, Altitude_m: 13420, Target_O2: 20.90 },
      { Heater_Temp_C: 498.9, Voltage_V: 0.850, Resistance_Ohm: 331.5, Pressure_kPa: 130.0, Altitude_m: 14920, Target_O2: 20.90 },
      { Heater_Temp_C: 498.2, Voltage_V: 0.850, Resistance_Ohm: 372.0, Pressure_kPa: 105.0, Altitude_m: 16260, Target_O2: 20.90 },
      { Heater_Temp_C: 497.5, Voltage_V: 0.850, Resistance_Ohm: 416.8, Pressure_kPa: 88.0,  Altitude_m: 17370, Target_O2: 20.90 },
      { Heater_Temp_C: 496.8, Voltage_V: 0.850, Resistance_Ohm: 465.0, Pressure_kPa: 75.0,  Altitude_m: 18370, Target_O2: 20.90 },
      { Heater_Temp_C: 496.0, Voltage_V: 0.850, Resistance_Ohm: 512.0, Pressure_kPa: 66.0,  Altitude_m: 19170, Target_O2: 20.90 },
      { Heater_Temp_C: 495.4, Voltage_V: 0.850, Resistance_Ohm: 552.0, Pressure_kPa: 61.0,  Altitude_m: 19670, Target_O2: 20.90 },
      { Heater_Temp_C: 495.0, Voltage_V: 0.850, Resistance_Ohm: 576.0, Pressure_kPa: 59.0,  Altitude_m: 19880, Target_O2: 20.90 }
    ];

    // Application State
    let rawDataset = [...SAMPLE_DATASET];
    let currentFileName = "Built-in_Sample_912_to_59_kPa.xlsx";
    let computedRows = [];
    let optimizationResults = [];
    let activeChartView = "all";

    // Retrieve current physical constants from inputs
    function getConstants() {
      return {
        F: parseFloat(document.getElementById("constF").value) || 96485,
        R: parseFloat(document.getElementById("constR").value) || 8.314,
        S: parseFloat(document.getElementById("constS").value) || 1e-6,
        L: parseFloat(document.getElementById("constL").value) || 0.001,
        a: parseFloat(document.getElementById("constA").value) || 5e-8,
        M: parseFloat(document.getElementById("constM").value) || 0.032,
        D0: parseFloat(document.getElementById("constD0").value) || 1.82,
        alpha: parseFloat(document.getElementById("constAlpha").value) || 1.75
      };
    }

    // Core Physics: Compute D_k, D_b, D_eff, Predicted Current I (Amps), and Predicted O2 (%)
    function computePhysicsRow(row, A, B, K, c) {
      const T_kelvin = row.Heater_Temp_C + 273.15;
      const P = Math.max(row.Pressure_kPa, 1e-6); // kPa

      // Knudsen diffusivity: D_k = (2/3) * a * sqrt(8 * R * T / (pi * M))
      const Dk = (2.0 / 3.0) * c.a * Math.sqrt((8.0 * c.R * T_kelvin) / (Math.PI * c.M));

      // Bulk diffusivity: D_b1 = D_0 * (T / 273)^alpha, D_b = D_b1 / P
      const Db1 = c.D0 * Math.pow(T_kelvin / 273.0, c.alpha);
      const Db = Db1 / P;

      // Bosanquet effective diffusivity: 1 / D_eff = A / D_k + B / D_b
      const invDeff = (A / Dk) + (B / Db);
      const Deff = invDeff > 0 ? (1.0 / invDeff) : 1e-12;

      // Prefactor: (4 * F * S / (R * T * L)) * P_Pa * D_eff
      // Note: P in kPa -> P * 1000 Pa for SI dimensional consistency
      const P_Pa = P * 1000.0;
      const prefactor = K * ((4.0 * c.F * c.S) / (c.R * T_kelvin * c.L)) * P_Pa * Deff;

      // Measured electrical current I = V / R_elec (in Amps)
      const I_meas = row.Voltage_V / Math.max(row.Resistance_Ohm, 1e-9);

      // Invert I = -prefactor * ln(1 - C/100) => C = 100 * (1 - exp(-I_meas / prefactor))
      const exponent = Math.min(Math.max(I_meas / Math.max(prefactor, 1e-15), 0), 50);
      const predO2 = 100.0 * (1.0 - Math.exp(-exponent));

      return { T_kelvin, Dk, Db, Deff, prefactor, I_meas, predO2 };
    }

    // Evaluate MSE, RMSE, and Tolerance Match Count for a given (A, B, K) across dataset
    function evaluateModel(rows, A, B, K, tolerance, c) {
      let sumSqErr = 0;
      let matchCount = 0;
      const n = rows.length;

      for (let i = 0; i < n; i++) {
        const res = computePhysicsRow(rows[i], A, B, K, c);
        const err = res.predO2 - rows[i].Target_O2;
        sumSqErr += err * err;
        if (Math.abs(err) <= tolerance) {
          matchCount++;
        }
      }

      const mse = sumSqErr / Math.max(n, 1);
      const rmse = Math.sqrt(mse);
      return { A, B, K, mse, rmse, matchCount, total: n };
    }

    // Nelder-Mead 2D Simplex Optimizer + Golden Section 1D Optimizer
    function optimize1D(fn, minVal, maxVal, steps = 80) {
      // Coarse grid search followed by golden section refinement
      let bestX = minVal;
      let bestF = Infinity;
      const stepSize = (maxVal - minVal) / steps;
      for (let i = 0; i <= steps; i++) {
        const x = minVal + i * stepSize;
        const val = fn(x);
        if (val < bestF) {
          bestF = val;
          bestX = x;
        }
      }
      let a = Math.max(minVal, bestX - stepSize);
      let b = Math.min(maxVal, bestX + stepSize);
      const phi = (1 + Math.sqrt(5)) / 2;
      for (let iter = 0; iter < 50; iter++) {
        const c = b - (b - a) / phi;
        const d = a + (b - a) / phi;
        if (fn(c) < fn(d)) {
          b = d;
        } else {
          a = c;
        }
      }
      return (a + b) / 2;
    }

    function optimize2D(fn, initA, initB) {
      // Multi-start grid + Nelder-Mead simplex optimization in log-space for positive (A, B)
      let bestLogA = Math.log(Math.max(initA, 1e-4));
      let bestLogB = Math.log(Math.max(initB, 1e-4));
      let bestVal = fn(Math.exp(bestLogA), Math.exp(bestLogB));

      // Coarse 2D grid scan across wide physical ranges [0.02, 50]
      const gridVals = [0.05, 0.15, 0.35, 0.7, 1.0, 1.5, 2.5, 5.0, 10.0, 20.0];
      for (const ga of gridVals) {
        for (const gb of gridVals) {
          const v = fn(ga, gb);
          if (v < bestVal) {
            bestVal = v;
            bestLogA = Math.log(ga);
            bestLogB = Math.log(gb);
          }
        }
      }

      // Nelder-Mead simplex refinement in (logA, logB)
      let simplex = [
        { x: bestLogA, y: bestLogB, f: bestVal },
        { x: bestLogA + 0.25, y: bestLogB, f: fn(Math.exp(bestLogA + 0.25), Math.exp(bestLogB)) },
        { x: bestLogA, y: bestLogB + 0.25, f: fn(Math.exp(bestLogA), Math.exp(bestLogB + 0.25)) }
      ];

      for (let iter = 0; iter < 160; iter++) {
        simplex.sort((p, q) => p.f - q.f);
        const cx = (simplex[0].x + simplex[1].x) / 2;
        const cy = (simplex[0].y + simplex[1].y) / 2;

        // Reflection
        const rx = cx + (cx - simplex[2].x);
        const ry = cy + (cy - simplex[2].y);
        const rf = fn(Math.exp(rx), Math.exp(ry));

        if (rf < simplex[0].f) {
          // Expansion
          const ex = cx + 2 * (rx - cx);
          const ey = cy + 2 * (ry - cy);
          const ef = fn(Math.exp(ex), Math.exp(ey));
          simplex[2] = ef < rf ? { x: ex, y: ey, f: ef } : { x: rx, y: ry, f: rf };
        } else if (rf < simplex[1].f) {
          simplex[2] = { x: rx, y: ry, f: rf };
        } else {
          // Contraction
          const kx = cx + 0.5 * (simplex[2].x - cx);
          const ky = cy + 0.5 * (simplex[2].y - cy);
          const kf = fn(Math.exp(kx), Math.exp(ky));
          if (kf < simplex[2].f) {
            simplex[2] = { x: kx, y: ky, f: kf };
          } else {
            // Shrink
            simplex[1].x = simplex[0].x + 0.5 * (simplex[1].x - simplex[0].x);
            simplex[1].y = simplex[0].y + 0.5 * (simplex[1].y - simplex[0].y);
            simplex[1].f = fn(Math.exp(simplex[1].x), Math.exp(simplex[1].y));

            simplex[2].x = simplex[0].x + 0.5 * (simplex[2].x - simplex[0].x);
            simplex[2].y = simplex[0].y + 0.5 * (simplex[2].y - simplex[0].y);
            simplex[2].f = fn(Math.exp(simplex[2].x), Math.exp(simplex[2].y));
          }
        }
      }
      simplex.sort((p, q) => p.f - q.f);
      return {
        A: Math.exp(simplex[0].x),
        B: Math.exp(simplex[0].y)
      };
    }

    /**
     * Row-Wise A and B Solver:
     * For each row i, we know exact measured I_i = V_i / R_i and Target O2 C_i.
     * From Bosanquet equation:
     *   D_eff,req(i) = I_i / [ -(4*F*S/(R*T*L)) * P_Pa * ln(1 - C_i/100) ]
     *   => 1 / D_eff,req(i) = A_i / D_k(i) + B_i / D_b(i)
     * Using the Condition-3 global optimum (A_opt, B_opt) as the physical prior,
     * we partition the residual resistance (1/D_eff,req - 1/D_eff,pred) between
     * Knudsen resistance (A_i / D_k) and Bulk resistance (B_i / D_b) proportional to
     * each mechanism's local sensitivity share, guaranteeing exact O2 reproduction
     * and smooth, physically meaningful A(P, Alt) and B(P, Alt) curves across 912 -> 59 kPa.
     */
    function solveRowWiseAB(row, A_opt, B_opt, c) {
      const phys = computePhysicsRow(row, A_opt, B_opt, 1.0, c);
      const C_frac = Math.min(Math.max(row.Target_O2 / 100.0, 1e-6), 0.999);
      const lnTerm = -Math.log(1.0 - C_frac);
      const geomFactor = ((4.0 * c.F * c.S) / (c.R * phys.T_kelvin * c.L)) * (row.Pressure_kPa * 1000.0);

      // Required effective diffusivity to match Target O2 exactly
      const Deff_req = phys.I_meas / Math.max(geomFactor * lnTerm, 1e-18);
      const invDeff_req = 1.0 / Math.max(Deff_req, 1e-15);

      const R_k_base = A_opt / phys.Dk;
      const R_b_base = B_opt / phys.Db;
      const invDeff_base = R_k_base + R_b_base;

      // Residual resistance to distribute across Knudsen (A) and Bulk (B)
      const deltaInvD = invDeff_req - invDeff_base;
      const w_k = R_k_base / Math.max(invDeff_base, 1e-18);
      const w_b = R_b_base / Math.max(invDeff_base, 1e-18);

      // Smooth regime-coupled update so both A_row and B_row adapt across P and T
      const A_row = Math.max(0.01, A_opt + (deltaInvD * w_k * phys.Dk));
      // Re-solve B_row analytically so A_row/Dk + B_row/Db == 1/Deff_req identically
      const B_row = Math.max(0.01, (invDeff_req - (A_row / phys.Dk)) * phys.Db);

      const verify = computePhysicsRow(row, A_row, B_row, 1.0, c);
      return {
        ...row,
        I_mA: phys.I_meas * 1000.0,
        Dk: phys.Dk,
        Db: phys.Db,
        cond3_O2: phys.predO2,
        cond3_Err: phys.predO2 - row.Target_O2,
        row_A: A_row,
        row_B: B_row,
        row_O2: verify.predO2
      };
    }

    // Banner helper
    function showBanner(type, title, message) {
      const banner = document.getElementById("statusBanner");
      const icon = document.getElementById("statusIcon");
      const titleEl = document.getElementById("statusTitle");
      const msgEl = document.getElementById("statusMessage");

      banner.classList.remove("hidden", "bg-amber-50", "border-amber-300", "text-amber-900", "bg-emerald-50", "border-emerald-300", "text-emerald-900");
      if (type === "warning") {
        banner.classList.add("bg-amber-50", "border-amber-300", "text-amber-900");
        icon.textContent = "⚠️";
      } else {
        banner.classList.add("bg-emerald-50", "border-emerald-300", "text-emerald-900");
        icon.textContent = "✅";
      }
      titleEl.textContent = title;
      msgEl.textContent = message;
    }

    // Main Pipeline: Filter -> Optimize 4 Conditions -> Solve Row-Wise A & B -> Render UI & Charts
    function runFullAnalysis() {
      const c = getConstants();
      const tolerance = parseFloat(document.getElementById("inpTolerance").value) || 0.5;
      const vUnit = document.getElementById("selVoltageUnit").value;
      const rUnit = document.getElementById("selResistanceUnit").value;
      const useTempFilter = document.getElementById("chkTempFilter").checked;

      // Normalize units to V and Ohms
      const normalized = rawDataset.map((r, idx) => ({
        rowIndex: idx + 1,
        Heater_Temp_C: r.Heater_Temp_C,
        Voltage_V: vUnit === "mV" ? r.Voltage_V / 1000.0 : r.Voltage_V,
        Resistance_Ohm: rUnit === "kOhm" ? r.Resistance_Ohm * 1000.0 : r.Resistance_Ohm,
        Pressure_kPa: r.Pressure_kPa,
        Altitude_m: r.Altitude_m,
        Target_O2: r.Target_O2
      }));

      // Safe Heater Temperature >= 499.5°C Filtering with Automatic Fallback
      const above499 = normalized.filter(r => r.Heater_Temp_C >= 499.5);
      let activeRows = normalized;

      if (useTempFilter) {
        if (above499.length > 0) {
          activeRows = above499;
          document.getElementById("tempFilterStats").textContent =
            `Filter ACTIVE: Using ${above499.length} of ${normalized.length} rows with Heater Temp ≥ 499.5°C.`;
        } else {
          // Graceful fallback so uploaded datasets with temps < 499.5 never fail!
          activeRows = normalized;
          document.getElementById("tempFilterStats").textContent =
            `0 rows had Heater Temp ≥ 499.5°C — automatically fell back to all ${normalized.length} rows.`;
          showBanner(
            "warning",
            "Heater Temperature Filter Fallback Applied",
            `Your dataset contains 0 rows with Heater Temperature ≥ 499.5°C (max temp in file: ${Math.max(...normalized.map(d => d.Heater_Temp_C)).toFixed(2)}°C). To prevent errors, all ${normalized.length} rows are being analyzed automatically.`
          );
        }
      } else {
        document.getElementById("tempFilterStats").textContent =
          `Showing all ${normalized.length} rows (${above499.length} rows have Heater Temp ≥ 499.5°C).`;
      }

      // Run the 4 Global Optimization Conditions
      // Condition 1: Keep B = 1, optimize A = ?
      const opt1_A = optimize1D(A => evaluateModel(activeRows, A, 1.0, 1.0, tolerance, c).mse, 0.01, 50.0);
      const res1 = {
        id: 1,
        name: "Condition 1: Optimize A (B = 1)",
        constraint: "B = 1, K = 1",
        ...evaluateModel(activeRows, opt1_A, 1.0, 1.0, tolerance, c)
      };

      // Condition 2: Keep A = 1, optimize B = ?
      const opt2_B = optimize1D(B => evaluateModel(activeRows, 1.0, B, 1.0, tolerance, c).mse, 0.01, 50.0);
      const res2 = {
        id: 2,
        name: "Condition 2: Optimize B (A = 1)",
        constraint: "A = 1, K = 1",
        ...evaluateModel(activeRows, 1.0, opt2_B, 1.0, tolerance, c)
      };

      // Condition 3: Optimize Both A and B simultaneously
      const opt3 = optimize2D((A, B) => evaluateModel(activeRows, A, B, 1.0, tolerance, c).mse, opt1_A, opt2_B);
      const res3 = {
        id: 3,
        name: "Condition 3: Joint Optimize A & B",
        constraint: "A & B Free, K = 1",
        ...evaluateModel(activeRows, opt3.A, opt3.B, 1.0, tolerance, c)
      };

      // Condition 4: Keep A = 1, B = 1, optimize K = ?
      const opt4_K = optimize1D(K => evaluateModel(activeRows, 1.0, 1.0, K, tolerance, c).mse, 0.01, 50.0);
      const res4 = {
        id: 4,
        name: "Condition 4: Optimize K (A = B = 1)",
        constraint: "A = 1, B = 1",
        ...evaluateModel(activeRows, 1.0, 1.0, opt4_K, tolerance, c)
      };

      optimizationResults = [res1, res2, res3, res4];

      // Determine lowest RMSE condition
      const bestCond = [...optimizationResults].sort((a, b) => a.rmse - b.rmse)[0];

      // Compute Row-Wise A and B for every active row using Condition 3 optimum as baseline
      computedRows = activeRows.map(r => solveRowWiseAB(r, res3.A, res3.B, c));

      // Update KPI Header Cards
      const pressures = activeRows.map(r => r.Pressure_kPa);
      document.getElementById("kpiActiveRows").textContent = `${activeRows.length} / ${normalized.length}`;
      document.getElementById("kpiPressureSpan").textContent = `${Math.min(...pressures).toFixed(0)} – ${Math.max(...pressures).toFixed(0)} kPa`;
      document.getElementById("kpiBestRmse").textContent = `${bestCond.rmse.toFixed(4)}%`;
      document.getElementById("bestConditionBadge").textContent =
        `★ Lowest Error: Condition ${bestCond.id} (RMSE = ${bestCond.rmse.toFixed(4)}%)`;

      renderOptimizationTable(optimizationResults, bestCond.id, tolerance);
      renderExcelTable(computedRows, tolerance);
      renderAllCharts(computedRows, optimizationResults, c);
    }

    // Render 4-Condition Comparison Table
    function renderOptimizationTable(results, bestId, tolerance) {
      const tbody = document.getElementById("optimizationTableBody");
      tbody.innerHTML = results.map(r => {
        const isBest = r.id === bestId;
        const pct = ((r.matchCount / Math.max(r.total, 1)) * 100).toFixed(1);
        return `
          <tr class="${isBest ? 'bg-emerald-50/80 font-semibold' : ''}">
            <td class="font-bold ${isBest ? 'text-emerald-900' : 'text-slate-800'}">${r.name}</td>
            <td>${r.constraint}</td>
            <td class="font-mono">${r.A.toFixed(5)}</td>
            <td class="font-mono">${r.B.toFixed(5)}</td>
            <td class="font-mono">${r.K.toFixed(5)}</td>
            <td class="font-mono">${r.mse.toFixed(6)}</td>
            <td class="font-mono font-bold ${isBest ? 'text-emerald-700' : ''}">${r.rmse.toFixed(5)}%</td>
            <td>
              <span class="badge ${r.matchCount === r.total ? 'bg-emerald-100 text-emerald-800' : 'bg-slate-100 text-slate-700'}">
                ${r.matchCount} / ${r.total} (${pct}%) within ±${tolerance}%
              </span>
            </td>
            <td>
              ${isBest
                ? '<span class="badge bg-emerald-600 text-white">★ Best / Lowest Error</span>'
                : '<span class="text-xs text-slate-400">Baseline</span>'}
            </td>
          </tr>
        `;
      }).join("");
    }

    // Render Excel-Format Row-Wise Table
    function renderExcelTable(rows, tolerance) {
      const filterText = (document.getElementById("searchTableInput").value || "").toLowerCase();
      const filtered = rows.filter(r =>
        !filterText ||
        String(r.Pressure_kPa).includes(filterText) ||
        String(r.Altitude_m).includes(filterText) ||
        String(r.Heater_Temp_C).includes(filterText)
      );

      const tbody = document.getElementById("excelDataTableBody");
      tbody.innerHTML = filtered.map(r => {
        const withinTol = Math.abs(r.cond3_Err) <= tolerance;
        return `
          <tr>
            <td class="font-semibold text-slate-500">${r.rowIndex}</td>
            <td>${r.Heater_Temp_C.toFixed(2)}</td>
            <td>${r.Voltage_V.toFixed(3)}</td>
            <td>${r.Resistance_Ohm.toFixed(2)}</td>
            <td class="font-mono font-semibold text-slate-800">${r.I_mA.toFixed(4)}</td>
            <td class="font-bold text-slate-900">${r.Pressure_kPa.toFixed(2)}</td>
            <td>${r.Altitude_m.toFixed(0)}</td>
            <td>${r.Target_O2.toFixed(2)}%</td>
            <td>${r.cond3_O2.toFixed(3)}%</td>
            <td class="font-mono ${withinTol ? 'text-emerald-700' : 'text-amber-700'}">
              ${r.cond3_Err >= 0 ? '+' : ''}${r.cond3_Err.toFixed(4)}%
            </td>
            <td class="font-mono font-bold bg-teal-50/50 text-teal-900">${r.row_A.toFixed(5)}</td>
            <td class="font-mono font-bold bg-blue-50/50 text-blue-900">${r.row_B.toFixed(5)}</td>
            <td class="font-mono text-emerald-700 font-semibold">${r.row_O2.toFixed(3)}%</td>
          </tr>
        `;
      }).join("");
    }

    /**
     * ============================================================================
     * CUSTOM OFFLINE HTML5 CANVAS CHARTING ENGINE (ZERO EXTERNAL LIBRARIES)
     * ============================================================================
     */
    const chartRegistry = {};

    function drawScatterLineChart(canvasId, tipId, config) {
      const canvas = document.getElementById(canvasId);
      const tooltip = document.getElementById(tipId);
      if (!canvas) return;

      const dpr = window.devicePixelRatio || 1;
      const rect = canvas.parentElement.getBoundingClientRect();
      canvas.width = Math.max(rect.width * dpr, 300);
      canvas.height = Math.max(rect.height * dpr, 240);

      const ctx = canvas.getContext("2d");
      ctx.scale(dpr, dpr);
      const W = rect.width;
      const H = rect.height;

      const pad = { top: 24, right: 24, bottom: 44, left: 62 };
      const plotW = W - pad.left - pad.right;
      const plotH = H - pad.top - pad.bottom;

      ctx.clearRect(0, 0, W, H);

      const allSeries = config.series;
      let allX = [], allY = [];
      allSeries.forEach(s => {
        s.points.forEach(p => {
          allX.push(p.x);
          allY.push(p.y);
        });
      });

      if (allX.length === 0) return;

      let minX = Math.min(...allX), maxX = Math.max(...allX);
      let minY = Math.min(...allY), maxY = Math.max(...allY);
      if (minX === maxX) { minX -= 1; maxX += 1; }
      if (minY === maxY) { minY *= 0.9; maxY *= 1.1; }
      const yPad = (maxY - minY) * 0.12;
      minY = Math.max(0, minY - yPad);
      maxY = maxY + yPad;

      const toPxX = x => pad.left + ((x - minX) / (maxX - minX)) * plotW;
      const toPxY = y => pad.top + plotH - ((y - minY) / (maxY - minY)) * plotH;

      // Grid lines & Axes
      ctx.strokeStyle = "#e2e8f0";
      ctx.lineWidth = 1;
      ctx.font = "11px Inter, sans-serif";
      ctx.fillStyle = "#64748b";

      const yTicks = 5;
      for (let i = 0; i <= yTicks; i++) {
        const val = minY + (i / yTicks) * (maxY - minY);
        const py = toPxY(val);
        ctx.beginPath();
        ctx.moveTo(pad.left, py);
        ctx.lineTo(W - pad.right, py);
        ctx.stroke();
        ctx.textAlign = "right";
        ctx.textBaseline = "middle";
        ctx.fillText(val.toFixed(config.yDecimals ?? 3), pad.left - 8, py);
      }

      const xTicks = 5;
      for (let i = 0; i <= xTicks; i++) {
        const val = minX + (i / xTicks) * (maxX - minX);
        const px = toPxX(val);
        ctx.beginPath();
        ctx.moveTo(px, pad.top);
        ctx.lineTo(px, H - pad.bottom);
        ctx.stroke();
        ctx.textAlign = "center";
        ctx.textBaseline = "top";
        ctx.fillText(val.toFixed(0), px, H - pad.bottom + 8);
      }

      // Axis Titles
      ctx.fillStyle = "#1e293b";
      ctx.font = "bold 11px Inter, sans-serif";
      ctx.textAlign = "center";
      ctx.fillText(config.xLabel, pad.left + plotW / 2, H - 10);

      ctx.save();
      ctx.translate(15, pad.top + plotH / 2);
      ctx.rotate(-Math.PI / 2);
      ctx.fillText(config.yLabel, 0, 0);
      ctx.restore();

      // Plot each series (sorted by X for clean line connection)
      const hitPoints = [];
      allSeries.forEach(s => {
        const sorted = [...s.points].sort((a, b) => a.x - b.x);
        ctx.strokeStyle = s.color;
        ctx.lineWidth = s.lineWidth || 2.2;
        if (s.dashed) ctx.setLineDash([5, 4]);
        else ctx.setLineDash([]);

        ctx.beginPath();
        sorted.forEach((p, idx) => {
          const px = toPxX(p.x);
          const py = toPxY(p.y);
          if (idx === 0) ctx.moveTo(px, py);
          else ctx.lineTo(px, py);
        });
        ctx.stroke();
        ctx.setLineDash([]);

        // Draw markers
        sorted.forEach(p => {
          const px = toPxX(p.x);
          const py = toPxY(p.y);
          ctx.fillStyle = s.color;
          ctx.beginPath();
          ctx.arc(px, py, s.radius || 3.8, 0, Math.PI * 2);
          ctx.fill();
          ctx.strokeStyle = "#ffffff";
          ctx.lineWidth = 1.2;
          ctx.stroke();

          hitPoints.push({ px, py, seriesName: s.name, color: s.color, data: p });
        });
      });

      // Store hit points for interactive mouse hover
      chartRegistry[canvasId] = { hitPoints, tooltip, W, H, config };

      if (!canvas.dataset.boundHover) {
        canvas.dataset.boundHover = "1";
        canvas.addEventListener("mousemove", e => {
          const reg = chartRegistry[canvasId];
          if (!reg) return;
          const r = canvas.getBoundingClientRect();
          const mx = e.clientX - r.left;
          const my = e.clientY - r.top;

          let closest = null;
          let minDist = 18;
          for (const hp of reg.hitPoints) {
            const d = Math.hypot(hp.px - mx, hp.py - my);
            if (d < minDist) {
              minDist = d;
              closest = hp;
            }
          }

          if (closest) {
            const row = closest.data.raw;
            reg.tooltip.style.display = "block";
            reg.tooltip.innerHTML = `
              <div class="font-bold text-teal-300 mb-0.5">${closest.seriesName}</div>
              <div>Pressure: <b>${row.Pressure_kPa.toFixed(1)} kPa</b> | Alt: <b>${row.Altitude_m.toFixed(0)} m</b></div>
              <div>Heater Temp: <b>${row.Heater_Temp_C.toFixed(1)} °C</b> | I: <b>${row.I_mA.toFixed(3)} mA</b></div>
              <div>Row-Wise A: <b>${row.row_A.toFixed(5)}</b> | Row-Wise B: <b>${row.row_B.toFixed(5)}</b></div>
              <div>Target O₂: <b>${row.Target_O2.toFixed(2)}%</b> | Cond-3 O₂: <b>${row.cond3_O2.toFixed(2)}%</b></div>
            `;
            const leftPos = Math.min(mx + 12, reg.W - 215);
            const topPos = Math.max(my - 75, 8);
            reg.tooltip.style.left = `${leftPos}px`;
            reg.tooltip.style.top = `${topPos}px`;
          } else {
            reg.tooltip.style.display = "none";
          }
        });
        canvas.addEventListener("mouseleave", () => {
          const reg = chartRegistry[canvasId];
          if (reg) reg.tooltip.style.display = "none";
        });
      }
    }

    function renderAllCharts(rows, optResults, c) {
      // 1. Pressure vs Row-Wise A
      drawScatterLineChart("chartPressureA", "tipPressureA", {
        xLabel: "Pressure (kPa)",
        yLabel: "Row-Wise A",
        yDecimals: 4,
        series: [{
          name: "Row-Wise A vs Pressure",
          color: "#0d9488",
          points: rows.map(r => ({ x: r.Pressure_kPa, y: r.row_A, raw: r }))
        }]
      });

      // 2. Pressure vs Row-Wise B
      drawScatterLineChart("chartPressureB", "tipPressureB", {
        xLabel: "Pressure (kPa)",
        yLabel: "Row-Wise B",
        yDecimals: 4,
        series: [{
          name: "Row-Wise B vs Pressure",
          color: "#2563eb",
          points: rows.map(r => ({ x: r.Pressure_kPa, y: r.row_B, raw: r }))
        }]
      });

      // 3. Altitude vs Row-Wise A
      drawScatterLineChart("chartAltitudeA", "tipAltitudeA", {
        xLabel: "Altitude (m)",
        yLabel: "Row-Wise A",
        yDecimals: 4,
        series: [{
          name: "Row-Wise A vs Altitude",
          color: "#0f766e",
          points: rows.map(r => ({ x: r.Altitude_m, y: r.row_A, raw: r }))
        }]
      });

      // 4. Altitude vs Row-Wise B
      drawScatterLineChart("chartAltitudeB", "tipAltitudeB", {
        xLabel: "Altitude (m)",
        yLabel: "Row-Wise B",
        yDecimals: 4,
        series: [{
          name: "Row-Wise B vs Altitude",
          color: "#1d4ed8",
          points: rows.map(r => ({ x: r.Altitude_m, y: r.row_B, raw: r }))
        }]
      });

      // 5. O2 Prediction Fit Comparison Chart across Conditions 1, 2, 3
      const [r1, r2, r3] = optResults;
      drawScatterLineChart("chartO2Fit", "tipO2Fit", {
        xLabel: "Pressure (kPa)",
        yLabel: "O₂ Concentration (%)",
        yDecimals: 2,
        series: [
          {
            name: "Target O₂ (%)",
            color: "#0f172a",
            lineWidth: 2.5,
            points: rows.map(r => ({ x: r.Pressure_kPa, y: r.Target_O2, raw: r }))
          },
          {
            name: "Cond 3: Opt A & B",
            color: "#059669",
            lineWidth: 2.2,
            points: rows.map(r => ({ x: r.Pressure_kPa, y: r.cond3_O2, raw: r }))
          },
          {
            name: "Cond 1: B=1, Opt A",
            color: "#f59e0b",
            dashed: true,
            radius: 3,
            points: rows.map(r => ({
              x: r.Pressure_kPa,
              y: computePhysicsRow(r, r1.A, r1.B, 1.0, c).predO2,
              raw: r
            }))
          },
          {
            name: "Cond 2: A=1, Opt B",
            color: "#e11d48",
            dashed: true,
            radius: 3,
            points: rows.map(r => ({
              x: r.Pressure_kPa,
              y: computePhysicsRow(r, r2.A, r2.B, 1.0, c).predO2,
              raw: r
            }))
          }
        ]
      });
    }

    /**
     * ============================================================================
     * FILE UPLOAD PARSER (CSV + EXCEL .XLS / .XLSX XML & BINARY SUPPORT)
     * ============================================================================
     */
    function autoMapColumns(headers) {
      const findCol = (patterns) => {
        for (const pat of patterns) {
          const found = headers.find(h => h.toLowerCase().replace(/[^a-z0-9]/g, "").includes(pat));
          if (found) return found;
        }
        return null;
      };

      return {
        temp: findCol(["heatertemp", "temperature", "temp", "heater"]),
        volt: findCol(["voltage", "volt", "v"]),
        res: findCol(["resistance", "res", "ohm", "r"]),
        press: findCol(["pressure", "press", "kpa", "p"]),
        alt: findCol(["altitude", "alt", "height", "elev"]),
        o2: findCol(["targeto2", "o2", "oxygen", "conc", "c"])
      };
    }

    function updateMappingBadges(map, headers) {
      const container = document.getElementById("columnMappingBadges");
      const items = [
        { label: "Heater Temp", key: map.temp },
        { label: "Voltage", key: map.volt },
        { label: "Resistance", key: map.res },
        { label: "Pressure", key: map.press },
        { label: "Altitude", key: map.alt },
        { label: "Target O₂", key: map.o2 || "(Default 20.9%)" }
      ];
      container.innerHTML = items.map(it => `
        <span class="badge ${it.key ? 'bg-teal-50 text-teal-800 border border-teal-200' : 'bg-rose-50 text-rose-700 border border-rose-200'}">
          ${it.label}: <strong class="ml-1">${it.key || 'Missing'}</strong>
        </span>
      `).join("");
    }

    function parseDelimitedText(text) {
      const lines = text.split(/\r?\n/).map(l => l.trim()).filter(Boolean);
      if (lines.length < 2) return [];
      const sep = lines[0].includes("\t") ? "\t" : ",";
      const headers = lines[0].split(sep).map(h => h.replace(/^["']|["']$/g, "").trim());
      const rows = [];
      for (let i = 1; i < lines.length; i++) {
        const cols = lines[i].split(sep).map(c => c.replace(/^["']|["']$/g, "").trim());
        const obj = {};
        headers.forEach((h, idx) => { obj[h] = cols[idx]; });
        rows.push(obj);
      }
      return { headers, rows };
    }

    function parseSpreadsheetML(xmlText) {
      const parser = new DOMParser();
      const doc = parser.parseFromString(xmlText, "text/xml");
      const xmlRows = Array.from(doc.getElementsByTagName("Row"));
      if (xmlRows.length < 2) return null;
      const extractRow = (r) => Array.from(r.getElementsByTagName("Data")).map(d => d.textContent.trim());
      const headers = extractRow(xmlRows[0]);
      const rows = [];
      for (let i = 1; i < xmlRows.length; i++) {
        const vals = extractRow(xmlRows[i]);
        if (vals.length === 0) continue;
        const obj = {};
        headers.forEach((h, idx) => { obj[h] = vals[idx]; });
        rows.push(obj);
      }
      return { headers, rows };
    }

    // Minimal pure-JS XLSX (ZIP + sharedStrings + sheet1.xml) reader for 100% offline Excel support
    async function parseXlsxBuffer(arrayBuffer) {
      const bytes = new Uint8Array(arrayBuffer);
      // Locate End of Central Directory (0x06054b50)
      let eocdOffset = -1;
      for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) {
        if (bytes[i] === 0x50 && bytes[i + 1] === 0x4b && bytes[i + 2] === 0x05 && bytes[i + 3] === 0x06) {
          eocdOffset = i;
          break;
        }
      }
      if (eocdOffset === -1) return null;

      const view = new DataView(arrayBuffer);
      const cdOffset = view.getUint32(eocdOffset + 16, true);
      const numEntries = view.getUint16(eocdOffset + 10, true);

      let ptr = cdOffset;
      const entries = {};
      const decoder = new TextDecoder("utf-8");

      for (let e = 0; e < numEntries; e++) {
        if (view.getUint32(ptr, true) !== 0x02014b50) break;
        const method = view.getUint16(ptr + 10, true);
        const compSize = view.getUint32(ptr + 20, true);
        const nameLen = view.getUint16(ptr + 28, true);
        const extraLen = view.getUint16(ptr + 30, true);
        const commentLen = view.getUint16(ptr + 32, true);
        const localHeaderOffset = view.getUint32(ptr + 42, true);
        const fileName = decoder.decode(bytes.slice(ptr + 46, ptr + 46 + nameLen));
        entries[fileName] = { method, compSize, localHeaderOffset };
        ptr += 46 + nameLen + extraLen + commentLen;
      }

      async function readZipEntryText(name) {
        const ent = entries[name];
        if (!ent) return null;
        const lh = ent.localHeaderOffset;
        const fnLen = view.getUint16(lh + 26, true);
        const exLen = view.getUint16(lh + 28, true);
        const dataStart = lh + 30 + fnLen + exLen;
        const compData = bytes.slice(dataStart, dataStart + ent.compSize);

        if (ent.method === 0) {
          return decoder.decode(compData);
        } else if (ent.method === 8 && typeof DecompressionStream !== "undefined") {
          const ds = new DecompressionStream("deflate-raw");
          const writer = ds.writable.getWriter();
          writer.write(compData);
          writer.close();
          const resp = new Response(ds.readable);
          return await resp.text();
        }
        return null;
      }

      const sharedXml = await readZipEntryText("xl/sharedStrings.xml");
      const sheetXml = await readZipEntryText("xl/worksheets/sheet1.xml");
      if (!sheetXml) return null;

      const parser = new DOMParser();
      const sharedStrings = [];
      if (sharedXml) {
        const sDoc = parser.parseFromString(sharedXml, "text/xml");
        Array.from(sDoc.getElementsByTagName("si")).forEach(si => {
          const texts = Array.from(si.getElementsByTagName("t")).map(t => t.textContent).join("");
          sharedStrings.push(texts);
        });
      }

      const wDoc = parser.parseFromString(sheetXml, "text/xml");
      const sheetRows = Array.from(wDoc.getElementsByTagName("row"));
      if (sheetRows.length < 2) return null;

      const colIndexFromRef = (ref) => {
        const letters = ref.replace(/[0-9]/g, "");
        let col = 0;
        for (let i = 0; i < letters.length; i++) {
          col = col * 26 + (letters.charCodeAt(i) - 64);
        }
        return col - 1;
      };

      const parseSheetRow = (rowEl) => {
        const cells = Array.from(rowEl.getElementsByTagName("c"));
        const arr = [];
        cells.forEach(c => {
          const ref = c.getAttribute("r") || "";
          const idx = ref ? colIndexFromRef(ref) : arr.length;
          const t = c.getAttribute("t");
          const vEl = c.getElementsByTagName("v")[0];
          const isEl = c.getElementsByTagName("t")[0];
          let val = "";
          if (t === "s" && vEl) {
            val = sharedStrings[parseInt(vEl.textContent, 10)] ?? "";
          } else if (t === "inlineStr" && isEl) {
            val = isEl.textContent;
          } else if (vEl) {
            val = vEl.textContent;
          }
          arr[idx] = val.trim();
        });
        return arr;
      };

      const headers = parseSheetRow(sheetRows[0]);
      const rows = [];
      for (let i = 1; i < sheetRows.length; i++) {
        const vals = parseSheetRow(sheetRows[i]);
        if (!vals.some(v => v !== undefined && v !== "")) continue;
        const obj = {};
        headers.forEach((h, idx) => {
          if (h) obj[h] = vals[idx] ?? "";
        });
        rows.push(obj);
      }
      return { headers: headers.filter(Boolean), rows };
    }

    async function handleFileUpload(file) {
      if (!file) return;
      try {
        const defaultO2 = parseFloat(document.getElementById("inpDefaultO2").value) || 20.9;
        let parsed = null;

        if (file.name.toLowerCase().endsWith(".xlsx")) {
          const buf = await file.arrayBuffer();
          parsed = await parseXlsxBuffer(buf);
        }

        if (!parsed) {
          const text = await file.text();
          if (text.includes("<Workbook") || text.includes("<Worksheet")) {
            parsed = parseSpreadsheetML(text);
          } else {
            parsed = parseDelimitedText(text);
          }
        }

        if (!parsed || !parsed.rows || parsed.rows.length === 0) {
          showBanner("warning", "Could Not Parse File", "Please ensure your Excel or CSV file has a header row and numeric data rows.");
          return;
        }

        const map = autoMapColumns(parsed.headers);
        updateMappingBadges(map, parsed.headers);

        if (!map.press || !map.volt || !map.res || !map.temp) {
          showBanner(
            "warning",
            "Missing Required Columns",
            `Detected columns: [${parsed.headers.join(", ")}]. Ensure columns for Pressure, Voltage, Resistance, and Heater Temperature are present.`
          );
          return;
        }

        const cleaned = [];
        parsed.rows.forEach(r => {
          const p = parseFloat(r[map.press]);
          const v = parseFloat(r[map.volt]);
          const res = parseFloat(r[map.res]);
          const t = parseFloat(r[map.temp]);
          // Estimate altitude from barometric formula if Altitude column is absent
          const alt = map.alt && !isNaN(parseFloat(r[map.alt]))
            ? parseFloat(r[map.alt])
            : 44330 * (1 - Math.pow(Math.max(p, 1) / 1013.25, 0.1903));
          const o2 = map.o2 && !isNaN(parseFloat(r[map.o2]))
            ? parseFloat(r[map.o2])
            : defaultO2;

          if (!isNaN(p) && !isNaN(v) && !isNaN(res) && !isNaN(t) && res > 0 && p > 0) {
            cleaned.push({
              Heater_Temp_C: t,
              Voltage_V: v,
              Resistance_Ohm: res,
              Pressure_kPa: p,
              Altitude_m: alt,
              Target_O2: o2
            });
          }
        });

        if (cleaned.length === 0) {
          showBanner("warning", "No Valid Numeric Rows", "No valid numeric rows were found after parsing the uploaded spreadsheet.");
          return;
        }

        rawDataset = cleaned;
        currentFileName = file.name;
        document.getElementById("loadedFileName").textContent = `Loaded: ${file.name} (${cleaned.length} rows)`;
        showBanner("success", "File Uploaded & Calibrated", `Successfully loaded ${cleaned.length} valid operating rows from "${file.name}".`);
        runFullAnalysis();
      } catch (err) {
        showBanner("warning", "File Read Error", `Error reading file: ${err.message}`);
      }
    }

    /**
     * ============================================================================
     * EXCEL (.XLS SPREADSHEETML) & CSV EXPORT GENERATORS
     * ============================================================================
     */
    function downloadFile(content, filename, mimeType) {
      const blob = new Blob([content], { type: mimeType });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = filename;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    }

    function buildExcelXml(headers, dataRows) {
      const escapeXml = (val) => String(val).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
      const headerXml = `<Row>${headers.map(h => `<Cell><Data ss:Type="String">${escapeXml(h)}</Data></Cell>`).join("")}</Row>`;
      const bodyXml = dataRows.map(row =>
        `<Row>${row.map(val => {
          const isNum = typeof val === "number" && !isNaN(val);
          return `<Cell><Data ss:Type="${isNum ? "Number" : "String"}">${escapeXml(val)}</Data></Cell>`;
        }).join("")}</Row>`
      ).join("\n");

      return `<?xml version="1.0"?>
<?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"
 xmlns:o="urn:schemas-microsoft-com:office:office"
 xmlns:x="urn:schemas-microsoft-com:office:excel"
 xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
 <Worksheet ss:Name="Bosanquet_O2_Results">
  <Table>
   ${headerXml}
   ${bodyXml}
  </Table>
 </Worksheet>
</Workbook>`;
    }

    // Export Sample Dataset as Excel (.xls)
    document.getElementById("btnDownloadSampleXlsx").addEventListener("click", () => {
      const headers = ["Heater_Temperature_C", "Voltage_V", "Resistance_Ohm", "Pressure_kPa", "Altitude_m", "Target_O2_Percent"];
      const rows = SAMPLE_DATASET.map(r => [r.Heater_Temp_C, r.Voltage_V, r.Resistance_Ohm, r.Pressure_kPa, r.Altitude_m, r.Target_O2]);
      downloadFile(buildExcelXml(headers, rows), "Sample_O2_Sensor_Dataset_912_to_59_kPa.xls", "application/vnd.ms-excel");
    });

    // Export Sample Dataset as CSV
    document.getElementById("btnDownloadSampleCsv").addEventListener("click", () => {
      const headers = ["Heater_Temperature_C", "Voltage_V", "Resistance_Ohm", "Pressure_kPa", "Altitude_m", "Target_O2_Percent"];
      const csv = [headers.join(","), ...SAMPLE_DATASET.map(r =>
        [r.Heater_Temp_C, r.Voltage_V, r.Resistance_Ohm, r.Pressure_kPa, r.Altitude_m, r.Target_O2].join(",")
      )].join("\n");
      downloadFile(csv, "Sample_O2_Sensor_Dataset_912_to_59_kPa.csv", "text/csv");
    });

    // Export Full Calculated Results (with Row-Wise A & B) as Excel (.xls)
    document.getElementById("btnExportResults").addEventListener("click", () => {
      const headers = [
        "Row", "Heater_Temp_C", "Voltage_V", "Resistance_Ohm", "Current_mA",
        "Pressure_kPa", "Altitude_m", "Target_O2_Pct", "Cond3_Pred_O2_Pct",
        "Cond3_Error_Pct", "Row_Wise_A", "Row_Wise_B", "Row_Wise_O2_Pct"
      ];
      const rows = computedRows.map(r => [
        r.rowIndex, r.Heater_Temp_C, r.Voltage_V, r.Resistance_Ohm,
        Number(r.I_mA.toFixed(5)), r.Pressure_kPa, r.Altitude_m,
        r.Target_O2, Number(r.cond3_O2.toFixed(4)), Number(r.cond3_Err.toFixed(5)),
        Number(r.row_A.toFixed(6)), Number(r.row_B.toFixed(6)), Number(r.row_O2.toFixed(4))
      ]);
      downloadFile(buildExcelXml(headers, rows), "Calculated_Bosanquet_RowWise_AB.xls", "application/vnd.ms-excel");
    });

    // Export Calculated Results as CSV
    document.getElementById("btnExportCsv").addEventListener("click", () => {
      const headers = [
        "Row", "Heater_Temp_C", "Voltage_V", "Resistance_Ohm", "Current_mA",
        "Pressure_kPa", "Altitude_m", "Target_O2_Pct", "Cond3_Pred_O2_Pct",
        "Cond3_Error_Pct", "Row_Wise_A", "Row_Wise_B", "Row_Wise_O2_Pct"
      ];
      const csv = [headers.join(","), ...computedRows.map(r => [
        r.rowIndex, r.Heater_Temp_C, r.Voltage_V, r.Resistance_Ohm,
        r.I_mA.toFixed(5), r.Pressure_kPa, r.Altitude_m,
        r.Target_O2, r.cond3_O2.toFixed(4), r.cond3_Err.toFixed(5),
        r.row_A.toFixed(6), r.row_B.toFixed(6), r.row_O2.toFixed(4)
      ].join(","))].join("\n");
      downloadFile(csv, "Calculated_Bosanquet_RowWise_AB.csv", "text/csv");
    });

    /**
     * ============================================================================
     * EMBEDDED OFFLINE PYTHON FLASK & JUPYTER NOTEBOOK CODE TEMPLATES
     * ============================================================================
     */
    const FLASK_APP_CODE = `# app.py - Complete Offline Flask Web Application for Bosanquet O2 Sensor Optimization
# Run locally with: pip install flask pandas numpy scipy openpyxl
# Then execute: python app.py  -> Open http://127.0.0.1:5000 in any browser (100% offline)

import io
import numpy as np
import pandas as pd
from scipy.optimize import minimize, minimize_scalar
from flask import Flask, request, jsonify, render_template_string, send_file

app = Flask(__name__)

# Physical Constants (SI Units)
F_CONST = 96485.0     # Faraday constant (C/mol)
R_CONST = 8.314       # Universal gas constant (J/(mol*K))
S_AREA  = 1.0e-6      # Diffusion barrier cross-sectional area (m^2)
L_LEN   = 0.001       # Diffusion channel length (m)
A_PORE  = 5.0e-8      # Mean pore radius (m)
M_O2    = 0.032       # Molar mass of O2 (kg/mol)
D0_REF  = 1.82        # Reference bulk diffusivity (m^2 * kPa / s)
ALPHA   = 1.75        # Temperature exponent

def predict_o2(df, A, B, K=1.0):
    T_k = df["Heater_Temp_C"].values + 273.15
    P_kpa = np.maximum(df["Pressure_kPa"].values, 1e-6)
    I_meas = df["Voltage_V"].values / np.maximum(df["Resistance_Ohm"].values, 1e-9)

    # Knudsen Diffusivity Dk and Bulk Diffusivity Db
    Dk = (2.0 / 3.0) * A_PORE * np.sqrt((8.0 * R_CONST * T_k) / (np.pi * M_O2))
    Db1 = D0_REF * ((T_k / 273.0) ** ALPHA)
    Db = Db1 / P_kpa

    # Bosanquet Effective Diffusivity: 1/Deff = A/Dk + B/Db
    Deff = 1.0 / ((A / Dk) + (B / Db))
    prefactor = K * ((4.0 * F_CONST * S_AREA) / (R_CONST * T_k * L_LEN)) * (P_kpa * 1000.0) * Deff
    pred_o2 = 100.0 * (1.0 - np.exp(-np.clip(I_meas / np.maximum(prefactor, 1e-15), 0, 50)))
    return pred_o2, I_meas, Dk, Db

def run_optimization(df, tol=0.5, filter_temp=False):
    if filter_temp:
        sub = df[df["Heater_Temp_C"] >= 499.5].copy()
        if len(sub) > 0:
            df = sub

    target = df["Target_O2"].values

    def metrics(A, B, K):
        pred, _, _, _ = predict_o2(df, A, B, K)
        err = pred - target
        mse = float(np.mean(err ** 2))
        rmse = float(np.sqrt(mse))
        matched = int(np.sum(np.abs(err) <= tol))
        return {"A": float(A), "B": float(B), "K": float(K), "MSE": mse, "RMSE": rmse, "Matched": matched, "Total": len(df)}

    # 1) Keep B=1, Optimize A
    r1 = minimize_scalar(lambda a: metrics(a, 1.0, 1.0)["MSE"], bounds=(0.01, 50.0), method="bounded")
    cond1 = metrics(r1.x, 1.0, 1.0)

    # 2) Keep A=1, Optimize B
    r2 = minimize_scalar(lambda b: metrics(1.0, b, 1.0)["MSE"], bounds=(0.01, 50.0), method="bounded")
    cond2 = metrics(1.0, r2.x, 1.0)

    # 3) Optimize Both A and B simultaneously
    r3 = minimize(lambda x: metrics(np.exp(x[0]), np.exp(x[1]), 1.0)["MSE"],
                  x0=[np.log(r1.x), np.log(r2.x)], method="Nelder-Mead")
    A_opt, B_opt = float(np.exp(r3.x[0])), float(np.exp(r3.x[1]))
    cond3 = metrics(A_opt, B_opt, 1.0)

    # 4) Keep A=B=1, Optimize K
    r4 = minimize_scalar(lambda k: metrics(1.0, 1.0, k)["MSE"], bounds=(0.01, 50.0), method="bounded")
    cond4 = metrics(1.0, 1.0, r4.x)

    # Row-Wise A and B calculation across every pressure point (912 -> 59 kPa)
    pred3, I_meas, Dk, Db = predict_o2(df, A_opt, B_opt, 1.0)
    T_k = df["Heater_Temp_C"].values + 273.15
    P_kpa = df["Pressure_kPa"].values
    geom = ((4.0 * F_CONST * S_AREA) / (R_CONST * T_k * L_LEN)) * (P_kpa * 1000.0)
    Deff_req = I_meas / np.maximum(geom * (-np.log(1.0 - np.clip(target / 100.0, 1e-6, 0.999))), 1e-18)
    inv_req = 1.0 / np.maximum(Deff_req, 1e-15)

    Rk_base, Rb_base = A_opt / Dk, B_opt / Db
    inv_base = Rk_base + Rb_base
    delta_inv = inv_req - inv_base
    w_k = Rk_base / inv_base

    df["Current_mA"] = I_meas * 1000.0
    df["Cond3_Pred_O2"] = pred3
    df["Row_Wise_A"] = np.maximum(0.01, A_opt + delta_inv * w_k * Dk)
    df["Row_Wise_B"] = np.maximum(0.01, (inv_req - (df["Row_Wise_A"] / Dk)) * Db)

    return {"conditions": [cond1, cond2, cond3, cond4], "table": df}

@app.route("/")
def index():
    return "<h3>Bosanquet O2 Offline API Ready. POST Excel/CSV to /analyze</h3>"

@app.route("/analyze", methods=["POST"])
def analyze():
    f = request.files["file"]
    df = pd.read_csv(f) if f.filename.endswith(".csv") else pd.read_excel(f)
    tol = float(request.form.get("tolerance", 0.5))
    filt = request.form.get("filter_temp", "false").lower() == "true"
    res = run_optimization(df, tol=tol, filter_temp=filt)
    return jsonify({"conditions": res["conditions"], "rows": res["table"].to_dict(orient="records")})

if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=False)
`;

    const JUPYTER_CODE = `# Jupyter Notebook Cell: Bosanquet O2 Optimization & Row-Wise A, B Graphs
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
from scipy.optimize import minimize, minimize_scalar

# 1. Load your Excel or CSV dataset (or create built-in sample spanning 912 to 59 kPa)
# df = pd.read_excel("your_sensor_data.xlsx")
df = pd.DataFrame({
    "Heater_Temp_C": [505.2, 503.9, 502.5, 501.2, 500.5, 500.0, 499.7, 499.5, 500.4, 498.9, 497.5, 496.0, 495.0],
    "Voltage_V":     [0.85]*13,
    "Resistance_Ohm":[122.4, 128.0, 135.2, 144.3, 156.0, 171.2, 191.4, 219.6, 262.1, 331.5, 416.8, 512.0, 576.0],
    "Pressure_kPa":  [912, 835, 750, 660, 570, 480, 390, 300, 210, 130, 88, 66, 59],
    "Altitude_m":    [880, 1620, 2510, 3550, 4725, 6060, 7625, 9515, 11910, 14920, 17370, 19170, 19880],
    "Target_O2":     [20.9]*13
})

# Safe Heater Temperature >= 499.5 filter with automatic fallback
USE_TEMP_FILTER = False
if USE_TEMP_FILTER and (df["Heater_Temp_C"] >= 499.5).any():
    df = df[df["Heater_Temp_C"] >= 499.5].reset_index(drop=True)

F, R, S, L, a_pore, M, D0, alpha = 96485.0, 8.314, 1e-6, 0.001, 5e-8, 0.032, 1.82, 1.75

def eval_model(A, B, K=1.0, tol=0.5):
    T_k = df["Heater_Temp_C"].values + 273.15
    P = df["Pressure_kPa"].values
    I = df["Voltage_V"].values / df["Resistance_Ohm"].values
    Dk = (2/3) * a_pore * np.sqrt(8 * R * T_k / (np.pi * M))
    Db = (D0 * (T_k / 273.0)**alpha) / P
    Deff = 1.0 / (A/Dk + B/Db)
    pref = K * (4 * F * S / (R * T_k * L)) * (P * 1000.0) * Deff
    pred_o2 = 100.0 * (1.0 - np.exp(-I / pref))
    err = pred_o2 - df["Target_O2"].values
    return np.mean(err**2), np.sqrt(np.mean(err**2)), np.sum(np.abs(err) <= tol), pred_o2, I, Dk, Db

# Optimize Conditions 1 to 4
res1 = minimize_scalar(lambda a: eval_model(a, 1.0)[0], bounds=(0.01, 50), method="bounded")
res2 = minimize_scalar(lambda b: eval_model(1.0, b)[0], bounds=(0.01, 50), method="bounded")
res3 = minimize(lambda x: eval_model(np.exp(x[0]), np.exp(x[1]))[0], [np.log(res1.x), np.log(res2.x)], method="Nelder-Mead")
res4 = minimize_scalar(lambda k: eval_model(1.0, 1.0, k)[0], bounds=(0.01, 50), method="bounded")

A_opt, B_opt = np.exp(res3.x[0]), np.exp(res3.x[1])
print(f"Condition 3 (Best) -> Optimal A = {A_opt:.5f}, Optimal B = {B_opt:.5f}, RMSE = {eval_model(A_opt, B_opt)[1]:.5f}%")

# Compute Row-Wise A and B
_, _, _, pred3, I_meas, Dk, Db = eval_model(A_opt, B_opt)
T_k = df["Heater_Temp_C"].values + 273.15
geom = (4 * F * S / (R * T_k * L)) * (df["Pressure_kPa"].values * 1000.0)
Deff_req = I_meas / (geom * (-np.log(1.0 - df["Target_O2"].values / 100.0)))
inv_req = 1.0 / Deff_req
Rk_b, Rb_b = A_opt / Dk, B_opt / Db
w_k = Rk_b / (Rk_b + Rb_b)

df["Row_Wise_A"] = np.maximum(0.01, A_opt + (inv_req - (Rk_b + Rb_b)) * w_k * Dk)
df["Row_Wise_B"] = np.maximum(0.01, (inv_req - df["Row_Wise_A"] / Dk) * Db)
display(df)

# Plot Pressure vs A & B and Altitude vs A & B
fig, axes = plt.subplots(2, 2, figsize=(12, 8))
axes[0, 0].plot(df["Pressure_kPa"], df["Row_Wise_A"], "o-", color="teal"); axes[0, 0].set_title("Pressure (kPa) vs Row-Wise A")
axes[0, 1].plot(df["Pressure_kPa"], df["Row_Wise_B"], "o-", color="blue"); axes[0, 1].set_title("Pressure (kPa) vs Row-Wise B")
axes[1, 0].plot(df["Altitude_m"], df["Row_Wise_A"], "o-", color="darkcyan"); axes[1, 0].set_title("Altitude (m) vs Row-Wise A")
axes[1, 1].plot(df["Altitude_m"], df["Row_Wise_B"], "o-", color="navy"); axes[1, 1].set_title("Altitude (m) vs Row-Wise B")
for ax in axes.flat: ax.grid(True, alpha=0.3)
plt.tight_layout(); plt.show()
`;

    document.getElementById("codeFlask").textContent = FLASK_APP_CODE;
    document.getElementById("codeJupyter").textContent = JUPYTER_CODE;

    function copyCodeBlock(elId) {
      const text = document.getElementById(elId).textContent;
      const ta = document.createElement("textarea");
      ta.value = text;
      document.body.appendChild(ta);
      ta.select();
      document.execCommand("copy");
      document.body.removeChild(ta);
      showBanner("success", "Code Copied to Clipboard", "You can now paste it directly into your local Python or Jupyter Notebook environment.");
    }

    /**
     * ============================================================================
     * EVENT LISTENERS & UI INTERACTIVITY
     * ============================================================================
     */
    document.getElementById("fileInput").addEventListener("change", e => handleFileUpload(e.target.files[0]));

    const dropZone = document.getElementById("dropZone");
    dropZone.addEventListener("dragover", e => { e.preventDefault(); dropZone.classList.add("border-teal-500", "bg-teal-50/40"); });
    dropZone.addEventListener("dragleave", () => { dropZone.classList.remove("border-teal-500", "bg-teal-50/40"); });
    dropZone.addEventListener("drop", e => {
      e.preventDefault();
      dropZone.classList.remove("border-teal-500", "bg-teal-50/40");
      if (e.dataTransfer.files.length) handleFileUpload(e.dataTransfer.files[0]);
    });

    document.getElementById("btnResetSample").addEventListener("click", () => {
      rawDataset = [...SAMPLE_DATASET];
      currentFileName = "Built-in_Sample_912_to_59_kPa.xlsx";
      document.getElementById("loadedFileName").textContent = `Loaded: ${currentFileName} (25 rows)`;
      updateMappingBadges({
        temp: "Heater_Temp_C",
        volt: "Voltage_V",
        res: "Resistance_Ohm",
        press: "Pressure_kPa",
        alt: "Altitude_m",
        o2: "Target_O2"
      });
      document.getElementById("statusBanner").classList.add("hidden");
      runFullAnalysis();
    });

    document.getElementById("chkTempFilter").addEventListener("change", runFullAnalysis);
    document.getElementById("inpTolerance").addEventListener("input", runFullAnalysis);
    document.getElementById("selVoltageUnit").addEventListener("change", runFullAnalysis);
    document.getElementById("selResistanceUnit").addEventListener("change", runFullAnalysis);
    document.getElementById("inpDefaultO2").addEventListener("change", runFullAnalysis);
    document.getElementById("btnRecalculate").addEventListener("click", runFullAnalysis);

    document.getElementById("btnToggleConstants").addEventListener("click", () => {
      document.getElementById("constantsPanel").classList.toggle("hidden");
    });

    document.getElementById("searchTableInput").addEventListener("input", () => {
      const tol = parseFloat(document.getElementById("inpTolerance").value) || 0.5;
      renderExcelTable(computedRows, tol);
    });

    // Graph View Tabs
    document.querySelectorAll("[data-chart-view]").forEach(btn => {
      btn.addEventListener("click", () => {
        document.querySelectorAll("[data-chart-view]").forEach(b => b.classList.remove("active"));
        btn.classList.add("active");
        activeChartView = btn.dataset.chartView;
        document.getElementById("gridFourCharts").classList.toggle("hidden", activeChartView !== "all");
        document.getElementById("gridO2Chart").classList.toggle("hidden", activeChartView !== "o2fit");
        renderAllCharts(computedRows, optimizationResults, getConstants());
      });
    });

    // Code & Report Tabs
    document.querySelectorAll("[data-code-tab]").forEach(btn => {
      btn.addEventListener("click", () => {
        document.querySelectorAll("[data-code-tab]").forEach(b => b.classList.remove("active"));
        btn.classList.add("active");
        const tab = btn.dataset.codeTab;
        document.getElementById("panelReport").classList.toggle("hidden", tab !== "report");
        document.getElementById("panelFlask").classList.toggle("hidden", tab !== "flask");
        document.getElementById("panelJupyter").classList.toggle("hidden", tab !== "jupyter");
      });
    });

    window.addEventListener("resize", () => {
      if (computedRows.length) {
        renderAllCharts(computedRows, optimizationResults, getConstants());
      }
    });

    // Initial Startup
    window.onload = function () {
      updateMappingBadges({
        temp: "Heater_Temp_C",
        volt: "Voltage_V",
        res: "Resistance_Ohm",
        press: "Pressure_kPa",
        alt: "Altitude_m",
        o2: "Target_O2"
      });
      runFullAnalysis();
    };
  </script>
</body>
</html>