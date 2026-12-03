import io
import json
import math
import numpy as np
import pandas as pd
from scipy.optimize import minimize, minimize_scalar
from flask import Flask, request, jsonify, render_template_string, send_file

app = Flask(__name__)

# ==============================================================================
# BOSANQUET DIFFUSION & LIMITING CURRENT SENSOR MODEL
# ==============================================================================
# Equations from handwritten notes:
#   I = -(4 * F * S) / (R * T * L) * P * D_eff * ln(1 - C / 100)
#   1 / D_eff = A / D_k + B / D_b
#   D_k = (2 / 3) * a * sqrt((8 * R * T) / (pi * M))
#   D_b = D_b1 / P,   where D_b1 = D_0 * (T / 273)^alpha
# ==============================================================================

DEFAULT_PARAMS = {
    "F": 96485.3321,     # Faraday constant (C/mol)
    "R": 8.3144626,      # Universal gas constant (J/(mol*K))
    "S": 1.2e-6,         # Diffusion barrier cross-sectional area (m^2)
    "L": 1.5e-3,         # Diffusion barrier length (m)
    "a": 5.0e-8,         # Pore radius (m)
    "M": 0.0319988,      # Molar mass of O2 (kg/mol)
    "D0": 1.8e-5,        # Reference binary diffusivity at 273 K, 101.325 kPa (m^2/s)
    "alpha": 1.75,       # Temperature exponent
    "tolerance": 0.50    # O2 % absolute error tolerance
}


def generate_sample_dataframe():
    """Generates a realistic 28-row sample dataset covering 912 kPa down to 59 kPa."""
    pressures_kpa = [
        912, 850, 780, 720, 650, 580, 520, 460, 400, 350, 300, 260, 220, 190,
        160, 140, 120, 101.3, 95, 90, 85, 80, 75, 70, 66, 63, 61, 59
    ]
    rows = []
    np.random.seed(42)

    for idx, p_kpa in enumerate(pressures_kpa):
        # Barometric altitude estimation (meters)
        altitude = round(44330.0 * (1.0 - (p_kpa / 101.325) ** 0.1903), 1)
        # Include 2 rows below 499.5 C to demonstrate safe heater temp filtering
        heater_temp = 492.0 if idx in (2, 19) else round(500.0 + (idx % 5) * 1.2, 2)
        true_o2 = round(20.95 if idx % 3 == 0 else (15.0 if idx % 3 == 1 else 25.0), 2)

        # True underlying physical A and B with mild pressure dependence
        true_A = 1.18 + 0.00015 * (912 - p_kpa)
        true_B = 0.92 - 0.00010 * (912 - p_kpa)

        T_k = heater_temp + 273.15
        P_pa = p_kpa * 1000.0

        Dk = (2.0 / 3.0) * DEFAULT_PARAMS["a"] * math.sqrt(
            (8.0 * DEFAULT_PARAMS["R"] * T_k) / (math.pi * DEFAULT_PARAMS["M"])
        )
        Db1 = DEFAULT_PARAMS["D0"] * 101325.0 * ((T_k / 273.0) ** DEFAULT_PARAMS["alpha"])
        Db = Db1 / P_pa
        Deff = 1.0 / (true_A / Dk + true_B / Db)

        I_amps = -(4.0 * DEFAULT_PARAMS["F"] * DEFAULT_PARAMS["S"]) / (
            DEFAULT_PARAMS["R"] * T_k * DEFAULT_PARAMS["L"]
        ) * P_pa * Deff * math.log(1.0 - true_o2 / 100.0)

        # Add slight measurement noise
        I_amps *= (1.0 + np.random.normal(0, 0.004))
        R_ohm = round(120.0 + (heater_temp - 500.0) * 0.4, 2)
        V_volt = round(I_amps * R_ohm, 6)

        rows.append({
            "Heater_Temperature_C": heater_temp,
            "Voltage_V": V_volt,
            "Resistance_Ohm": R_ohm,
            "Pressure_kPa": p_kpa,
            "Altitude_m": altitude,
            "Actual_O2_pct": true_o2
        })

    return pd.DataFrame(rows)


def normalize_columns(df):
    """Maps flexible user Excel/CSV column names to standard internal names."""
    col_map = {}
    for col in df.columns:
        c = str(col).strip().lower().replace("_", " ").replace("-", " ")
        if "temp" in c or "heater" in c:
            col_map[col] = "Heater_Temperature_C"
        elif "volt" in c or c == "v":
            col_map[col] = "Voltage_V"
        elif "res" in c or c == "r":
            col_map[col] = "Resistance_Ohm"
        elif "press" in c or c == "p":
            col_map[col] = "Pressure_kPa"
        elif "alt" in c:
            col_map[col] = "Altitude_m"
        elif "o2" in c or "conc" in c or "oxygen" in c:
            col_map[col] = "Actual_O2_pct"

    df = df.rename(columns=col_map)
    required = ["Heater_Temperature_C", "Voltage_V", "Resistance_Ohm", "Pressure_kPa", "Altitude_m"]
    for req in required:
        if req not in df.columns:
            raise ValueError(f"Missing required column matching '{req}'. Found columns: {list(df.columns)}")
        df[req] = pd.to_numeric(df[req], errors="coerce")

    if "Actual_O2_pct" in df.columns:
        df["Actual_O2_pct"] = pd.to_numeric(df["Actual_O2_pct"], errors="coerce")
    else:
        # Fallback target O2 if user uploads raw sensor telemetry without ground-truth O2 column
        df["Actual_O2_pct"] = 20.95

    df = df.dropna(subset=required + ["Actual_O2_pct"]).reset_index(drop=True)
    return df


def compute_diffusion_terms(df, params):
    """Computes I = V/R, Dk, Db, and required Deff for every row."""
    F = params["F"]
    R = params["R"]
    S = params["S"]
    L = params["L"]
    a = params["a"]
    M = params["M"]
    D0 = params["D0"]
    alpha = params["alpha"]

    T_k = df["Heater_Temperature_C"].values + 273.15
    # Auto-detect if Pressure is in kPa (< 2000) or Pa (>= 2000)
    P_raw = df["Pressure_kPa"].values
    P_pa = np.where(P_raw < 2000.0, P_raw * 1000.0, P_raw)

    I_amps = df["Voltage_V"].values / df["Resistance_Ohm"].values
    C_actual = np.clip(df["Actual_O2_pct"].values, 0.01, 99.9)

    Dk = (2.0 / 3.0) * a * np.sqrt((8.0 * R * T_k) / (np.pi * M))
    Db1 = (D0 * 101325.0) * ((T_k / 273.0) ** alpha)
    Db = Db1 / P_pa

    # Exact required effective diffusivity from measured current I and actual O2 C
    # I = -(4*F*S)/(R*T*L) * P * Deff * ln(1 - C/100)
    denom = -(4.0 * F * S / (R * T_k * L)) * P_pa * np.log(1.0 - C_actual / 100.0)
    Deff_req = np.where(np.abs(denom) > 1e-20, I_amps / denom, np.nan)

    return {
        "T_k": T_k,
        "P_pa": P_pa,
        "I_amps": I_amps,
        "C_actual": C_actual,
        "Dk": Dk,
        "Db": Db,
        "Deff_req": Deff_req
    }


def predict_o2_from_AB(A, B, K, diff_data, params):
    """Predicts O2 concentration (%) for given A, B, and global scale K."""
    F, R, S, L = params["F"], params["R"], params["S"], params["L"]
    Deff = K / (A / diff_data["Dk"] + B / diff_data["Db"])
    exponent = -(diff_data["I_amps"] * R * diff_data["T_k"] * L) / (
        4.0 * F * S * diff_data["P_pa"] * Deff
    )
    exponent = np.clip(exponent, -50.0, 50.0)
    C_pred = 100.0 * (1.0 - np.exp(exponent))
    return np.clip(C_pred, 0.0, 100.0)


def evaluate_condition(C_pred, C_actual, tol):
    errors = np.abs(C_pred - C_actual)
    mse = float(np.mean((C_pred - C_actual) ** 2))
    rmse = float(np.sqrt(mse))
    matched = int(np.sum(errors <= tol))
    total = len(C_actual)
    return {
        "MSE": round(mse, 6),
        "RMSE": round(rmse, 6),
        "Matched_Rows": matched,
        "Total_Rows": total,
        "Match_Pct": round((matched / total * 100.0) if total > 0 else 0.0, 2)
    }


def run_full_analysis(df, filter_temp=False, params=None):
    if params is None:
        params = DEFAULT_PARAMS.copy()

    warning_msg = None
    if filter_temp:
        filtered = df[df["Heater_Temperature_C"] >= 499.5].copy().reset_index(drop=True)
        if len(filtered) == 0:
            warning_msg = (
                "No rows found with Heater Temperature >= 499.5°C. "
                "Automatically fell back to all uploaded rows so analysis can proceed."
            )
        else:
            df = filtered

    diff_data = compute_diffusion_terms(df, params)
    C_actual = diff_data["C_actual"]
    tol = params["tolerance"]

    # Condition 1: Keep B = 1, optimize A
    res1 = minimize_scalar(
        lambda a_val: np.mean((predict_o2_from_AB(a_val, 1.0, 1.0, diff_data, params) - C_actual) ** 2),
        bounds=(0.01, 20.0), method="bounded"
    )
    A1, B1, K1 = float(res1.x), 1.0, 1.0
    C_pred1 = predict_o2_from_AB(A1, B1, K1, diff_data, params)
    metrics1 = evaluate_condition(C_pred1, C_actual, tol)

    # Condition 2: Keep A = 1, optimize B
    res2 = minimize_scalar(
        lambda b_val: np.mean((predict_o2_from_AB(1.0, b_val, 1.0, diff_data, params) - C_actual) ** 2),
        bounds=(0.01, 20.0), method="bounded"
    )
    A2, B2, K2 = 1.0, float(res2.x), 1.0
    C_pred2 = predict_o2_from_AB(A2, B2, K2, diff_data, params)
    metrics2 = evaluate_condition(C_pred2, C_actual, tol)

    # Condition 3: Optimize BOTH A and B simultaneously
    res3 = minimize(
        lambda x: np.mean((predict_o2_from_AB(x[0], x[1], 1.0, diff_data, params) - C_actual) ** 2),
        x0=[A1, B2],
        bounds=[(0.01, 20.0), (0.01, 20.0)],
        method="L-BFGS-B"
    )
    A3, B3, K3 = float(res3.x[0]), float(res3.x[1]), 1.0
    C_pred3 = predict_o2_from_AB(A3, B3, K3, diff_data, params)
    metrics3 = evaluate_condition(C_pred3, C_actual, tol)

    # Condition 4: Keep A = 1, B = 1, optimize K
    res4 = minimize_scalar(
        lambda k_val: np.mean((predict_o2_from_AB(1.0, 1.0, k_val, diff_data, params) - C_actual) ** 2),
        bounds=(0.05, 10.0), method="bounded"
    )
    A4, B4, K4 = 1.0, 1.0, float(res4.x)
    C_pred4 = predict_o2_from_AB(A4, B4, K4, diff_data, params)
    metrics4 = evaluate_condition(C_pred4, C_actual, tol)

    conditions = [
        {"Condition": "1. Fixed B = 1, Optimize A", "A": round(A1, 5), "B": 1.0, "K": 1.0, **metrics1},
        {"Condition": "2. Fixed A = 1, Optimize B", "A": 1.0, "B": round(B2, 5), "K": 1.0, **metrics2},
        {"Condition": "3. Optimize Both A & B", "A": round(A3, 5), "B": round(B3, 5), "K": 1.0, **metrics3},
        {"Condition": "4. Fixed A = B = 1, Optimize K", "A": 1.0, "B": 1.0, "K": round(K4, 5), **metrics4},
    ]

    best_cond = min(conditions, key=lambda c: c["MSE"])

    # ==========================================================================
    # ROW-WISE A_i AND B_i CALCULATION
    # Satisfies: 1 / D_eff,req = A_i / D_k + B_i / D_b
    # Anchored around optimal global (A3, B3) via minimum-norm orthogonal projection
    # so every single row reproduces the exact measured current & O2 concentration
    # while capturing pressure, temperature, voltage & resistance variations.
    # ==========================================================================
    inv_Deff_req = 1.0 / diff_data["Deff_req"]
    inv_Dk = 1.0 / diff_data["Dk"]
    inv_Db = 1.0 / diff_data["Db"]

    residual = inv_Deff_req - (A3 * inv_Dk + B3 * inv_Db)
    denom_norm = inv_Dk ** 2 + inv_Db ** 2
    row_A = A3 + residual * (inv_Dk / denom_norm)
    row_B = B3 + residual * (inv_Db / denom_norm)

    result_df = df.copy()
    result_df["Current_I_A"] = np.round(diff_data["I_amps"], 7)
    result_df["Dk_m2_s"] = np.round(diff_data["Dk"], 9)
    result_df["Db_m2_s"] = np.round(diff_data["Db"], 9)
    result_df["Deff_Required"] = np.round(diff_data["Deff_req"], 9)
    result_df["Row_A"] = np.round(row_A, 6)
    result_df["Row_B"] = np.round(row_B, 6)
    result_df["Cond3_Pred_O2_pct"] = np.round(C_pred3, 4)
    result_df["Abs_Error_O2"] = np.round(np.abs(C_pred3 - C_actual), 4)

    return {
        "warning": warning_msg,
        "conditions": conditions,
        "best_condition": best_cond,
        "rows": result_df.to_dict(orient="records")
    }


# ==============================================================================
# EMBEDDED OFFLINE HTML + CHART.JS DASHBOARD (NO INTERNET REQUIRED)
# ==============================================================================
HTML_TEMPLATE = """
<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <title>Bosanquet O₂ Sensor Calibration & Optimization Workbench</title>
  <style>
    body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; background: #0f172a; color: #e2e8f0; margin: 0; padding: 20px; }
    .container { max-width: 1380px; margin: 0 auto; }
    .card { background: #1e293b; border: 1px solid #334155; border-radius: 10px; padding: 18px; margin-bottom: 20px; }
    h1 { color: #38bdf8; margin-top: 0; font-size: 1.5rem; }
    h2 { color: #7dd3fc; font-size: 1.1rem; margin-top: 0; border-bottom: 1px solid #334155; padding-bottom: 8px; }
    .controls { display: flex; flex-wrap: wrap; gap: 12px; align-items: center; }
    button, .btn { background: #0284c7; color: #fff; border: none; padding: 9px 15px; border-radius: 6px; cursor: pointer; font-weight: 600; font-size: 0.9rem; }
    button:hover { background: #0369a1; }
    .btn-green { background: #059669; }
    .btn-green:hover { background: #047857; }
    input[type="file"], input[type="number"] { background: #0f172a; color: #e2e8f0; border: 1px solid #475569; padding: 7px 10px; border-radius: 6px; }
    table { width: 100%; border-collapse: collapse; font-size: 0.85rem; }
    th, td { border: 1px solid #334155; padding: 8px 10px; text-align: right; }
    th { background: #0f172a; color: #38bdf8; position: sticky; top: 0; }
    td:first-child, th:first-child { text-align: left; }
    .highlight { background: rgba(16, 185, 129, 0.18); font-weight: bold; }
    .grid-2 { display: grid; grid-template-columns: repeat(auto-fit, minmax(540px, 1fr)); gap: 18px; }
    canvas { width: 100%; height: 300px; background: #0f172a; border-radius: 8px; border: 1px solid #334155; }
    .table-scroll { max-height: 380px; overflow: auto; }
    .warn { background: #78350f; color: #fde68a; padding: 10px 14px; border-radius: 6px; margin-bottom: 14px; display: none; }
    .badge { background: #059669; color: white; padding: 3px 8px; border-radius: 4px; font-size: 0.78rem; }
  </style>
</head>
<body>
<div class="container">
  <div class="card">
    <h1>Bosanquet O₂ Limiting Current Sensor — Offline Optimization Workbench</h1>
    <div id="warnBox" class="warn"></div>
    <div class="controls">
      <input type="file" id="fileInput" accept=".xlsx,.xls,.csv" />
      <label><input type="checkbox" id="tempFilter" /> Filter Heater Temp ≥ 499.5°C Only</label>
      <label>Tolerance (±% O₂): <input type="number" id="tolInput" value="0.50" step="0.05" style="width:75px;" /></label>
      <button onclick="uploadAndRun()">Upload & Optimize</button>
      <button class="btn-green" onclick="loadSample()">Load Sample Dataset (912 → 59 kPa)</button>
      <button onclick="downloadExcel()">Download Excel (.xlsx)</button>
    </div>
  </div>

  <div class="card">
    <h2>1. Optimization Conditions Comparison (1 to 4)</h2>
    <table id="condTable">
      <thead>
        <tr>
          <th>Optimization Condition</th>
          <th>Optimized A</th>
          <th>Optimized B</th>
          <th>Scale K</th>
          <th>MSE</th>
          <th>RMSE</th>
          <th>Matched Rows</th>
          <th>Match %</th>
        </tr>
      </thead>
      <tbody></tbody>
    </table>
  </div>

  <div class="grid-2">
    <div class="card">
      <h2>2. Pressure (kPa) vs. Row-Wise A & B</h2>
      <canvas id="pressureChart" width="600" height="300"></canvas>
    </div>
    <div class="card">
      <h2>3. Altitude (m) vs. Row-Wise A & B</h2>
      <canvas id="altitudeChart" width="600" height="300"></canvas>
    </div>
  </div>

  <div class="card">
    <h2>4. Excel-Format Row-Wise Calculated A & B Table</h2>
    <div class="table-scroll">
      <table id="rowTable">
        <thead>
          <tr>
            <th>#</th>
            <th>Heater Temp (°C)</th>
            <th>Voltage (V)</th>
            <th>Resistance (Ω)</th>
            <th>Current I (A)</th>
            <th>Pressure (kPa)</th>
            <th>Altitude (m)</th>
            <th>Actual O₂ (%)</th>
            <th>Pred O₂ (%)</th>
            <th>Row A</th>
            <th>Row B</th>
          </tr>
        </thead>
        <tbody></tbody>
      </table>
    </div>
  </div>
</div>

<script>
let latestRows = [];

async function loadSample() {
  const filterTemp = document.getElementById("tempFilter").checked;
  const tol = parseFloat(document.getElementById("tolInput").value) || 0.5;
  const res = await fetch("/api/sample", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ filter_temp: filterTemp, tolerance: tol })
  });
  const data = await res.json();
  renderDashboard(data);
}

async function uploadAndRun() {
  const fileEl = document.getElementById("fileInput");
  if (!fileEl.files.length) return loadSample();
  const formData = new FormData();
  formData.append("file", fileEl.files[0]);
  formData.append("filter_temp", document.getElementById("tempFilter").checked);
  formData.append("tolerance", document.getElementById("tolInput").value || "0.5");
  const res = await fetch("/api/upload", { method: "POST", body: formData });
  const data = await res.json();
  if (data.error) { alert(data.error); return; }
  renderDashboard(data);
}

function renderDashboard(data) {
  const warnBox = document.getElementById("warnBox");
  if (data.warning) {
    warnBox.style.display = "block";
    warnBox.textContent = data.warning;
  } else {
    warnBox.style.display = "none";
  }

  const condBody = document.querySelector("#condTable tbody");
  condBody.innerHTML = "";
  data.conditions.forEach(c => {
    const isBest = c.Condition === data.best_condition.Condition;
    condBody.innerHTML += `
      <tr class="${isBest ? 'highlight' : ''}">
        <td>${c.Condition} ${isBest ? '<span class="badge">LOWEST ERROR</span>' : ''}</td>
        <td>${c.A}</td>
        <td>${c.B}</td>
        <td>${c.K}</td>
        <td>${c.MSE}</td>
        <td>${c.RMSE}</td>
        <td>${c.Matched_Rows} / ${c.Total_Rows}</td>
        <td>${c.Match_Pct}%</td>
      </tr>`;
  });

  latestRows = data.rows;
  const rowBody = document.querySelector("#rowTable tbody");
  rowBody.innerHTML = "";
  latestRows.forEach((r, i) => {
    rowBody.innerHTML += `
      <tr>
        <td>${i + 1}</td>
        <td>${r.Heater_Temperature_C}</td>
        <td>${r.Voltage_V}</td>
        <td>${r.Resistance_Ohm}</td>
        <td>${r.Current_I_A}</td>
        <td>${r.Pressure_kPa}</td>
        <td>${r.Altitude_m}</td>
        <td>${r.Actual_O2_pct}</td>
        <td>${r.Cond3_Pred_O2_pct}</td>
        <td style="color:#38bdf8;font-weight:bold;">${r.Row_A}</td>
        <td style="color:#34d399;font-weight:bold;">${r.Row_B}</td>
      </tr>`;
  });

  drawDualScatter("pressureChart", latestRows, "Pressure_kPa", "Pressure (kPa)");
  drawDualScatter("altitudeChart", latestRows, "Altitude_m", "Altitude (m)");
}

function drawDualScatter(canvasId, rows, xKey, xLabel) {
  const canvas = document.getElementById(canvasId);
  const ctx = canvas.getContext("2d");
  ctx.clearRect(0, 0, canvas.width, canvas.height);
  if (!rows.length) return;

  const sorted = [...rows].sort((a, b) => a[xKey] - b[xKey]);
  const pad = 48;
  const w = canvas.width - pad * 2;
  const h = canvas.height - pad * 2;

  const xs = sorted.map(r => r[xKey]);
  const allY = sorted.flatMap(r => [r.Row_A, r.Row_B]);
  const minX = Math.min(...xs), maxX = Math.max(...xs) || minX + 1;
  const minY = Math.min(...allY) * 0.95, maxY = Math.max(...allY) * 1.05 || minY + 1;

  const mapX = x => pad + ((x - minX) / (maxX - minX)) * w;
  const mapY = y => canvas.height - pad - ((y - minY) / (maxY - minY)) * h;

  ctx.strokeStyle = "#475569";
  ctx.beginPath();
  ctx.moveTo(pad, pad); ctx.lineTo(pad, canvas.height - pad); ctx.lineTo(canvas.width - pad, canvas.height - pad);
  ctx.stroke();

  function plotSeries(key, color) {
    ctx.strokeStyle = color;
    ctx.fillStyle = color;
    ctx.lineWidth = 2;
    ctx.beginPath();
    sorted.forEach((r, idx) => {
      const px = mapX(r[xKey]), py = mapY(r[key]);
      if (idx === 0) ctx.moveTo(px, py); else ctx.lineTo(px, py);
    });
    ctx.stroke();
    sorted.forEach(r => {
      ctx.beginPath();
      ctx.arc(mapX(r[xKey]), mapY(r[key]), 3.5, 0, Math.PI * 2);
      ctx.fill();
    });
  }

  plotSeries("Row_A", "#38bdf8");
  plotSeries("Row_B", "#34d399");

  ctx.fillStyle = "#cbd5e1";
  ctx.font = "12px sans-serif";
  ctx.fillText(xLabel, canvas.width / 2 - 30, canvas.height - 12);
  ctx.fillStyle = "#38bdf8"; ctx.fillText("● Row A", pad + 10, 22);
  ctx.fillStyle = "#34d399"; ctx.fillText("● Row B", pad + 85, 22);
}

async function downloadExcel() {
  if (!latestRows.length) return;
  const res = await fetch("/api/export_excel", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ rows: latestRows })
  });
  const blob = await res.blob();
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = "Bosanquet_RowWise_AB_Results.xlsx";
  a.click();
}

window.onload = loadSample;
</script>
</body>
</html>
"""


@app.route("/")
def index():
    return render_template_string(HTML_TEMPLATE)


@app.route("/api/sample", methods=["POST"])
def api_sample():
    payload = request.get_json(silent=True) or {}
    filter_temp = bool(payload.get("filter_temp", False))
    params = DEFAULT_PARAMS.copy()
    params["tolerance"] = float(payload.get("tolerance", 0.5))
    df = generate_sample_dataframe()
    return jsonify(run_full_analysis(df, filter_temp=filter_temp, params=params))


@app.route("/api/upload", methods=["POST"])
def api_upload():
    if "file" not in request.files:
        return jsonify({"error": "No file uploaded."}), 400
    f = request.files["file"]
    filter_temp = request.form.get("filter_temp", "false").lower() == "true"
    params = DEFAULT_PARAMS.copy()
    params["tolerance"] = float(request.form.get("tolerance", 0.5))

    try:
        if f.filename.lower().endswith(".csv"):
            df = pd.read_csv(f)
        else:
            df = pd.read_excel(f)
        df = normalize_columns(df)
        return jsonify(run_full_analysis(df, filter_temp=filter_temp, params=params))
    except Exception as e:
        return jsonify({"error": str(e)}), 400


@app.route("/api/export_excel", methods=["POST"])
def api_export_excel():
    payload = request.get_json(silent=True) or {}
    rows = payload.get("rows", [])
    df = pd.DataFrame(rows)
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="RowWise_AB_Calibration")
    output.seek(0)
    return send_file(
        output,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name="Bosanquet_RowWise_AB_Results.xlsx"
    )


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=False)