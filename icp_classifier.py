import os
from pathlib import Path

def main():
    output_filename = "icp_prospect_classifier.html"
    output_path = Path(os.getcwd()) / output_filename

    html_content = """<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <title>ICP Prospect Classifier</title>
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <!-- SheetJS for Excel parsing -->
  <script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
  <!-- Chart.js for visuals -->
  <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.0/dist/chart.umd.min.js"></script>
  <style>
    :root {
      --bg: #f9fafb;
      --card: #ffffff;
      --accent: #2563eb;
      --border: #e5e7eb;
      --border-strong: #d4d4d8;
      --text: #111827;
      --muted: #6b7280;
      --danger: #b91c1c;
      --success: #15803d;
      --warning: #d97706;
      --prime: #047857;
      --strategic: #7c2d12;
      --harvest: #1d4ed8;
      --drop: #4b5563;
    }

    * {
      box-sizing: border-box;
      font-family: system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
    }

    body {
      margin: 0;
      background: var(--bg);
      color: var(--text);
      min-height: 100vh;
    }

    .page {
      max-width: 1200px;
      margin: 0 auto;
      padding: 24px 16px 40px;
    }

    h1 {
      font-size: 1.9rem;
      margin: 0 0 4px;
      letter-spacing: 0.02em;
    }

    .subtitle {
      color: var(--muted);
      font-size: 0.95rem;
      margin-bottom: 24px;
    }

    .card {
      background: var(--card);
      border-radius: 14px;
      border: 1px solid var(--border);
      padding: 18px 18px 20px;
      box-shadow: 0 10px 25px rgba(15,23,42,0.04);
      margin-bottom: 18px;
    }

    .card-header {
      display: flex;
      align-items: center;
      justify-content: space-between;
      margin-bottom: 8px;
    }

    .card-title {
      font-size: 1.05rem;
      font-weight: 600;
      display: flex;
      align-items: center;
      gap: 8px;
    }

    .pill {
      font-size: 0.7rem;
      padding: 3px 7px;
      border-radius: 999px;
      border: 1px solid var(--border-strong);
      color: var(--muted);
      background: #f3f4f6;
    }

    .helper-text {
      font-size: 0.78rem;
      color: var(--muted);
      margin-bottom: 6px;
    }

    .file-input-row {
      display: flex;
      flex-wrap: wrap;
      gap: 10px;
      align-items: center;
    }

    input[type="file"] {
      padding: 8px 10px;
      border-radius: 999px;
      border: 1px dashed var(--border-strong);
      background: #f9fafb;
      color: var(--muted);
      font-size: 0.9rem;
    }

    .btn {
      border-radius: 999px;
      border: none;
      padding: 8px 14px;
      cursor: pointer;
      font-size: 0.9rem;
      font-weight: 500;
      display: inline-flex;
      align-items: center;
      gap: 6px;
      background: linear-gradient(135deg, #2563eb, #1d4ed8);
      color: white;
      box-shadow: 0 8px 18px rgba(37,99,235,0.35);
    }

    .btn:disabled {
      opacity: 0.4;
      cursor: default;
      box-shadow: none;
    }

    .status-text {
      font-size: 0.8rem;
      color: var(--muted);
      margin-top: 6px;
    }

    .chip-row {
      display: flex;
      flex-wrap: wrap;
      gap: 6px;
      margin-top: 8px;
    }

    .chip {
      font-size: 0.7rem;
      padding: 3px 7px;
      border-radius: 999px;
      background: #f3f4f6;
      border: 1px solid var(--border);
      color: var(--muted);
    }

    .metric-grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(170px, 1fr));
      gap: 10px;
      margin-top: 6px;
    }

    .metric {
      position: relative;
      padding: 10px 12px;
      border-radius: 12px;
      background: #f9fafb;
      border: 1px solid var(--border);
    }

    .metric--highlight {
      background: #eff6ff;
      border-color: #bfdbfe;
    }

    .metric--scenario {
      background: #ecfdf3;
      border-color: #bbf7d0;
    }

    .metric-label {
      font-size: 0.75rem;
      color: var(--muted);
      margin-bottom: 4px;
    }

    .metric-value {
      font-size: 1.1rem;
      font-weight: 600;
    }

    .metric-caption {
      font-size: 0.7rem;
      color: var(--muted);
      margin-top: 2px;
    }

    .metric-tag {
      position: absolute;
      top: 6px;
      right: 8px;
      font-size: 0.65rem;
      padding: 2px 6px;
      border-radius: 999px;
      background: white;
      border: 1px solid var(--border-strong);
      color: var(--muted);
    }

    .metric-tag--success {
      border-color: #bbf7d0;
      color: #15803d;
    }

    .metric-tag--danger {
      border-color: #fecaca;
      color: #b91c1c;
    }

    .grid-2 {
      display: grid;
      grid-template-columns: minmax(0, 1.05fr) minmax(0, 0.95fr);
      gap: 14px;
    }

    @media (max-width: 900px) {
      .grid-2 {
        grid-template-columns: minmax(0, 1fr);
      }
    }

    .chart-container {
      position: relative;
      height: 280px;
      margin-top: 4px;
    }

    .table-wrapper {
      margin-top: 10px;
      max-height: 360px;
      overflow: auto;
      border-radius: 12px;
      border: 1px solid var(--border);
      background: white;
    }

    table {
      width: 100%;
      border-collapse: collapse;
      font-size: 0.8rem;
    }

    thead {
      position: sticky;
      top: 0;
      background: #f9fafb;
      z-index: 2;
    }

    th, td {
      padding: 7px 10px;
      text-align: left;
      border-bottom: 1px solid #e5e7eb;
      white-space: nowrap;
    }

    th {
      font-weight: 600;
      color: #6b7280;
      font-size: 0.75rem;
    }

    tr:nth-child(even) td {
      background: #f9fafb;
    }

    tr:hover td {
      background: #eff6ff;
    }

    .badge {
      border-radius: 999px;
      padding: 2px 7px;
      font-size: 0.68rem;
      border: 1px solid #d4d4d8;
    }
    .badge-t1 { border-color: #bbf7d0; color: #15803d; background: #ecfdf3; }
    .badge-t2 { border-color: #fee2b3; color: #d97706; background: #fffbeb; }
    .badge-t3 { border-color: #bfdbfe; color: #2563eb; background: #eff6ff; }
    .badge-other { border-color: #d4d4d8; color: #6b7280; background: #f9fafb; }

    .badge-class {
      border-radius: 999px;
      padding: 2px 7px;
      font-size: 0.68rem;
      border: 1px solid;
    }
    .badge-prime {
      border-color: #bbf7d0;
      background: #ecfdf3;
      color: #047857;
    }
    .badge-strategic {
      border-color: #fed7aa;
      background: #fff7ed;
      color: #7c2d12;
    }
    .badge-harvest {
      border-color: #bfdbfe;
      background: #eff6ff;
      color: #1d4ed8;
    }
    .badge-drop {
      border-color: #e5e7eb;
      background: #f9fafb;
      color: #4b5563;
    }

    .legend-block {
      margin-top: 14px;
      padding-top: 10px;
      border-top: 1px solid #e5e7eb;
      font-size: 0.78rem;
      color: #6b7280;
      display: flex;
      flex-direction: column;
      gap: 16px;
    }

    .legend-title {
      font-weight: 600;
      font-size: 0.8rem;
      color: #111827;
      margin-bottom: 4px;
    }

    .legend-row {
      display: flex;
      align-items: flex-start;
      gap: 6px;
      margin-bottom: 6px;
    }

    .legend-badge {
      margin-top: 2px;
      flex-shrink: 0;
    }

    .legend-text {
      line-height: 1.4;
    }

    .calc-list {
      margin: 4px 0 0;
      padding-left: 14px;
    }

    .calc-list li {
      margin-bottom: 2px;
    }

    code {
      font-family: ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, "Liberation Mono", "Courier New", monospace;
      font-size: 0.75rem;
      background: #f3f4f6;
      padding: 2px 4px;
      border-radius: 4px;
    }

    .helper-text b {
      font-weight: 600;
      color: #111827;
    }

    .scenario-grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(170px, 1fr));
      gap: 10px;
      margin-top: 12px;
    }

    .gtm-header-row {
      display: flex;
      flex-wrap: wrap;
      gap: 10px;
      align-items: center;
      justify-content: space-between;
    }

    .gtm-controls {
      display: flex;
      flex-wrap: wrap;
      gap: 8px;
      align-items: center;
      font-size: 0.8rem;
      color: #6b7280;
    }

    .gtm-controls select {
      padding: 4px 8px;
      border-radius: 999px;
      border: 1px solid #e5e7eb;
      background: #f9fafb;
      font-size: 0.8rem;
    }

    .gtm-grid {
      display: grid;
      grid-template-columns: minmax(0, 1.15fr) minmax(0, 0.85fr);
      gap: 14px;
    }

    @media (max-width: 1000px) {
      .gtm-grid {
        grid-template-columns: minmax(0, 1fr);
      }
    }
  </style>
</head>
<body>
  <div class="page">
    <header style="margin-bottom: 18px;">
      <h1>ICP Prospect Classifier</h1>
      <div class="subtitle">
        Upload your marketing ICP XLSX and classify prospects into <b>Prime Land</b>, <b>Strategic Nurture</b>,
        <b>Harvest / Opportunistic</b>, or <b>Parking Lot</b> based on LTV, CAC, Payback and pWin (GM default 7%).
      </div>
    </header>

    <!-- Upload + status -->
    <section class="card">
      <div class="card-header">
        <div class="card-title">
          Upload ICP Sheet
          <span class="pill">XLS / XLSX - first sheet used</span>
        </div>
      </div>
      <div class="file-input-row">
        <input type="file" id="fileInput" accept=".xls,.xlsx" />
        <button class="btn" id="analyzeBtn" disabled>
          Analyze
        </button>
      </div>
      <div id="status" class="status-text">Waiting for file...</div>
      <div class="chip-row">
        <div class="chip">Expects columns like <code>companyName, segment, priorityTier, meddicTotal, icpScore</code></div>
        <div class="chip">Uses <code>estimatedCurrentCloudMRR, managedServicesARR, condenseARR</code> if present</div>
        <div class="chip">Cold leads (tier contains "cold") are excluded from pWin and BE-score</div>
      </div>
    </section>

    <!-- Metrics summary -->
    <section class="card">
      <div class="card-header">
        <div class="card-title">
          Portfolio Snapshot (Non-cold Accounts)
          <span class="pill">Key business-equation metrics</span>
        </div>
      </div>
      <div class="metric-grid">
        <div class="metric">
          <div class="metric-tag">Volume</div>
          <div class="metric-label">Total Opportunities</div>
          <div class="metric-value" id="totalOppDisplay">—</div>
          <div class="metric-caption">All rows in the sheet</div>
        </div>
        <div class="metric">
          <div class="metric-tag metric-tag--success">Active</div>
          <div class="metric-label">Non-cold Prospects</div>
          <div class="metric-value" id="numAccountsDisplay">—</div>
          <div class="metric-caption">Used in pWin and BE calculations</div>
        </div>
        <div class="metric">
          <div class="metric-tag metric-tag--danger">Cold</div>
          <div class="metric-label">Cold Prospects</div>
          <div class="metric-value" id="coldOppDisplay">—</div>
          <div class="metric-caption">Tier contains "cold"</div>
        </div>
        <div class="metric metric--highlight">
          <div class="metric-tag metric-tag--success">Top Line</div>
          <div class="metric-label">Total Potential ARR (non-cold)</div>
          <div class="metric-value" id="totalARRDisplay">—</div>
          <div class="metric-caption">Cloud + managed + condense</div>
        </div>
        <div class="metric metric--highlight">
          <div class="metric-tag metric-tag--success">Value</div>
          <div class="metric-label">Total 3Y LTV (gross margin)</div>
          <div class="metric-value" id="totalLTVDisplay">—</div>
          <div class="metric-caption">Sum(LTV(3Y) = ARR x GM x 3)</div>
        </div>
        <div class="metric">
          <div class="metric-tag">Risk-adjusted</div>
          <div class="metric-label">Risk-adjusted 3Y LTV</div>
          <div class="metric-value" id="riskLTVDisplay">—</div>
          <div class="metric-caption">Sum(pWin x LTV(3Y))</div>
        </div>
        <div class="metric">
          <div class="metric-tag">Efficiency</div>
          <div class="metric-label">Median Payback (months)</div>
          <div class="metric-value" id="medianPaybackDisplay">—</div>
          <div class="metric-caption">CAC / monthly gross profit</div>
        </div>
        <div class="metric">
          <div class="metric-tag">Win Odds</div>
          <div class="metric-label">Median pWin</div>
          <div class="metric-value" id="medianPWinDisplay">—</div>
          <div class="metric-caption">60% MEDDIC, 25% infra, 15% tier</div>
        </div>
      </div>

      <!-- Scenario tiles @ 10% hit rate -->
      <div class="scenario-grid">
        <div class="metric metric--scenario">
          <div class="metric-tag metric-tag--success">Scenario: 10% hit</div>
          <div class="metric-label">ARR at 10% Hit Rate</div>
          <div class="metric-value" id="scenarioARR10Display">—</div>
          <div class="metric-caption">Total non-cold ARR x 10%</div>
        </div>
        <div class="metric metric--scenario">
          <div class="metric-tag metric-tag--success">Scenario: 10% hit</div>
          <div class="metric-label">3Y LTV at 10% Hit</div>
          <div class="metric-value" id="scenarioLTV10Display">—</div>
          <div class="metric-caption">Total 3Y LTV x 10%</div>
        </div>
        <div class="metric metric--scenario">
          <div class="metric-tag">Scenario: 10% hit</div>
          <div class="metric-label">Risk-adjusted 3Y LTV at 10%</div>
          <div class="metric-value" id="scenarioRiskLTV10Display">—</div>
          <div class="metric-caption">Total risk-adjusted 3Y LTV x 10%</div>
        </div>
      </div>
    </section>

    <!-- Charts -->
    <section class="grid-2">
      <div class="card">
        <div class="card-header">
          <div class="card-title">
            Business Equation Score - Top 10 (Non-cold)
            <span class="pill">Normalised 0-100</span>
          </div>
        </div>
        <div class="chart-container">
          <canvas id="scoreChart"></canvas>
        </div>
      </div>

      <div class="card">
        <div class="card-header">
          <div class="card-title">
            LTV vs Payback - Top 30 (Non-cold)
            <span class="pill">Bubble approx pWin, Colour = Prospect Class</span>
          </div>
        </div>
        <div class="chart-container">
          <canvas id="scatterChart"></canvas>
        </div>
      </div>
    </section>

    <!-- Top accounts table -->
    <section class="card">
      <div class="card-header">
        <div class="card-title">
          Top Accounts Table
          <span class="pill">Sorted by Normalised BE Score (non-cold first)</span>
        </div>
      </div>
      <div class="helper-text">
        <b>Prospect Class badges:</b>
        <span class="badge-class badge-prime">Prime Land</span> = top bets by LTV/CAC and pWin,
        <span class="badge-class badge-strategic">Strategic Nurture</span> = strong but slower or timing dependent,
        <span class="badge-class badge-harvest">Harvest / Opportunistic</span> = decent economics / easier wins,
        <span class="badge-class badge-drop">Drop / Parking Lot</span> = weak vs portfolio, keep light nurture.
      </div>

      <div class="table-wrapper">
        <table id="resultsTable">
          <thead>
            <tr>
              <th>Company</th>
              <th>Segment</th>
              <th>Tier</th>
              <th>Prospect Class</th>
              <th>Cloud ARR</th>
              <th>Total ARR</th>
              <th>LTV 3Y</th>
              <th>CAC</th>
              <th>Payback (mo)</th>
              <th>pWin</th>
              <th>Risk LTV 3Y</th>
              <th>LTV/CAC</th>
              <th>BE Score (0-100)</th>
            </tr>
          </thead>
          <tbody></tbody>
        </table>
      </div>

      <div class="legend-block">
        <div>
          <div class="legend-title">Prospect Class Legend</div>
          <div class="legend-row">
            <span class="badge-class badge-prime legend-badge">Prime Land</span>
            <div class="legend-text">
              Top around 20 percent of non-cold accounts by prospect score (LTV/CAC, inverse payback, pWin, ICP).
            </div>
          </div>
          <div class="legend-row">
            <span class="badge-class badge-strategic legend-badge">Strategic Nurture</span>
            <div class="legend-text">
              Next band with good economics but slower payback or timing constraints.
            </div>
          </div>
          <div class="legend-row">
            <span class="badge-class badge-harvest legend-badge">Harvest / Opportunistic</span>
            <div class="legend-text">
              Middle band with okay LTV/CAC and simpler motions.
            </div>
          </div>
          <div class="legend-row">
            <span class="badge-class badge-drop legend-badge">Drop / Parking Lot</span>
            <div class="legend-text">
              Bottom band of non-cold accounts.
            </div>
          </div>
          <div class="legend-row">
            <span class="badge-class badge-drop legend-badge">Cold / Parking Lot</span>
            <div class="legend-text">
              Tier explicitly contains "cold". Excluded from pWin optimisation, but reason codes summarised separately.
            </div>
          </div>
        </div>

        <div>
          <div class="legend-title">Key Calculations (per account)</div>
          <ul class="calc-list">
            <li>Cloud ARR = estimatedCurrentCloudMRR x 12</li>
            <li>Total ARR = Cloud ARR + managedServicesARR + condenseARR</li>
            <li>Gross Margin (GM) = 7% (or gmAssumption if provided)</li>
            <li>LTV 3Y = Total ARR x GM x 3</li>
            <li>CAC (fallback) approx = (300k EUR / 30) x adjustment(MEDDIC)</li>
            <li>Payback (months) = CAC / (Total ARR x GM / 12)</li>
            <li>LTV/CAC = LTV 3Y / CAC</li>
            <li>pWin = 0.6 x MEDDIC_norm + 0.25 x InfraFit_norm + 0.15 x TierEase_norm</li>
            <li>BE Score raw = pWin x LTV 3Y / Payback</li>
            <li>BE Score display = BE Score raw normalised over non-cold accounts to 0-100</li>
          </ul>
        </div>
      </div>
    </section>

    <!-- GTM Motion Planner -->
    <section class="card">
      <div class="card-header gtm-header-row">
        <div class="card-title">
          GTM Motion Planner by Prospect Class
          <span class="pill">Clustered GTM motion + Propensity vs Opportunity</span>
        </div>
        <div class="gtm-controls">
          <span>Filter by class:</span>
          <select id="gtmClassFilter">
            <option value="all">All classes</option>
            <option value="Prime Land">Prime Land</option>
            <option value="Strategic Nurture">Strategic Nurture</option>
            <option value="Harvest / Opportunistic">Harvest / Opportunistic</option>
            <option value="Drop / Parking Lot">Drop / Parking Lot</option>
            <option value="Cold / Parking Lot">Cold / Parking Lot</option>
          </select>
        </div>
      </div>

      <div class="gtm-grid">
        <div>
          <div class="helper-text">
            Each row is a customer with its prospect class, economics and suggested GTM motion and cadence.
            Click headers (browser sort tools) or filter for specific bands.
          </div>
          <div class="table-wrapper">
            <table id="gtmTable">
              <thead>
                <tr>
                  <th>Prospect Class</th>
                  <th>Company</th>
                  <th>Segment</th>
                  <th>Total ARR</th>
                  <th>pWin</th>
                  <th>BE Score (0-100)</th>
                  <th>Payback (mo)</th>
                  <th>LTV/CAC</th>
                  <th>GTM Motion</th>
                  <th>Cadence</th>
                </tr>
              </thead>
              <tbody></tbody>
            </table>
          </div>
        </div>
        <div>
          <div class="chart-container">
            <canvas id="gtmScatterChart"></canvas>
          </div>
          <div class="helper-text">
            Y-axis: Propensity to acquire (pWin). X-axis: Opportunity size (Total ARR).
            Bubble size approx BE Score (0-100), colour = Prospect Class.
          </div>
        </div>
      </div>
    </section>

    <!-- Cold accounts reasons -->
    <section class="card">
      <div class="card-header">
        <div class="card-title">
          Cold Accounts &mdash; Top 5 Reasons
          <span class="pill">Explains why "cold" was tagged</span>
        </div>
      </div>
      <div class="helper-text">
        This table aggregates the main heuristics for accounts whose tier contains <code>cold</code> &mdash;
        low MEDDIC, weak ICP fit, small cloud spend, non-core segment, or generic "tagged cold" reasons.
      </div>
      <div class="table-wrapper">
        <table id="coldReasonsTable">
          <thead>
            <tr>
              <th>Reason</th>
              <th>Cold accounts</th>
              <th>Share of cold accounts</th>
              <th>Avg MEDDIC</th>
              <th>Avg ICP score</th>
              <th>Median cloud MRR</th>
              <th>Example accounts</th>
            </tr>
          </thead>
          <tbody></tbody>
        </table>
      </div>
    </section>
  </div>

  <script>
    // CONFIG
    var COLUMN_MAP = {
      company_name: "companyName",
      segment: "segment",
      priority_tier: "priorityTier",
      meddic_total: "meddicTotal",
      icp_score: "icpScore",
      cloud_mrr: "estimatedCurrentCloudMRR",
      managed_arr: "managedServicesARR",
      condense_arr: "condenseARR",
      gm_assumption: "gmAssumption",
      cac_estimate: "cacEstimate"
    };

    var DEFAULT_GM = 0.07;
    var DEFAULT_LIFETIME_YEARS = 3.0;

    var S_M_BUDGET = 300000;
    var S_M_CUSTOMERS = 30;
    var BASE_CAC_PER_ACCOUNT = S_M_BUDGET / S_M_CUSTOMERS;
    var CAC_MEDDIC_WEIGHT = 0.3;

    var parsedRows = [];
    var scoredRows = [];

    var scoreChartInstance = null;
    var scatterChartInstance = null;
    var gtmScatterChartInstance = null;

    function setStatus(msg) {
      var el = document.getElementById("status");
      if (el) el.textContent = msg;
    }

    function safeGet(row, logicalName, fallback) {
      if (fallback === undefined) fallback = null;
      var colName = COLUMN_MAP[logicalName];
      if (!colName) return fallback;
      var v = row[colName];
      return (v === undefined || v === null) ? fallback : v;
    }

    function toNumeric(value, fallback) {
      if (fallback === undefined) fallback = 0.0;
      if (value === undefined || value === null) return fallback;
      if (typeof value === "number" && !isNaN(value)) return value;
      var str = String(value);
      var cleaned = str.replace(/[^0-9.-]/g, "");
      var num = parseFloat(cleaned);
      return isNaN(num) ? fallback : num;
    }

    function normalizeArray(values) {
      var numeric = values.map(function(v) {
        var n = Number(v);
        return isNaN(n) ? NaN : n;
      });
      var filtered = numeric.filter(function(v) { return !isNaN(v); });
      if (filtered.length === 0) {
        return values.map(function() { return 0.5; });
      }
      var min = Math.min.apply(null, filtered);
      var max = Math.max.apply(null, filtered);
      if (min === max) {
        return values.map(function() { return 0.5; });
      }
      return numeric.map(function(v) {
        if (isNaN(v)) return 0.5;
        return (v - min) / (max - min);
      });
    }

    function tierToEase(tierValue) {
      if (typeof tierValue === "string") {
        var v = tierValue.trim().toUpperCase();
        var base;
        if (v.indexOf("T1") === 0) base = 1.0;
        else if (v.indexOf("T2") === 0) base = 0.85;
        else if (v.indexOf("T3") === 0) base = 0.7;
        else if (v.indexOf("WARM") >= 0) base = 0.6;
        else if (v.indexOf("COLD") >= 0) base = 0.1;
        else base = 0.4;

        if (v.indexOf("PILOT") >= 0 || v.indexOf("POC") >= 0) base -= 0.1;
        if (v.indexOf("RENEWAL") >= 0 || v.indexOf("EXPANSION") >= 0 || v.indexOf("LAND+EXPAND") >= 0) base += 0.1;

        if (base < 0) base = 0;
        if (base > 1) base = 1;
        return base;
      }
      return 0.4;
    }

    function isMobilitySegment(seg) {
      var segLower = (seg || "").toString().toLowerCase();
      var keywords = [
        "ev", "electric", "mobility", "fleet", "charging", "charge",
        "battery", "logistics", "transport", "delivery", "ride", "lease"
      ];
      for (var i = 0; i < keywords.length; i++) {
        if (segLower.indexOf(keywords[i]) >= 0) return true;
      }
      return false;
    }

    function formatCurrency(num) {
      if (num === null || num === undefined || isNaN(num)) return "—";
      if (!isFinite(num)) return "—";
      var abs = Math.abs(num);
      if (abs >= 1000000000) return (num / 1000000000).toFixed(1) + "B";
      if (abs >= 1000000) return (num / 1000000).toFixed(1) + "M";
      if (abs >= 1000) return (num / 1000).toFixed(1) + "k";
      return num.toFixed(0);
    }

    function formatMoney(num) {
      if (num === null || num === undefined || isNaN(num)) return "—";
      return "€" + formatCurrency(num);
    }

    function formatMonths(num) {
      if (num === null || num === undefined || isNaN(num)) return "—";
      if (!isFinite(num)) return "—";
      return num.toFixed(1);
    }

    function formatPercent(num) {
      if (num === null || num === undefined || isNaN(num)) return "—";
      return (num * 100).toFixed(1) + "%";
    }

    function formatRatio(num) {
      if (num === null || num === undefined || isNaN(num)) return "—";
      if (!isFinite(num)) return "—";
      return num.toFixed(1) + "x";
    }

    // CORE CALCULATIONS
    function computeBusinessEquations(rows) {
      if (!rows || !rows.length) return [];

      var meddicArray = [];
      var tierEaseArray = [];
      var infraFitArray = [];
      var icpArray = [];
      var indexArray = [];

      rows.forEach(function(row, idx) {
        var tierRaw = safeGet(row, "priority_tier", "");
        var tierStr = (tierRaw || "").toString().toUpperCase();

        // Mark cold accounts by tier text
        var isCold = tierStr.indexOf("COLD") !== -1;
        row.__isCold = isCold;

        // Cold rows are excluded from scoring arrays
        if (isCold) return;

        var meddic = toNumeric(safeGet(row, "meddic_total", NaN), NaN);
        meddicArray.push(meddic);

        var ease = tierToEase(tierRaw);
        tierEaseArray.push(ease);

        var seg = safeGet(row, "segment", "");
        var segLower = seg ? String(seg).toLowerCase() : "";
        var keywords = [
          "ev", "electric", "mobility", "fleet", "charging", "charge",
          "battery", "logistics", "transport", "delivery", "ride", "lease"
        ];
        var keywordScore = 0;
        keywords.forEach(function(k) {
          if (segLower.indexOf(k) >= 0) keywordScore += 1;
        });
        var cloudMRR = toNumeric(safeGet(row, "cloud_mrr", 0), 0);
        var logCloud = Math.log(1 + Math.max(cloudMRR, 0));
        var infraFitRaw = 2 * keywordScore + logCloud;
        infraFitArray.push(infraFitRaw);

        var icpRaw = toNumeric(safeGet(row, "icp_score", NaN), NaN);
        icpArray.push(icpRaw);

        indexArray.push(idx);
      });

      var meddicNormArr = normalizeArray(meddicArray);
      var tierEaseNormArr = normalizeArray(tierEaseArray);
      var infraFitNormArr = normalizeArray(infraFitArray);
      var icpNormArr = normalizeArray(icpArray);

      var meddicNormMap = {};
      var tierEaseNormMap = {};
      var infraFitNormMap = {};
      var icpNormMap = {};

      indexArray.forEach(function(idx, i) {
        meddicNormMap[idx] = meddicNormArr[i];
        tierEaseNormMap[idx] = tierEaseNormArr[i];
        infraFitNormMap[idx] = infraFitNormArr[i];
        icpNormMap[idx] = icpNormArr[i];
      });

      var scored = rows.map(function(row, idx) {
        var isCold = !!row.__isCold;

        var cloudMRR = toNumeric(safeGet(row, "cloud_mrr", 0), 0);
        var managedARR = toNumeric(safeGet(row, "managed_arr", 0), 0);
        var condenseARR = toNumeric(safeGet(row, "condense_arr", 0), 0);

        var gm = safeGet(row, "gm_assumption", null);
        gm = gm === null ? DEFAULT_GM : toNumeric(gm, DEFAULT_GM);
        if (gm === 0) gm = DEFAULT_GM;

        var cloudARR = cloudMRR * 12.0;
        var totalARR = cloudARR + managedARR + condenseARR;

        var ltv3Y = totalARR * gm * DEFAULT_LIFETIME_YEARS;

        var cacExisting = safeGet(row, "cac_estimate", null);
        var cac = cacExisting === null ? NaN : toNumeric(cacExisting, NaN);

        var meddicNormForCAC = meddicNormMap[idx];
        if (meddicNormForCAC === undefined || !isFinite(meddicNormForCAC)) {
          meddicNormForCAC = 0.5;
        }

        if (!isFinite(cac)) {
          var adjust = 1 - CAC_MEDDIC_WEIGHT * meddicNormForCAC;
          if (adjust < 0.3) adjust = 0.3;
          if (adjust > 1.0) adjust = 1.0;
          cac = BASE_CAC_PER_ACCOUNT * adjust;
        }

        var grossProfitYear1 = totalARR * gm;
        var monthlyGrossProfit = grossProfitYear1 / 12.0;
        var paybackMonths = cac / (monthlyGrossProfit || NaN);
        if (!isFinite(paybackMonths) || isNaN(paybackMonths)) {
          paybackMonths = 999.0;
        }

        var pWinClamped = 0;
        var businessEquationScore = 0;
        var riskLTV = 0;
        var ltvToCac = 0;
        var icpNorm = icpNormMap[idx] !== undefined ? icpNormMap[idx] : 0.5;

        if (!isCold) {
          var meddicNorm = meddicNormMap[idx] !== undefined ? meddicNormMap[idx] : 0.5;
          var infraFitNorm = infraFitNormMap[idx] !== undefined ? infraFitNormMap[idx] : 0.5;
          var tierEaseNorm = tierEaseNormMap[idx] !== undefined ? tierEaseNormMap[idx] : 0.5;

          var pWin =
            0.6 * meddicNorm +
            0.25 * infraFitNorm +
            0.15 * tierEaseNorm;
          if (pWin < 0) pWin = 0;
          if (pWin > 1) pWin = 1;
          pWinClamped = pWin;

          businessEquationScore = pWinClamped * ltv3Y / (paybackMonths || 1);
          if (!isFinite(businessEquationScore) || isNaN(businessEquationScore)) {
            businessEquationScore = 0;
          }

          riskLTV = pWinClamped * ltv3Y;
          ltvToCac = cac > 0 ? (ltv3Y / cac) : 0;
        }

        return {
          __isCold: isCold,
          __cloudARR: cloudARR,
          __totalARR: totalARR,
          __gm: gm,
          __ltv3Y: ltv3Y,
          __cac: cac,
          __paybackMonths: paybackMonths,
          __pWin: pWinClamped,
          __beScore: businessEquationScore,
          __riskLTV: riskLTV,
          __ltvToCac: ltvToCac,
          __icpNorm: icpNorm,
          __prospectClass: null,
          __prospectScore: null,
          __beScoreNorm100: 0,
          _raw: row
        };
      });

      return scored;
    }

    function normalizeBusinessScore(scored) {
      if (!scored || !scored.length) return;
      var active = scored.filter(function(r) { return !r.__isCold; });
      if (!active.length) {
        scored.forEach(function(r) { r.__beScoreNorm100 = 0; });
        return;
      }
      var beArr = active.map(function(r) {
        var v = r.__beScore;
        return (v !== undefined && isFinite(v)) ? v : 0;
      });
      var norm = normalizeArray(beArr);
      active.forEach(function(r, idx) {
        r.__beScoreNorm100 = norm[idx] * 100;
      });
      scored.forEach(function(r) {
        if (r.__isCold && r.__beScoreNorm100 === undefined) {
          r.__beScoreNorm100 = 0;
        }
      });
    }

    function applyProspectClasses(scored) {
      var active = scored.filter(function(r) { return !r.__isCold; });
      if (!active.length) {
        scored.forEach(function(r) {
          if (r.__isCold) r.__prospectClass = "Cold / Parking Lot";
          else r.__prospectClass = "Drop / Parking Lot";
        });
        return;
      }

      var econArr = active.map(function(r) {
        return (isFinite(r.__ltvToCac) ? r.__ltvToCac : 0);
      });
      var speedRawArr = active.map(function(r) {
        return (isFinite(r.__paybackMonths) ? -r.__paybackMonths : 0);
      });
      var winRawArr = active.map(function(r) {
        return (isFinite(r.__pWin) ? r.__pWin : 0);
      });
      var icpRawArr = active.map(function(r) {
        return (isFinite(r.__icpNorm) ? r.__icpNorm : 0);
      });

      var econNorm = normalizeArray(econArr);
      var speedNorm = normalizeArray(speedRawArr);
      var winNorm = normalizeArray(winRawArr);
      var icpNorm2 = normalizeArray(icpRawArr);

      active.forEach(function(r, idx) {
        var score =
          0.4 * econNorm[idx] +
          0.3 * speedNorm[idx] +
          0.2 * winNorm[idx] +
          0.1 * icpNorm2[idx];
        r.__prospectScore = score;
      });

      var scores = active.map(function(r) { return r.__prospectScore; }).filter(function(v) { return isFinite(v); });
      if (!scores.length) {
        scored.forEach(function(r) {
          if (r.__isCold) r.__prospectClass = "Cold / Parking Lot";
          else r.__prospectClass = "Drop / Parking Lot";
        });
        return;
      }

      var sortedScores = scores.slice().sort(function(a, b) { return a - b; });
      function quantile(q) {
        if (!sortedScores.length) return NaN;
        var pos = (sortedScores.length - 1) * q;
        var base = Math.floor(pos);
        var rest = pos - base;
        if (sortedScores[base + 1] !== undefined) {
          return sortedScores[base] + rest * (sortedScores[base + 1] - sortedScores[base]);
        }
        return sortedScores[base];
      }

      var q20 = quantile(0.2);
      var q50 = quantile(0.5);
      var q80 = quantile(0.8);

      scored.forEach(function(r) {
        if (r.__isCold) {
          r.__prospectClass = "Cold / Parking Lot";
          return;
        }
        var s = r.__prospectScore;
        if (!isFinite(s)) {
          r.__prospectClass = "Drop / Parking Lot";
          return;
        }
        if (s >= q80) r.__prospectClass = "Prime Land";
        else if (s >= q50) r.__prospectClass = "Strategic Nurture";
        else if (s >= q20) r.__prospectClass = "Harvest / Opportunistic";
        else r.__prospectClass = "Drop / Parking Lot";
      });
    }

    function updateSummary(scored) {
      var total = scored.length;
      var active = scored.filter(function(r) { return !r.__isCold; });
      var num = active.length;
      var cold = total - num;

      var totalOppEl = document.getElementById("totalOppDisplay");
      var nonColdEl = document.getElementById("numAccountsDisplay");
      var coldEl = document.getElementById("coldOppDisplay");
      var scenarioArrEl = document.getElementById("scenarioARR10Display");
      var scenarioLtvEl = document.getElementById("scenarioLTV10Display");
      var scenarioRiskEl = document.getElementById("scenarioRiskLTV10Display");

      if (totalOppEl) totalOppEl.textContent = total || "—";
      if (nonColdEl) nonColdEl.textContent = num || "—";
      if (coldEl) coldEl.textContent = cold || "—";

      if (!num) {
        document.getElementById("totalARRDisplay").textContent = "—";
        document.getElementById("totalLTVDisplay").textContent = "—";
        document.getElementById("riskLTVDisplay").textContent = "—";
        document.getElementById("medianPaybackDisplay").textContent = "—";
        document.getElementById("medianPWinDisplay").textContent = "—";
        if (scenarioArrEl) scenarioArrEl.textContent = "—";
        if (scenarioLtvEl) scenarioLtvEl.textContent = "—";
        if (scenarioRiskEl) scenarioRiskEl.textContent = "—";
        return;
      }

      var totalARR = active.reduce(function(sum, r) { return sum + (r.__totalARR || 0); }, 0);
      var totalLTV = active.reduce(function(sum, r) { return sum + (r.__ltv3Y || 0); }, 0);
      var riskLTV = active.reduce(function(sum, r) { return sum + (r.__riskLTV || 0); }, 0);

      function median(arr) {
        if (!arr.length) return NaN;
        var sorted = arr.slice().sort(function(a, b) { return a - b; });
        var mid = Math.floor(sorted.length / 2);
        return sorted.length % 2 === 0
          ? (sorted[mid - 1] + sorted[mid]) / 2
          : sorted[mid];
      }

      var paybacks = active.map(function(r) { return r.__paybackMonths; }).filter(function(v) { return isFinite(v); });
      var pWins = active.map(function(r) { return r.__pWin; }).filter(function(v) { return isFinite(v); });

      document.getElementById("totalARRDisplay").textContent = formatMoney(totalARR);
      document.getElementById("totalLTVDisplay").textContent = formatMoney(totalLTV);
      document.getElementById("riskLTVDisplay").textContent = formatMoney(riskLTV);
      document.getElementById("medianPaybackDisplay").textContent = formatMonths(median(paybacks));
      document.getElementById("medianPWinDisplay").textContent = formatPercent(median(pWins));

      var hitRate = 0.10;
      var scenarioARR = totalARR * hitRate;
      var scenarioLTV = totalLTV * hitRate;
      var scenarioRiskLTV = riskLTV * hitRate;

      if (scenarioArrEl) scenarioArrEl.textContent = formatMoney(scenarioARR);
      if (scenarioLtvEl) scenarioLtvEl.textContent = formatMoney(scenarioLTV);
      if (scenarioRiskEl) scenarioRiskEl.textContent = formatMoney(scenarioRiskLTV);
    }

    function updateTable(scored) {
      var tbody = document.querySelector("#resultsTable tbody");
      if (!tbody) return;
      tbody.innerHTML = "";

      var sorted = scored.slice().sort(function(a, b) {
        if (a.__isCold !== b.__isCold) {
          return a.__isCold ? 1 : -1;
        }
        return (b.__beScoreNorm100 || 0) - (a.__beScoreNorm100 || 0);
      });

      var top = sorted.slice(0, 50);

      top.forEach(function(row) {
        var tr = document.createElement("tr");
        var raw = row._raw || {};

        function addTd(text) {
          var td = document.createElement("td");
          td.textContent = text;
          tr.appendChild(td);
        }

        var company = safeGet(raw, "company_name", "") || "—";
        var segment = safeGet(raw, "segment", "") || "—";
        var tier = safeGet(raw, "priority_tier", "") || "—";
        var prospectClass = row.__prospectClass || "Drop / Parking Lot";

        addTd(company);
        addTd(segment);

        var tdTier = document.createElement("td");
        var spanTier = document.createElement("span");
        spanTier.textContent = tier;
        var t = tier.toString().toUpperCase();
        var tierClass;
        if (t.indexOf("COLD") >= 0) tierClass = "badge-other";
        else if (t.indexOf("T1") === 0) tierClass = "badge-t1";
        else if (t.indexOf("T2") === 0) tierClass = "badge-t2";
        else if (t.indexOf("T3") === 0) tierClass = "badge-t3";
        else tierClass = "badge-other";
        spanTier.className = "badge " + tierClass;
        tdTier.appendChild(spanTier);
        tr.appendChild(tdTier);

        var tdClass = document.createElement("td");
        var spanClass = document.createElement("span");
        spanClass.textContent = prospectClass;
        var c = prospectClass.toLowerCase();
        var pcClass;
        if (c.indexOf("prime land") === 0) pcClass = "badge-prime";
        else if (c.indexOf("strategic nurture") === 0) pcClass = "badge-strategic";
        else if (c.indexOf("harvest") === 0) pcClass = "badge-harvest";
        else if (c.indexOf("cold") >= 0) pcClass = "badge-drop";
        else pcClass = "badge-drop";
        spanClass.className = "badge-class " + pcClass;
        tdClass.appendChild(spanClass);
        tr.appendChild(tdClass);

        function createTd(val, formatter) {
          var td = document.createElement("td");
          td.textContent = formatter(val);
          return td;
        }

        tr.appendChild(createTd(row.__cloudARR, formatMoney));
        tr.appendChild(createTd(row.__totalARR, formatMoney));
        tr.appendChild(createTd(row.__ltv3Y, formatMoney));
        tr.appendChild(createTd(row.__cac, formatMoney));
        tr.appendChild(createTd(row.__paybackMonths, formatMonths));
        tr.appendChild(createTd(row.__pWin, formatPercent));
        tr.appendChild(createTd(row.__riskLTV, formatMoney));
        tr.appendChild(createTd(row.__ltvToCac, formatRatio));
        tr.appendChild(createTd(row.__beScoreNorm100, function(v) {
          if (v === null || v === undefined || isNaN(v)) return "—";
          return Number(v).toFixed(1);
        }));

        tbody.appendChild(tr);
      });
    }

    function updateScoreChart(scored) {
      var canvas = document.getElementById("scoreChart");
      if (!canvas) return;
      var ctx = canvas.getContext("2d");

      var active = scored.filter(function(r) { return !r.__isCold; });
      var top10 = active.slice().sort(function(a, b) {
        return (b.__beScoreNorm100 || 0) - (a.__beScoreNorm100 || 0);
      }).slice(0, 10);

      var labels = top10.map(function(r) {
        var raw = r._raw || {};
        var name = safeGet(raw, "company_name", "") || "—";
        return name.slice(0, 18);
      });
      var data = top10.map(function(r) { return r.__beScoreNorm100 || 0; });

      if (scoreChartInstance) scoreChartInstance.destroy();

      scoreChartInstance = new Chart(ctx, {
        type: "bar",
        data: {
          labels: labels,
          datasets: [
            {
              label: "Business Equation Score (0-100)",
              data: data
            }
          ]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: {
            legend: { display: false },
            tooltip: {
              callbacks: {
                label: function(context) {
                  return "Score: " + context.parsed.y.toFixed(1);
                }
              }
            },
            title: {
              display: true,
              text: "Top 10 Accounts by Normalised BE Score (0-100)"
            }
          },
          scales: {
            x: {
              ticks: { color: "#6b7280", font: { size: 10 } },
              grid: { display: false }
            },
            y: {
              ticks: { color: "#6b7280", font: { size: 10 } },
              grid: { color: "#e5e7eb" },
              suggestedMin: 0,
              suggestedMax: 100
            }
          }
        }
      });
    }

    function updateScatterChart(scored) {
      var canvas = document.getElementById("scatterChart");
      if (!canvas) return;
      var ctx = canvas.getContext("2d");

      var active = scored.filter(function(r) { return !r.__isCold; });
      var top30 = active.slice().sort(function(a, b) {
        return (b.__beScoreNorm100 || 0) - (a.__beScoreNorm100 || 0);
      }).slice(0, 30);

      var points = top30.map(function(r) {
        var raw = r._raw || {};
        var pc = r.__prospectClass || "";
        var c = pc.toLowerCase();
        var bg, border;
        if (c.indexOf("prime land") === 0) {
          bg = "rgba(21, 128, 61, 0.6)";
          border = "rgba(21, 128, 61, 0.9)";
        } else if (c.indexOf("strategic nurture") === 0) {
          bg = "rgba(217, 119, 6, 0.6)";
          border = "rgba(217, 119, 6, 0.9)";
        } else if (c.indexOf("harvest") === 0) {
          bg = "rgba(37, 99, 235, 0.6)";
          border = "rgba(37, 99, 235, 0.9)";
        } else {
          bg = "rgba(75, 85, 99, 0.5)";
          border = "rgba(75, 85, 99, 0.9)";
        }
        var name = safeGet(raw, "company_name", "") || "—";
        return {
          x: r.__paybackMonths || 0,
          y: r.__ltv3Y || 0,
          r: 4 + (r.__pWin || 0) * 6,
          label: name,
          prospectClass: pc,
          backgroundColor: bg,
          borderColor: border
        };
      });

      if (scatterChartInstance) scatterChartInstance.destroy();

      scatterChartInstance = new Chart(ctx, {
        type: "bubble",
        data: {
          datasets: [
            {
              label: "Accounts",
              data: points,
              backgroundColor: points.map(function(p) { return p.backgroundColor; }),
              borderColor: points.map(function(p) { return p.borderColor; }),
              borderWidth: 1
            }
          ]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: {
            legend: { display: false },
            tooltip: {
              callbacks: {
                label: function(context) {
                  var d = context.raw;
                  return [
                    d.label || "—",
                    "Class: " + (d.prospectClass || "—"),
                    "Payback: " + formatMonths(d.x) + " mo",
                    "LTV 3Y: " + formatMoney(d.y),
                    "Bubble approx pWin"
                  ];
                }
              }
            },
            title: {
              display: true,
              text: "LTV vs Payback (Bubble approx pWin, Colour = Prospect Class)"
            }
          },
          scales: {
            x: {
              title: { display: true, text: "Payback (months)", color: "#6b7280" },
              ticks: {
                color: "#6b7280",
                font: { size: 10 },
                callback: function(value) { return formatMonths(value); }
              },
              grid: { color: "#e5e7eb" }
            },
            y: {
              title: { display: true, text: "LTV 3Y (EUR, GM)", color: "#6b7280" },
              ticks: {
                color: "#6b7280",
                font: { size: 10 },
                callback: function(value) { return formatCurrency(value); }
              },
              grid: { color: "#e5e7eb" }
            }
          }
        }
      });
    }

    function gtmMotionForClass(prospectClass) {
      var c = (prospectClass || "").toLowerCase();
      if (c.indexOf("prime land") === 0) {
        return {
          motion: "High-touch land plus expand (exec sponsorship, SE-heavy POC where needed)",
          cadence: "Weekly AE plus SE touch, monthly exec check-in, strong ABM"
        };
      }
      if (c.indexOf("strategic nurture") === 0) {
        return {
          motion: "Co-innovation or lighthouse play (design partner, roadmap alignment)",
          cadence: "Bi-weekly deep dives, quarterly exec reviews"
        };
      }
      if (c.indexOf("harvest") === 0) {
        return {
          motion: "Playbook-led velocity deals (packaged offers, partner-led where possible)",
          cadence: "Standard sales cycle, templated proposals"
        };
      }
      if (c.indexOf("cold") >= 0) {
        return {
          motion: "Marketing-only nurture (content, webinars, watchlist for new signals)",
          cadence: "Automated sequences, periodic scoring refresh"
        };
      }
      return {
        motion: "Low-touch reactive or inbound-driven (respond on strong signals only)",
        cadence: "Light-touch outbound, quarterly check-ins"
      };
    }

    function buildGtmRows(scored) {
      return scored.map(function(r) {
        var raw = r._raw || {};
        var pc = r.__prospectClass || (r.__isCold ? "Cold / Parking Lot" : "Drop / Parking Lot");
        var motionCfg = gtmMotionForClass(pc);
        return {
          prospectClass: pc,
          company: safeGet(raw, "company_name", "") || "—",
          segment: safeGet(raw, "segment", "") || "—",
          totalARR: r.__totalARR || 0,
          pWin: r.__pWin || 0,
          beScore: r.__beScoreNorm100 || 0,
          payback: r.__paybackMonths || NaN,
          ltvToCac: r.__ltvToCac || 0,
          motion: motionCfg.motion,
          cadence: motionCfg.cadence
        };
      });
    }

    function renderGtmTableAndChart(scored) {
      var tableBody = document.querySelector("#gtmTable tbody");
      var filterEl = document.getElementById("gtmClassFilter");
      var canvas = document.getElementById("gtmScatterChart");
      if (!tableBody || !filterEl || !canvas) {
        if (tableBody) tableBody.innerHTML = "";
        if (gtmScatterChartInstance) {
          gtmScatterChartInstance.destroy();
          gtmScatterChartInstance = null;
        }
        return;
      }

      var allRows = buildGtmRows(scored);
      var filterVal = filterEl.value || "all";

      var rows = allRows.filter(function(r) {
        if (filterVal === "all") return true;
        return r.prospectClass === filterVal;
      });

      tableBody.innerHTML = "";
      var maxRows = 80;
      rows.slice(0, maxRows).forEach(function(r) {
        var tr = document.createElement("tr");
        function addTd(text) {
          var td = document.createElement("td");
          td.textContent = text;
          tr.appendChild(td);
        }
        addTd(r.prospectClass);
        addTd(r.company);
        addTd(r.segment);
        addTd(formatMoney(r.totalARR));
        addTd(formatPercent(r.pWin));
        addTd(isNaN(r.beScore) ? "—" : r.beScore.toFixed(1));
        addTd(formatMonths(r.payback));
        addTd(formatRatio(r.ltvToCac));
        addTd(r.motion);
        addTd(r.cadence);
        tableBody.appendChild(tr);
      });

      var ctx = canvas.getContext("2d");
      var points = rows.map(function(r) {
        var c = r.prospectClass.toLowerCase();
        var bg, border;
        if (c.indexOf("prime land") === 0) {
          bg = "rgba(21, 128, 61, 0.6)";
          border = "rgba(21, 128, 61, 0.9)";
        } else if (c.indexOf("strategic nurture") === 0) {
          bg = "rgba(217, 119, 6, 0.6)";
          border = "rgba(217, 119, 6, 0.9)";
        } else if (c.indexOf("harvest") === 0) {
          bg = "rgba(37, 99, 235, 0.6)";
          border = "rgba(37, 99, 235, 0.9)";
        } else if (c.indexOf("cold") >= 0) {
          bg = "rgba(148, 163, 184, 0.6)";
          border = "rgba(148, 163, 184, 0.9)";
        } else {
          bg = "rgba(75, 85, 99, 0.6)";
          border = "rgba(75, 85, 99, 0.9)";
        }
        return {
          x: r.totalARR || 0,
          y: r.pWin || 0,
          r: 4 + (r.beScore || 0) / 20,
          label: r.company,
          prospectClass: r.prospectClass,
          backgroundColor: bg,
          borderColor: border
        };
      });

      if (gtmScatterChartInstance) gtmScatterChartInstance.destroy();

      gtmScatterChartInstance = new Chart(ctx, {
        type: "bubble",
        data: {
          datasets: [
            {
              label: "Accounts",
              data: points,
              backgroundColor: points.map(function(p) { return p.backgroundColor; }),
              borderColor: points.map(function(p) { return p.borderColor; }),
              borderWidth: 1
            }
          ]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: {
            legend: { display: false },
            tooltip: {
              callbacks: {
                label: function(context) {
                  var d = context.raw;
                  return [
                    d.label || "—",
                    "Class: " + (d.prospectClass || "—"),
                    "Opp Size: " + formatMoney(d.x),
                    "Propensity: " + formatPercent(d.y),
                    "Bubble approx BE Score (0-100)"
                  ];
                }
              }
            },
            title: {
              display: true,
              text: "Propensity to Acquire vs Size of Opportunity"
            }
          },
          scales: {
            x: {
              title: { display: true, text: "Available Opportunity (Total ARR, EUR)", color: "#6b7280" },
              ticks: {
                color: "#6b7280",
                font: { size: 10 },
                callback: function(value) { return formatCurrency(value); }
              },
              grid: { color: "#e5e7eb" }
            },
            y: {
              title: { display: true, text: "Propensity to Acquire (pWin)", color: "#6b7280" },
              ticks: {
                color: "#6b7280",
                font: { size: 10 },
                callback: function(value) {
                  return (value * 100).toFixed(0) + "%";
                }
              },
              min: 0,
              max: 1,
              grid: { color: "#e5e7eb" }
            }
          }
        }
      });
    }

    function classifyColdReason(r) {
      var raw = r._raw || {};
      var tierRaw = safeGet(raw, "priority_tier", "");
      var tierStr = (tierRaw || "").toString().toUpperCase();
      var meddic = toNumeric(safeGet(raw, "meddic_total", NaN), NaN);
      var icp = toNumeric(safeGet(raw, "icp_score", NaN), NaN);
      var cloudMRR = toNumeric(safeGet(raw, "cloud_mrr", 0), 0);
      var seg = safeGet(raw, "segment", "") || "";

      if (!isFinite(meddic) || meddic <= 0) {
        return "No or missing MEDDIC information";
      }
      if (meddic < 30) {
        return "Low MEDDIC qualification score";
      }
      if (cloudMRR > 0 && cloudMRR < 3000) {
        return "Small current cloud spend / low budget today";
      }
      if (!isFinite(icp) || icp < 50) {
        return "Weak ICP fit vs target profile";
      }
      if (!isMobilitySegment(seg)) {
        return "Non-core segment vs EV / mobility focus";
      }
      if (tierStr.indexOf("PILOT") >= 0 || tierStr.indexOf("POC") >= 0) {
        return "Cold tagged during pilot / POC stage";
      }
      return "Tagged cold by sales / no recent engagement";
    }

    function updateColdReasonsTable(scored) {
      var tbody = document.querySelector("#coldReasonsTable tbody");
      if (!tbody) return;
      tbody.innerHTML = "";

      var cold = scored.filter(function(r) { return r.__isCold; });
      if (!cold.length) {
        var trEmpty = document.createElement("tr");
        var tdEmpty = document.createElement("td");
        tdEmpty.colSpan = 7;
        tdEmpty.textContent = "No cold accounts in the current sheet.";
        trEmpty.appendChild(tdEmpty);
        tbody.appendChild(trEmpty);
        return;
      }

      // build stats per reason
      var stats = {};
      cold.forEach(function(r) {
        var raw = r._raw || {};
        var reason = classifyColdReason(r);
        if (!stats[reason]) {
          stats[reason] = {
            count: 0,
            meddic: [],
            icp: [],
            cloudMRR: [],
            examples: []
          };
        }
        var s = stats[reason];
        s.count += 1;

        var meddic = toNumeric(safeGet(raw, "meddic_total", NaN), NaN);
        if (isFinite(meddic)) s.meddic.push(meddic);

        var icp = toNumeric(safeGet(raw, "icp_score", NaN), NaN);
        if (isFinite(icp)) s.icp.push(icp);

        var cloudMRR = toNumeric(safeGet(raw, "cloud_mrr", NaN), NaN);
        if (isFinite(cloudMRR)) s.cloudMRR.push(cloudMRR);

        var company = safeGet(raw, "company_name", "") || "—";
        if (company && s.examples.indexOf(company) === -1 && s.examples.length < 3) {
          s.examples.push(company);
        }
      });

      function mean(arr) {
        if (!arr.length) return NaN;
        var sum = 0;
        for (var i = 0; i < arr.length; i++) sum += arr[i];
        return sum / arr.length;
      }

      function medianNum(arr) {
        if (!arr.length) return NaN;
        var sorted = arr.slice().sort(function(a, b) { return a - b; });
        var mid = Math.floor(sorted.length / 2);
        if (sorted.length % 2 === 0) {
          return (sorted[mid - 1] + sorted[mid]) / 2;
        }
        return sorted[mid];
      }

      var totalCold = cold.length;
      var rows = Object.keys(stats).map(function(reason) {
        var s = stats[reason];
        return {
          reason: reason,
          count: s.count,
          share: s.count / totalCold,
          avgMeddic: mean(s.meddic),
          avgIcp: mean(s.icp),
          medianCloudMRR: medianNum(s.cloudMRR),
          examples: s.examples
        };
      });

      rows.sort(function(a, b) { return b.count - a.count; });
      rows = rows.slice(0, 5);

      rows.forEach(function(r) {
        var tr = document.createElement("tr");
        function add(text) {
          var td = document.createElement("td");
          td.textContent = text;
          tr.appendChild(td);
        }
        add(r.reason);
        add(r.count);
        add((r.share * 100).toFixed(1) + "%");
        add(isNaN(r.avgMeddic) ? "—" : r.avgMeddic.toFixed(1));
        add(isNaN(r.avgIcp) ? "—" : r.avgIcp.toFixed(1));
        add(isNaN(r.medianCloudMRR) ? "—" : formatMoney(r.medianCloudMRR));
        add(r.examples && r.examples.length ? r.examples.join(", ") : "—");
        tbody.appendChild(tr);
      });
    }

    // WIRE
    window.addEventListener("load", function() {
      var fileInput = document.getElementById("fileInput");
      var analyzeBtn = document.getElementById("analyzeBtn");

      if (!fileInput || !analyzeBtn) {
        console.error("fileInput or analyzeBtn not found");
        return;
      }

      fileInput.addEventListener("change", function() {
        if (fileInput.files && fileInput.files[0]) {
          setStatus("Selected file: " + fileInput.files[0].name);
          analyzeBtn.disabled = false;
        } else {
          setStatus("Waiting for file...");
          analyzeBtn.disabled = true;
        }
      });

      analyzeBtn.addEventListener("click", function() {
        if (!fileInput.files || !fileInput.files[0]) {
          setStatus("Please select an XLS/XLSX file first.");
          return;
        }

        var file = fileInput.files[0];
        var reader = new FileReader();

        reader.onload = function(e) {
          try {
            if (typeof XLSX === "undefined") {
              setStatus("Error: XLSX library is not loaded. Check if the CDN is reachable.");
              return;
            }

            var data = e.target.result;
            var workbook = XLSX.read(data, { type: "array" });
            var sheetName = workbook.SheetNames[0];
            var worksheet = workbook.Sheets[sheetName];
            var json = XLSX.utils.sheet_to_json(worksheet, { defval: null });

            parsedRows = json;
            setStatus('Loaded ' + parsedRows.length + ' rows from sheet "' + sheetName + '". Computing metrics...');

            var rawScored = computeBusinessEquations(parsedRows);
            rawScored.forEach(function(r, i) {
              r._raw = parsedRows[i];
            });

            scoredRows = rawScored;
            applyProspectClasses(scoredRows);
            normalizeBusinessScore(scoredRows);

            updateSummary(scoredRows);
            updateTable(scoredRows);
            updateScoreChart(scoredRows);
            updateScatterChart(scoredRows);
            renderGtmTableAndChart(scoredRows);
            updateColdReasonsTable(scoredRows);

            var activeCount = scoredRows.filter(function(r) { return !r.__isCold; }).length;
            var coldCount = scoredRows.length - activeCount;
            setStatus(
              "Analysis complete: " +
              scoredRows.length + " opportunities; " +
              activeCount + " non-cold, " +
              coldCount + " cold."
            );
          } catch (err) {
            console.error(err);
            var msg = (err && err.message) ? err.message : String(err);
            setStatus("Error reading/parsing Excel: " + msg);
          }
        };

        reader.onerror = function() {
          setStatus("Error reading the file (FileReader error).");
        };

        reader.readAsArrayBuffer(file);
      });

      var gtmFilter = document.getElementById("gtmClassFilter");
      if (gtmFilter) {
        gtmFilter.addEventListener("change", function() {
          if (scoredRows && scoredRows.length) {
            renderGtmTableAndChart(scoredRows);
          }
        });
      }
    });
  </script>
</body>
</html>
"""

    with open(output_path, "w", encoding="utf-8") as f:
        f.write(html_content)

    print(f"HTML classifier written to: {output_path}")
    print("Open this file in your browser and upload your ICP XLS/XLSX there.")

if __name__ == "__main__":
    main()
