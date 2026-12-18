df = pd.read_excel('Copy of personal_expenses.xlsx')
df['date'] = pd.to_datetime(df['date']).dt.strftime('%Y-%m-%d')
print("Types:", df['type'].value_counts().to_dict())
print("Categories:", df['category'].value_counts().to_dict())
print("Payment methods:", df['payment_method'].value_counts().to_dict())
print("Months:", sorted(df['date'].str[:7].unique().tolist()))
print("Nulls:", df.isnull().sum().to_dict())

# Compute monthly summary by type
df['month'] = df['date'].str[:7]
summary = df.groupby(['month', 'type'])['amount'].sum().unstack(fill_value=0)
print("\nMonthly summary:\n", summary)

# Expense by category per month
cat_summary = df[df['type'] == 'Expense'].groupby(['category', 'month'])['amount'].sum().unstack(fill_value=0)
print("\nExpense by category:\n", cat_summary)

# Save embedded JSON for verification
records = df[['date', 'description', 'category', 'amount', 'type', 'payment_method']].to_dict(orient='records')
json_str = json.dumps(records)
print(f"\nTotal records: {len(records)}")

# Build the complete self-contained HTML file
html_content = f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Personal Finance Tracker</title>
  <style>
    :root {{
      --bg: #f6f7f5;
      --surface: #ffffff;
      --surface-alt: #f0f2ee;
      --ink: #1b2420;
      --muted: #5e6b64;
      --accent: #1f6f54;
      --accent-soft: #e6f2ed;
      --warn: #b4690e;
      --warn-soft: #fdf3e6;
      --danger: #b83227;
      --danger-soft: #fdeceb;
      --border: #dfe5e0;
      --radius: 14px;
      --shadow: 0 2px 10px rgba(27, 36, 32, 0.05);
    }}
    * {{ box-sizing: border-box; }}
    body {{
      margin: 0;
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Helvetica, Arial, sans-serif;
      background: var(--bg);
      color: var(--ink);
      line-height: 1.45;
      -webkit-font-smoothing: antialiased;
    }}
    .app {{
      max-width: 960px;
      margin: 0 auto;
      padding: 16px 16px 48px;
    }}
    header {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
      margin-bottom: 14px;
    }}
    .brand h1 {{
      margin: 0;
      font-size: 1.35rem;
      font-weight: 700;
      letter-spacing: -0.02em;
    }}
    .brand p {{
      margin: 2px 0 0;
      font-size: 0.85rem;
      color: var(--muted);
    }}
    .controls {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 8px;
    }}
    select, input, button {{
      font-family: inherit;
      font-size: 0.9rem;
      border-radius: 10px;
      border: 1px solid var(--border);
      background: var(--surface);
      color: var(--ink);
      padding: 8px 12px;
    }}
    button {{
      cursor: pointer;
      font-weight: 600;
      transition: background 0.15s ease, transform 0.05s ease;
    }}
    button:active {{ transform: scale(0.98); }}
    button.primary {{
      background: var(--accent);
      color: #fff;
      border-color: var(--accent);
    }}
    button.ghost {{
      background: var(--surface-alt);
      border-color: transparent;
    }}
    button.danger-text {{
      color: var(--danger);
      background: transparent;
      border-color: transparent;
      padding: 4px 8px;
      font-size: 0.82rem;
    }}
    .tabs {{
      display: flex;
      gap: 6px;
      overflow-x: auto;
      padding-bottom: 4px;
      margin-bottom: 16px;
      scrollbar-width: none;
    }}
    .tabs::-webkit-scrollbar {{ display: none; }}
    .tab-btn {{
      flex: 0 0 auto;
      background: var(--surface);
      border: 1px solid var(--border);
      color: var(--muted);
      padding: 9px 14px;
      border-radius: 999px;
      font-size: 0.88rem;
      font-weight: 600;
    }}
    .tab-btn.active {{
      background: var(--ink);
      color: #fff;
      border-color: var(--ink);
    }}
    .panel {{ display: none; }}
    .panel.active {{ display: block; }}
    .grid-4 {{
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(190px, 1fr));
      gap: 12px;
      margin-bottom: 14px;
    }}
    .card {{
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: var(--radius);
      padding: 16px;
      box-shadow: var(--shadow);
      margin-bottom: 14px;
    }}
    .kpi-label {{
      font-size: 0.78rem;
      text-transform: uppercase;
      letter-spacing: 0.04em;
      color: var(--muted);
      font-weight: 600;
    }}
    .kpi-value {{
      font-size: 1.45rem;
      font-weight: 700;
      margin-top: 6px;
      font-variant-numeric: tabular-nums;
    }}
    .kpi-sub {{
      font-size: 0.82rem;
      color: var(--muted);
      margin-top: 4px;
    }}
    .insight-box {{
      background: var(--accent-soft);
      border: 1px solid #cce3d9;
      color: #154e3b;
      border-radius: var(--radius);
      padding: 14px 16px;
      font-size: 0.95rem;
      font-weight: 500;
    }}
    .form-grid {{
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(150px, 1fr));
      gap: 10px;
      margin-bottom: 12px;
    }}
    .field label {{
      display: block;
      font-size: 0.78rem;
      color: var(--muted);
      margin-bottom: 4px;
      font-weight: 600;
    }}
    .field input, .field select {{
      width: 100%;
    }}
    .filter-row {{
      display: flex;
      flex-wrap: wrap;
      gap: 8px;
      margin-bottom: 14px;
    }}
    .filter-row input {{ flex: 1 1 200px; }}
    .date-group {{ margin-bottom: 16px; }}
    .date-header {{
      font-size: 0.84rem;
      font-weight: 700;
      color: var(--muted);
      padding: 6px 2px;
      border-bottom: 1px solid var(--border);
      display: flex;
      justify-content: space-between;
    }}
    .tx-row {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
      padding: 11px 4px;
      border-bottom: 1px solid var(--surface-alt);
    }}
    .tx-main {{ min-width: 0; flex: 1; }}
    .tx-title {{ font-weight: 600; font-size: 0.94rem; }}
    .tx-meta {{ font-size: 0.78rem; color: var(--muted); }}
    .tx-right {{
      display: flex;
      align-items: center;
      gap: 10px;
      white-space: nowrap;
      font-variant-numeric: tabular-nums;
    }}
    .amt-income {{ color: var(--accent); font-weight: 700; }}
    .amt-expense {{ color: var(--ink); font-weight: 700; }}
    .amt-transfer {{ color: var(--muted); font-weight: 600; }}
    .budget-item {{
      padding: 12px 0;
      border-bottom: 1px solid var(--surface-alt);
    }}
    .budget-item:last-child {{ border-bottom: none; }}
    .budget-top {{
      display: flex;
      flex-wrap: wrap;
      justify-content: space-between;
      align-items: center;
      gap: 8px;
      margin-bottom: 6px;
    }}
    .badge {{
      font-size: 0.75rem;
      font-weight: 700;
      padding: 3px 9px;
      border-radius: 999px;
    }}
    .b-healthy {{ background: var(--accent-soft); color: var(--accent); }}
    .b-close {{ background: var(--warn-soft); color: var(--warn); }}
    .b-almost {{ background: #fff0e5; color: #9c3d00; }}
    .b-over {{ background: var(--danger-soft); color: var(--danger); }}
    .progress-track {{
      height: 9px;
      background: var(--surface-alt);
      border-radius: 999px;
      overflow: hidden;
    }}
    .progress-fill {{
      height: 100%;
      border-radius: 999px;
      transition: width 0.25s ease;
    }}
    .budget-edit {{
      display: flex;
      align-items: center;
      gap: 6px;
      font-size: 0.82rem;
      color: var(--muted);
    }}
    .budget-edit input {{
      width: 96px;
      padding: 5px 8px;
      font-size: 0.84rem;
    }}
    .chart-wrap {{ width: 100%; overflow-x: auto; }}
    .insight-list {{ margin: 0; padding-left: 18px; }}
    .insight-list li {{ margin-bottom: 8px; }}
    textarea {{
      width: 100%;
      min-height: 220px;
      border-radius: var(--radius);
      border: 1px solid var(--border);
      background: var(--surface-alt);
      padding: 14px;
      font-family: ui-monospace, SFMono-Regular, Menlo, monospace;
      font-size: 0.86rem;
      line-height: 1.5;
      color: var(--ink);
      resize: vertical;
    }}
    .footer-note {{
      margin-top: 24px;
      text-align: center;
      font-size: 0.82rem;
      color: var(--muted);
    }}
    .hint {{
      font-size: 0.78rem;
      color: var(--accent);
      margin-top: 4px;
      min-height: 1.1em;
    }}
  </style>
</head>
<body>
  <div class="app">
    <header>
      <div class="brand">
        <h1>Personal Finance Tracker</h1>
        <p>Calm monthly money view in Indian Rupees (₹)</p>
      </div>
      <div class="controls">
        <select id="monthSelect" aria-label="Select month"></select>
        <label class="ghost" style="padding:8px 12px;border-radius:10px;cursor:pointer;font-size:0.88rem;font-weight:600;">
          Upload CSV
          <input type="file" id="csvUpload" accept=".csv,text/csv" style="display:none;" />
        </label>
        <button class="ghost" id="resetBtn" title="Restore built-in sample data">Reset Data</button>
      </div>
    </header>

    <nav class="tabs" role="tablist">
      <button class="tab-btn active" data-tab="home">Home</button>
      <button class="tab-btn" data-tab="transactions">Transactions</button>
      <button class="tab-btn" data-tab="budgets">Budgets</button>
      <button class="tab-btn" data-tab="insights">Insights</button>
      <button class="tab-btn" data-tab="ask-ai">Ask AI</button>
    </nav>

    <!-- HOME -->
    <section id="panel-home" class="panel active">
      <div class="grid-4">
        <div class="card">
          <div class="kpi-label">Income</div>
          <div class="kpi-value" id="kpiIncome">₹0</div>
          <div class="kpi-sub" id="kpiIncomeSub">Excludes transfers</div>
        </div>
        <div class="card">
          <div class="kpi-label">Spent</div>
          <div class="kpi-value" id="kpiSpent">₹0</div>
          <div class="kpi-sub" id="kpiTransfersSub">Transfers: ₹0</div>
        </div>
        <div class="card">
          <div class="kpi-label">Saved</div>
          <div class="kpi-value" id="kpiSaved">₹0</div>
          <div class="kpi-sub">Income − Expenses</div>
        </div>
        <div class="card">
          <div class="kpi-label">Savings Rate</div>
          <div class="kpi-value" id="kpiRate">0.0%</div>
          <div class="kpi-sub">(Saved ÷ Income) × 100</div>
        </div>
      </div>
      <div class="insight-box" id="homeInsight">Loading insight…</div>
    </section>

    <!-- TRANSACTIONS -->
    <section id="panel-transactions" class="panel">
      <div class="card">
        <h3 style="margin:0 0 12px;font-size:1rem;">Add Transaction</h3>
        <form id="txForm">
          <div class="form-grid">
            <div class="field">
              <label for="txDate">Date</label>
              <input type="date" id="txDate" required />
            </div>
            <div class="field">
              <label for="txDesc">Description</label>
              <input type="text" id="txDesc" placeholder="e.g. Swiggy, Uber, Netflix" required />
              <div class="hint" id="autoSuggestHint"></div>
            </div>
            <div class="field">
              <label for="txCategory">Category</label>
              <select id="txCategory"></select>
            </div>
            <div class="field">
              <label for="txAmount">Amount (₹)</label>
              <input type="number" id="txAmount" min="1" step="any" required />
            </div>
            <div class="field">
              <label for="txType">Type</label>
              <select id="txType">
                <option value="Expense">Expense</option>
                <option value="Income">Income</option>
                <option value="Transfer">Transfer</option>
              </select>
            </div>
            <div class="field">
              <label for="txPayment">Payment Method</label>
              <select id="txPayment">
                <option value="UPI">UPI</option>
                <option value="Bank transfer">Bank transfer</option>
                <option value="Card">Card</option>
                <option value="Cash">Cash</option>
              </select>
            </div>
          </div>
          <button type="submit" class="primary">Add Transaction</button>
        </form>
      </div>

      <div class="card">
        <div class="filter-row">
          <input type="search" id="txSearch" placeholder="Search description or payment method…" />
          <select id="txCategoryFilter"></select>
        </div>
        <div id="txList"></div>
      </div>
    </section>

    <!-- BUDGETS -->
    <section id="panel-budgets" class="panel">
      <div class="card">
        <h3 style="margin:0 0 6px;font-size:1rem;">Monthly Category Budgets</h3>
        <p style="margin:0 0 14px;font-size:0.85rem;color:var(--muted);">
          Edit any monthly budget limit; progress compares current-month Expenses against your target.
        </p>
        <div id="budgetList"></div>
      </div>
    </section>

    <!-- INSIGHTS -->
    <section id="panel-insights" class="panel">
      <div class="card">
        <h3 style="margin:0 0 10px;font-size:1rem;">Spending by Category (Selected Month)</h3>
        <div class="chart-wrap" id="catChart"></div>
      </div>
      <div class="card">
        <h3 style="margin:0 0 10px;font-size:1rem;">Income vs Spent by Month</h3>
        <div class="chart-wrap" id="monthChart"></div>
      </div>
      <div class="card">
        <h3 style="margin:0 0 10px;font-size:1rem;">Key Insights</h3>
        <ul class="insight-list" id="insightsList"></ul>
      </div>
    </section>

    <!-- ASK AI -->
    <section id="panel-ask-ai" class="panel">
      <div class="card">
        <div style="display:flex;justify-content:space-between;align-items:center;gap:10px;margin-bottom:10px;flex-wrap:wrap;">
          <h3 style="margin:0;font-size:1rem;">Monthly Summary for Any Chatbot</h3>
          <button class="primary" id="copySummaryBtn">Copy</button>
        </div>
        <textarea id="aiSummaryText" readonly></textarea>
      </div>
    </section>

    <div class="footer-note">For learning only. Not financial advice.</div>
  </div>

  <script>
    const STORAGE_KEY_TX = "pft_transactions_v1";
    const STORAGE_KEY_BUDGETS = "pft_budgets_v1";

    const DEFAULT_CATEGORIES = [
      "Food & Dining",
      "Groceries",
      "Housing",
      "Transport",
      "Shopping",
      "Subscriptions",
      "Utilities",
      "Education",
      "Entertainment",
      "Health",
      "Income",
      "Transfer",
      "Other"
    ];

    const DEFAULT_BUDGETS = {{
      "Housing": 9000,
      "Food & Dining": 4500,
      "Groceries": 4000,
      "Shopping": 3000,
      "Transport": 2000,
      "Utilities": 1200,
      "Education": 1500,
      "Entertainment": 1200,
      "Subscriptions": 800,
      "Health": 1500,
      "Other": 1500
    }};

    const BUILTIN_DATA = {json_str};

    function formatINR(num) {{
      const n = Number(num) || 0;
      const sign = n < 0 ? "-" : "";
      const abs = Math.abs(n);
      const formatted = new Intl.NumberFormat("en-IN", {{
        maximumFractionDigits: Number.isInteger(abs) ? 0 : 2
      }}).format(abs);
      return `${{sign}}₹${{formatted}}`;
    }}

    function formatMonthLabel(ym) {{
      const [y, m] = ym.split("-").map(Number);
      const d = new Date(y, m - 1, 1);
      return d.toLocaleDateString("en-IN", {{ month: "long", year: "numeric" }});
    }}

    function suggestCategory(desc) {{
      const s = (desc || "").toLowerCase();
      if (/(swiggy|zomato|cafe|coffee|restaurant|dining|pizza|burger)/.test(s)) return "Food & Dining";
      if (/(uber|petrol|bus|metro|auto|ola|rapido|fuel)/.test(s)) return "Transport";
      if (/(supermarket|grocery|groceries|dmart|bigbasket|blinkit|zepto)/.test(s)) return "Groceries";
      if (/(netflix|spotify|prime|hotstar|youtube|subscription)/.test(s)) return "Subscriptions";
      if (/(amazon|flipkart|myntra|shopping|ajio)/.test(s)) return "Shopping";
      if (/(rent|room|housing|pg|hostel)/.test(s)) return "Housing";
      if (/(jio|airtel|electricity|bill|recharge|water|wifi)/.test(s)) return "Utilities";
      if (/(book|course|exam|tuition|education)/.test(s)) return "Education";
      if (/(movie|cinema|game|entertainment)/.test(s)) return "Entertainment";
      return null;
    }}

    function loadTransactions() {{
      try {{
        const raw = localStorage.getItem(STORAGE_KEY_TX);
        if (raw) {{
          const parsed = JSON.parse(raw);
          if (Array.isArray(parsed) && parsed.length) return parsed;
        }}
      }} catch (e) {{}}
      return BUILTIN_DATA.map((r, i) => ({{ ...r, id: "b_" + i }}));
    }}

    function loadBudgets() {{
      try {{
        const raw = localStorage.getItem(STORAGE_KEY_BUDGETS);
        if (raw) return {{ ...DEFAULT_BUDGETS, ...JSON.parse(raw) }};
      }} catch (e) {{}}
      return {{ ...DEFAULT_BUDGETS }};
    }}

    let transactions = loadTransactions().map((t, i) => ({{ ...t, id: t.id || "tx_" + i + "_" + Math.random().toString(36).slice(2, 6) }}));
    let budgets = loadBudgets();
    let selectedMonth = "";
    let activeTab = "home";

    function saveState() {{
      localStorage.setItem(STORAGE_KEY_TX, JSON.stringify(transactions));
      localStorage.setItem(STORAGE_KEY_BUDGETS, JSON.stringify(budgets));
    }}

    function getMonths() {{
      const set = new Set(transactions.map(t => (t.date || "").slice(0, 7)).filter(Boolean));
      return Array.from(set).sort();
    }}

    function computeMonthMetrics(month) {{
      const rows = transactions.filter(t => (t.date || "").startsWith(month));
      let income = 0, expenses = 0, transfers = 0;
      const byCategory = {{}};
      for (const r of rows) {{
        const amt = Number(r.amount) || 0;
        if (r.type === "Income") {{
          income += amt;
        }} else if (r.type === "Expense") {{
          expenses += amt;
          byCategory[r.category] = (byCategory[r.category] || 0) + amt;
        }} else if (r.type === "Transfer") {{
          transfers += amt;
        }}
      }}
      const saved = income - expenses;
      const savingsRate = income > 0 ? (saved / income) * 100 : 0;
      return {{ rows, income, expenses, transfers, saved, savingsRate, byCategory }};
    }}

    function renderMonthSelector() {{
      const months = getMonths();
      const sel = document.getElementById("monthSelect");
      if (!months.length) {{
        sel.innerHTML = '<option value="">No data</option>';
        selectedMonth = "";
        return;
      }}
      if (!selectedMonth || !months.includes(selectedMonth)) {{
        selectedMonth = months[months.length - 1];
      }}
      sel.innerHTML = months.map(m => `<option value="${{m}}" ${{m === selectedMonth ? "selected" : ""}}>${{formatMonthLabel(m)}}</option>`).join("");
    }}

    function renderCategorySelects() {{
      const cats = Array.from(new Set([...DEFAULT_CATEGORIES, ...transactions.map(t => t.category).filter(Boolean)]));
      const catSel = document.getElementById("txCategory");
      const currentCat = catSel.value;
      catSel.innerHTML = cats.map(c => `<option value="${{c}}">${{c}}</option>`).join("");
      if (currentCat && cats.includes(currentCat)) catSel.value = currentCat;

      const filterSel = document.getElementById("txCategoryFilter");
      const currentFilter = filterSel.value || "ALL";
      filterSel.innerHTML = `<option value="ALL">All categories</option>` + cats.map(c => `<option value="${{c}}">${{c}}</option>`).join("");
      filterSel.value = currentFilter;
    }}

    function renderHome(m) {{
      document.getElementById("kpiIncome").textContent = formatINR(m.income);
      document.getElementById("kpiSpent").textContent = formatINR(m.expenses);
      document.getElementById("kpiTransfersSub").textContent = `Transfers: ${{formatINR(m.transfers)}} (excluded)`;
      document.getElementById("kpiSaved").textContent = formatINR(m.saved);
      document.getElementById("kpiRate").textContent = `${{m.savingsRate.toFixed(1)}}%`;

      const entries = Object.entries(m.byCategory).sort((a, b) => b[1] - a[1]);
      let insight = `In ${{formatMonthLabel(selectedMonth)}}, you saved ${{formatINR(m.saved)}} (${{m.savingsRate.toFixed(1)}}% of income).`;
      if (entries.length) {{
        const [topCat, topAmt] = entries[0];
        const share = m.expenses > 0 ? ((topAmt / m.expenses) * 100).toFixed(1) : "0.0";
        insight = `Biggest spend in ${{formatMonthLabel(selectedMonth)}} was ${{topCat}} at ${{formatINR(topAmt)}} (${{share}}% of expenses), leaving a savings rate of ${{m.savingsRate.toFixed(1)}}%.`;
      }}
      document.getElementById("homeInsight").textContent = insight;
    }}

    function renderTransactions(m) {{
      const q = (document.getElementById("txSearch").value || "").trim().toLowerCase();
      const catFilter = document.getElementById("txCategoryFilter").value;
      const filtered = m.rows
        .filter(r => {{
          if (catFilter && catFilter !== "ALL" && r.category !== catFilter) return false;
          if (!q) return true;
          return (r.description || "").toLowerCase().includes(q) ||
                 (r.payment_method || "").toLowerCase().includes(q) ||
                 (r.category || "").toLowerCase().includes(q);
        }})
        .sort((a, b) => (b.date || "").localeCompare(a.date || ""));

      const container = document.getElementById("txList");
      if (!filtered.length) {{
        container.innerHTML = `<p style="color:var(--muted);font-size:0.9rem;">No matching transactions for this month.</p>`;
        return;
      }}

      const groups = new Map();
      for (const r of filtered) {{
        if (!groups.has(r.date)) groups.set(r.date, []);
        groups.get(r.date).push(r);
      }}

      let html = "";
      for (const [date, items] of groups.entries()) {{
        const daySpent = items.filter(x => x.type === "Expense").reduce((s, x) => s + (Number(x.amount) || 0), 0);
        html += `<div class="date-group">
          <div class="date-header">
            <span>${{date}}</span>
            <span>${{daySpent > 0 ? "Spent " + formatINR(daySpent) : ""}}</span>
          </div>`;
        for (const r of items) {{
          const cls = r.type === "Income" ? "amt-income" : r.type === "Transfer" ? "amt-transfer" : "amt-expense";
          const prefix = r.type === "Income" ? "+" : r.type === "Expense" ? "-" : "";
          html += `<div class="tx-row">
            <div class="tx-main">
              <div class="tx-title">${{escapeHtml(r.description)}}</div>
              <div class="tx-meta">${{escapeHtml(r.category)}} · ${{escapeHtml(r.type)}} · ${{escapeHtml(r.payment_method || "")}}</div>
            </div>
            <div class="tx-right">
              <span class="${{cls}}">${{prefix}}${{formatINR(r.amount)}}</span>
              <button class="danger-text" onclick="deleteTx('${{r.id}}')" title="Delete">✕</button>
            </div>
          </div>`;
        }}
        html += `</div>`;
      }}
      container.innerHTML = html;
    }}

    function renderBudgets(m) {{
      const categories = Object.keys(budgets);
      const container = document.getElementById("budgetList");
      container.innerHTML = categories.map(cat => {{
        const limit = Number(budgets[cat]) || 0;
        const spent = Number(m.byCategory[cat]) || 0;
        const pct = limit > 0 ? (spent / limit) * 100 : (spent > 0 ? 999 : 0);
        let statusText = "Healthy", badgeClass = "b-healthy", barColor = "#1f6f54";
        if (pct > 100) {{
          statusText = "Over budget"; badgeClass = "b-over"; barColor = "#b83227";
        }} else if (pct >= 90) {{
          statusText = "Almost at limit"; badgeClass = "b-almost"; barColor = "#c94a16";
        }} else if (pct >= 70) {{
          statusText = "Getting close"; badgeClass = "b-close"; barColor = "#b4690e";
        }}
        const widthPct = Math.min(100, Math.max(0, pct));
        return `<div class="budget-item">
          <div class="budget-top">
            <div>
              <strong>${{escapeHtml(cat)}}</strong>
              <span class="badge ${{badgeClass}}" style="margin-left:8px;">${{statusText}} (${{pct.toFixed(0)}}%)</span>
            </div>
            <div class="budget-edit">
              <span>${{formatINR(spent)}} /</span>
              <input type="number" min="0" step="100" value="${{limit}}" onchange="updateBudget('${{escapeAttr(cat)}}', this.value)" aria-label="Budget for ${{cat}}" />
            </div>
          </div>
          <div class="progress-track">
            <div class="progress-fill" style="width:${{widthPct}}%;background:${{barColor}};"></div>
          </div>
        </div>`;
      }}).join("");
    }}

    function renderInsights(m) {{
      // 1. Category bar chart (SVG)
      const catEntries = Object.entries(m.byCategory).sort((a, b) => b[1] - a[1]);
      const catChart = document.getElementById("catChart");
      if (!catEntries.length) {{
        catChart.innerHTML = `<p style="color:var(--muted);">No expenses in this month.</p>`;
      }} else {{
        const maxVal = Math.max(...catEntries.map(x => x[1]), 1);
        const rowH = 30;
        const h = catEntries.length * rowH + 16;
        const w = 680;
        const bars = catEntries.map(([cat, val], i) => {{
          const y = i * rowH + 8;
          const bw = Math.max(2, (val / maxVal) * 390);
          return `<text x="0" y="${{y + 15}}" font-size="12" fill="#1b2420">${{escapeXml(cat)}}</text>
                  <rect x="145" y="${{y + 2}}" width="${{bw}}" height="18" rx="5" fill="#1f6f54" />
                  <text x="${{153 + bw}}" y="${{y + 15}}" font-size="12" fill="#5e6b64">${{formatINR(val)}}</text>`;
        }}).join("");
        catChart.innerHTML = `<svg viewBox="0 0 ${{w}} ${{h}}" width="100%" style="min-width:480px;">${{bars}}</svg>`;
      }}

      // 2. Income vs Spent by Month (SVG)
      const months = getMonths();
      const monthChart = document.getElementById("monthChart");
      const series = months.map(mo => {{
        const mm = computeMonthMetrics(mo);
        return {{ mo, income: mm.income, spent: mm.expenses }};
      }});
      const maxM = Math.max(...series.flatMap(s => [s.income, s.spent]), 1);
      const mw = Math.max(420, series.length * 140 + 80);
      const mh = 220;
      const baseY = 175;
      let mSvg = `<line x1="50" y1="${{baseY}}" x2="${{mw - 20}}" y2="${{baseY}}" stroke="#dfe5e0" />`;
      series.forEach((s, idx) => {{
        const x = 75 + idx * 130;
        const incH = (s.income / maxM) * 140;
        const spH = (s.spent / maxM) * 140;
        mSvg += `<rect x="${{x}}" y="${{baseY - incH}}" width="34" height="${{incH}}" rx="4" fill="#1f6f54" />
                 <rect x="${{x + 40}}" y="${{baseY - spH}}" width="34" height="${{spH}}" rx="4" fill="#c97a2b" />
                 <text x="${{x + 37}}" y="${{baseY + 18}}" text-anchor="middle" font-size="12" fill="#5e6b64">${{s.mo}}</text>
                 <text x="${{x + 17}}" y="${{baseY - incH - 5}}" text-anchor="middle" font-size="10" fill="#1f6f54">${{Math.round(s.income / 1000)}}k</text>
                 <text x="${{x + 57}}" y="${{baseY - spH - 5}}" text-anchor="middle" font-size="10" fill="#c97a2b">${{Math.round(s.spent / 1000)}}k</text>`;
      }});
      mSvg += `<rect x="55" y="10" width="12" height="12" rx="2" fill="#1f6f54"/><text x="72" y="20" font-size="12" fill="#1b2420">Income</text>
               <rect x="135" y="10" width="12" height="12" rx="2" fill="#c97a2b"/><text x="152" y="20" font-size="12" fill="#1b2420">Spent</text>`;
      monthChart.innerHTML = `<svg viewBox="0 0 ${{mw}} ${{mh}}" width="100%" style="min-width:420px;">${{mSvg}}</svg>`;

      // 3. Three insight sentences
      const sortedCats = Object.entries(m.byCategory).sort((a, b) => b[1] - a[1]);
      const s1 = sortedCats.length
        ? `Top spending category is ${{(sortedCats[0][0])}} at ${{formatINR(sortedCats[0][1])}} (${{m.expenses > 0 ? ((sortedCats[0][1] / m.expenses) * 100).toFixed(1) : 0}}% of monthly expenses).`
        : "No expenses recorded for this month.";
      const s2 = `Net savings are ${{formatINR(m.saved)}} on an income of ${{formatINR(m.income)}}, giving a savings rate of ${{m.savingsRate.toFixed(1)}}%.`;
      const overCats = Object.keys(budgets).filter(c => (m.byCategory[c] || 0) > (budgets[c] || 0));
      const s3 = overCats.length
        ? `Categories over budget this month: ${{overCats.join(", ")}}.`
        : `All tracked categories are currently within their monthly budget limits.`;
      document.getElementById("insightsList").innerHTML = `<li>${{s1}}</li><li>${{s2}}</li><li>${{s3}}</li>`;
    }}

    function renderAskAI(m) {{
      const catLines = Object.entries(m.byCategory)
        .sort((a, b) => b[1] - a[1])
        .map(([c, v]) => `- ${{c}}: ${{formatINR(v)}}`)
        .join("\n") || "- None";

      const txt = [
        `Personal Finance Summary — ${{formatMonthLabel(selectedMonth)}}`,
        `Income: ${{formatINR(m.income)}}`,
        `Spent (Expenses): ${{formatINR(m.expenses)}}`,
        `Transfers (excluded from income/expense): ${{formatINR(m.transfers)}}`,
        `Saved: ${{formatINR(m.saved)}}`,
        `Savings Rate: ${{m.savingsRate.toFixed(1)}}%`,
        ``,
        `Spending by Category:`,
        catLines,
        ``,
        `Note: For learning only. Not financial advice.`
      ].join("\n");
      document.getElementById("aiSummaryText").value = txt;
    }}

    function renderAll() {{
      renderMonthSelector();
      renderCategorySelects();
      if (!selectedMonth) return;
      const m = computeMonthMetrics(selectedMonth);
      renderHome(m);
      renderTransactions(m);
      renderBudgets(m);
      renderInsights(m);
      renderAskAI(m);
    }}

    window.deleteTx = function(id) {{
      transactions = transactions.filter(t => t.id !== id);
      saveState();
      renderAll();
    }};

    window.updateBudget = function(cat, val) {{
      budgets[cat] = Math.max(0, Number(val) || 0);
      saveState();
      renderAll();
    }};

    function escapeHtml(s) {{
      return String(s || "").replace(/[&<>"']/g, c => ({{ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }}[c]));
    }}
    function escapeAttr(s) {{ return String(s || "").replace(/'/g, "\\'"); }}
    function escapeXml(s) {{ return escapeHtml(s); }}

    // Event listeners
    document.querySelectorAll(".tab-btn").forEach(btn => {{
      btn.addEventListener("click", () => {{
        activeTab = btn.dataset.tab;
        document.querySelectorAll(".tab-btn").forEach(b => b.classList.toggle("active", b === btn));
        document.querySelectorAll(".panel").forEach(p => p.classList.toggle("active", p.id === "panel-" + activeTab));
      }});
    }});

    document.getElementById("monthSelect").addEventListener("change", e => {{
      selectedMonth = e.target.value;
      renderAll();
    }});

    document.getElementById("txDesc").addEventListener("input", e => {{
      const suggested = suggestCategory(e.target.value);
      const hint = document.getElementById("autoSuggestHint");
      if (suggested) {{
        document.getElementById("txCategory").value = suggested;
        hint.textContent = `Auto-suggested: ${{suggested}}`;
      }} else {{
        hint.textContent = "";
      }}
    }});

    document.getElementById("txForm").addEventListener("submit", e => {{
      e.preventDefault();
      const date = document.getElementById("txDate").value;
      const description = document.getElementById("txDesc").value.trim();
      const category = document.getElementById("txCategory").value;
      const amount = Number(document.getElementById("txAmount").value);
      const type = document.getElementById("txType").value;
      const payment_method = document.getElementById("txPayment").value;
      if (!date || !description || !(amount > 0)) return;
      transactions.push({{ id: "tx_" + Date.now(), date, description, category, amount, type, payment_method }});
      saveState();
      selectedMonth = date.slice(0, 7);
      e.target.reset();
      document.getElementById("txDate").value = date;
      document.getElementById("autoSuggestHint").textContent = "";
      renderAll();
    }});

    document.getElementById("txSearch").addEventListener("input", () => renderTransactions(computeMonthMetrics(selectedMonth)));
    document.getElementById("txCategoryFilter").addEventListener("change", () => renderTransactions(computeMonthMetrics(selectedMonth)));

    document.getElementById("copySummaryBtn").addEventListener("click", async () => {{
      const ta = document.getElementById("aiSummaryText");
      try {{
        await navigator.clipboard.writeText(ta.value);
      }} catch (e) {{
        ta.select();
        document.execCommand("copy");
      }}
      const btn = document.getElementById("copySummaryBtn");
      btn.textContent = "Copied!";
      setTimeout(() => (btn.textContent = "Copy"), 1500);
    }});

    document.getElementById("resetBtn").addEventListener("click", () => {{
      localStorage.removeItem(STORAGE_KEY_TX);
      localStorage.removeItem(STORAGE_KEY_BUDGETS);
      transactions = BUILTIN_DATA.map((r, i) => ({{ ...r, id: "b_" + i }}));
      budgets = {{ ...DEFAULT_BUDGETS }};
      selectedMonth = "";
      renderAll();
    }});

    document.getElementById("csvUpload").addEventListener("change", e => {{
      const file = e.target.files && e.target.files[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = () => {{
        const lines = String(reader.result || "").split(/\r?\n/).filter(l => l.trim());
        if (lines.length < 2) return;
        const headers = lines[0].split(",").map(h => h.trim().toLowerCase());
        const idx = name => headers.indexOf(name);
        const parsed = [];
        for (let i = 1; i < lines.length; i++) {{
          const cols = lines[i].split(",").map(c => c.trim());
          if (cols.length < 5) continue;
          const date = cols[idx("date") >= 0 ? idx("date") : 0];
          const description = cols[idx("description") >= 0 ? idx("description") : 1];
          const category = cols[idx("category") >= 0 ? idx("category") : 2] || "Other";
          const amount = Number(cols[idx("amount") >= 0 ? idx("amount") : 3]) || 0;
          const type = cols[idx("type") >= 0 ? idx("type") : 4] || "Expense";
          const payment_method = cols[idx("payment_method") >= 0 ? idx("payment_method") : 5] || "UPI";
          if (date && description) {{
            parsed.push({{ id: "csv_" + i + "_" + Date.now(), date, description, category, amount, type, payment_method }});
          }}
        }}
        if (parsed.length) {{
          transactions = parsed;
          selectedMonth = "";
          saveState();
          renderAll();
        }}
      }};
      reader.readAsText(file);
    }});

    document.getElementById("txDate").value = "2026-10-01";
    renderAll();
  </script>
</body>
</html>
"""

with open("personal_finance_tracker.html", "w", encoding="utf-8") as f:
    f.write(html_content)

print("Saved personal_finance_tracker.html, size:", len(html_content))