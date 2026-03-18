#!/usr/bin/env python3
"""
Alfie's Budget Transaction Logger
----------------------------------
Run this script, then open the URL shown in your browser or phone.
Transactions are logged to transactions_log.json AND added to your Excel file.
"""

import json, os, socket, sys
from datetime import datetime
from http.server import HTTPServer, BaseHTTPRequestHandler
from urllib.parse import parse_qs

# ── Paths ──────────────────────────────────────────────────────────────────────
FOLDER   = os.path.dirname(os.path.abspath(__file__))
LOG_FILE = os.path.join(FOLDER, "transactions_log.json")
EXCEL    = os.path.join(FOLDER, "2026_Budget.xlsx")
PORT     = 5050

# ── Categories (matching your budget) ─────────────────────────────────────────
CATEGORIES = [
    ("🏠 Rent",                    "needs"),
    ("💧 Water / Stima",           "needs"),
    ("📶 Wifi / Saf / Spotify",    "needs"),
    ("🛒 Food / Groceries",        "needs"),
    ("⛽ Fuel",                    "needs"),
    ("🚗 Car expenses",            "needs"),
    ("💳 Loan / Card payment",     "needs"),
    ("💸 House holds (other)",     "needs"),
    ("🙏 Savings – Kimisitu",      "savings"),
    ("⛪ Tithe / Church",          "savings"),
    ("🎉 Happy outings",           "wants"),
    ("🛍️ Shopping",               "wants"),
    ("💝 Girlfriend",              "wants"),
    ("👫 Friends",                 "wants"),
    ("👨‍👩‍👧 Family support",          "wants"),
    ("✂️ Cloths & Hair",           "wants"),
    ("🎬 Entertainment",           "wants"),
    ("🔧 Car wash / parking",      "wants"),
    ("📦 Other expense",           "wants"),
    ("💰 Income received",         "income"),
]

ACCOUNTS = [
    "M-Pesa",
    "KCB",
    "Vooma / KCB Mpesa",
    "Credit Card",
    "Fingo",
    "Cash",
]

# ── Load / save transaction log ────────────────────────────────────────────────
def load_log():
    if os.path.exists(LOG_FILE):
        with open(LOG_FILE, "r") as f:
            return json.load(f)
    return []

def save_log(txs):
    with open(LOG_FILE, "w") as f:
        json.dump(txs, f, indent=2)

def append_to_excel(tx):
    """Add a row to the 'Transaction Log' sheet in the Excel workbook."""
    try:
        from openpyxl import load_workbook
        wb = load_workbook(EXCEL)
        sheet_name = "Transaction Log"
        if sheet_name not in wb.sheetnames:
            ws = wb.create_sheet(sheet_name)
            ws.append(["Date", "Time", "Description", "Category", "Type", "Account", "Amount (KES)"])
            ws.column_dimensions["A"].width = 14
            ws.column_dimensions["C"].width = 30
            ws.column_dimensions["D"].width = 28
            ws.column_dimensions["E"].width = 10
            ws.column_dimensions["F"].width = 18
            ws.column_dimensions["G"].width = 14
        else:
            ws = wb[sheet_name]
        ws.append([
            tx["date"], tx["time"], tx["description"],
            tx["category"], tx["type"], tx["account"], tx["amount"]
        ])
        wb.save(EXCEL)
        return True
    except Exception as e:
        print(f"[Excel] Could not update: {e}")
        return False

# ── HTML pages ─────────────────────────────────────────────────────────────────
def monthly_summary():
    txs = load_log()
    now = datetime.now()
    month_txs = [t for t in txs if t["date"].startswith(now.strftime("%Y-%m"))]
    income  = sum(t["amount"] for t in month_txs if t["type"] == "income")
    expense = sum(t["amount"] for t in month_txs if t["type"] != "income")
    rows = ""
    for t in reversed(month_txs[-20:]):
        colour = "#4ade80" if t["type"] == "income" else "#f87171"
        sign   = "+" if t["type"] == "income" else "-"
        rows += f"""<tr>
          <td>{t["date"]}</td>
          <td>{t["description"] or t["category"]}</td>
          <td style="font-size:.75rem;color:#6b7199">{t["account"]}</td>
          <td style="color:{colour};font-weight:600;text-align:right">{sign}KES {t["amount"]:,.0f}</td>
        </tr>"""
    return income, expense, rows

def build_form_html(message="", msg_colour="#4ade80"):
    income, expense, rows = monthly_summary()
    cat_opts = "\n".join(
        f'<option value="{c[0]}|{c[1]}">{c[0]}</option>'
        for c in CATEGORIES
    )
    acc_opts = "\n".join(f'<option value="{a}">{a}</option>' for a in ACCOUNTS)
    month_label = datetime.now().strftime("%B %Y")

    msg_html = f'<div class="msg" style="background:rgba(74,222,128,.12);border-color:rgba(74,222,128,.4);color:{msg_colour}">{message}</div>' if message else ""

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8"/>
  <meta name="viewport" content="width=device-width,initial-scale=1,maximum-scale=1"/>
  <title>Alfie's Budget</title>
  <style>
    *{{box-sizing:border-box;margin:0;padding:0}}
    :root{{--bg:#0d0f1a;--surface:#151826;--border:#272b45;--text:#e8eaf6;
          --muted:#6b7199;--green:#4ade80;--red:#f87171;--blue:#60a5fa;--yellow:#fbbf24}}
    body{{background:var(--bg);color:var(--text);font-family:'Segoe UI',system-ui,sans-serif;
          padding:16px;max-width:480px;margin:0 auto;}}
    h1{{font-size:1.2rem;font-weight:700;margin-bottom:4px}}
    h1 span{{color:var(--yellow)}}
    .sub{{font-size:.75rem;color:var(--muted);margin-bottom:20px}}
    .kpis{{display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-bottom:20px}}
    .kpi{{background:var(--surface);border:1px solid var(--border);border-radius:12px;padding:14px;}}
    .kpi-label{{font-size:.65rem;color:var(--muted);text-transform:uppercase;letter-spacing:.08em;margin-bottom:5px}}
    .kpi-val{{font-size:1.25rem;font-weight:700}}
    .kpi.income .kpi-val{{color:var(--green)}}
    .kpi.expense .kpi-val{{color:var(--red)}}
    .card{{background:var(--surface);border:1px solid var(--border);border-radius:14px;padding:18px;margin-bottom:16px}}
    label{{display:block;font-size:.78rem;color:var(--muted);margin-bottom:5px;margin-top:14px}}
    label:first-of-type{{margin-top:0}}
    select,input{{width:100%;background:#1d2135;border:1px solid var(--border);color:var(--text);
      padding:13px 14px;border-radius:10px;font-size:1rem;outline:none;-webkit-appearance:none;}}
    select:focus,input:focus{{border-color:var(--blue);}}
    input[type=number]{{font-size:1.4rem;font-weight:600;text-align:center;letter-spacing:.02em}}
    .btn{{display:block;width:100%;padding:16px;background:var(--blue);color:#fff;border:none;
      border-radius:12px;font-size:1.05rem;font-weight:700;cursor:pointer;margin-top:18px;
      letter-spacing:.02em;transition:opacity .2s}}
    .btn:active{{opacity:.8}}
    .msg{{border:1px solid;border-radius:10px;padding:12px 14px;margin-bottom:16px;font-size:.85rem;font-weight:500}}
    table{{width:100%;border-collapse:collapse;font-size:.78rem}}
    thead th{{text-align:left;color:var(--muted);font-size:.68rem;text-transform:uppercase;
      padding:6px 8px;border-bottom:1px solid var(--border);letter-spacing:.06em}}
    tbody td{{padding:9px 8px;border-bottom:1px solid rgba(39,43,69,.4)}}
    tbody tr:last-child td{{border-bottom:none}}
    .sect-title{{font-size:.85rem;font-weight:600;margin-bottom:12px}}
  </style>
</head>
<body>
  <h1>✝️ Alfie's <span>Budget</span></h1>
  <div class="sub">{month_label} · Log a transaction</div>

  {msg_html}

  <!-- KPIs -->
  <div class="kpis">
    <div class="kpi income">
      <div class="kpi-label">Income logged</div>
      <div class="kpi-val">KES {income:,.0f}</div>
    </div>
    <div class="kpi expense">
      <div class="kpi-label">Spent this month</div>
      <div class="kpi-val">KES {expense:,.0f}</div>
    </div>
  </div>

  <!-- Form -->
  <div class="card">
    <div class="sect-title">➕ New Transaction</div>
    <form method="POST" action="/log">
      <label>Amount (KES)</label>
      <input type="number" name="amount" placeholder="0" min="1" required autofocus inputmode="numeric"/>

      <label>Account</label>
      <select name="account">{acc_opts}</select>

      <label>Category</label>
      <select name="category">{cat_opts}</select>

      <label>Description (optional)</label>
      <input type="text" name="description" placeholder="e.g. Naivas supermarket, Shell petrol…" autocomplete="off"/>

      <button class="btn" type="submit">💾 &nbsp;Save Transaction</button>
    </form>
  </div>

  <!-- Recent transactions -->
  <div class="card">
    <div class="sect-title">🕐 Recent (this month)</div>
    <table>
      <thead><tr><th>Date</th><th>Description</th><th>Account</th><th style="text-align:right">Amount</th></tr></thead>
      <tbody>{rows if rows else '<tr><td colspan="4" style="color:var(--muted);padding:14px 8px;text-align:center">No transactions yet</td></tr>'}</tbody>
    </table>
  </div>
</body>
</html>"""

# ── Request handler ────────────────────────────────────────────────────────────
class Handler(BaseHTTPRequestHandler):
    def log_message(self, format, *args):
        pass  # suppress console noise

    def send_html(self, html, code=200):
        enc = html.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", len(enc))
        self.end_headers()
        self.wfile.write(enc)

    def do_GET(self):
        if self.path == "/transactions.json":
            data = json.dumps(load_log()).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "application/json")
            self.send_header("Access-Control-Allow-Origin", "*")
            self.send_header("Content-Length", len(data))
            self.end_headers()
            self.wfile.write(data)
        elif self.path == "/dashboard":
            dashboard = os.path.join(FOLDER, "2026_Budget_Dashboard.html")
            if os.path.exists(dashboard):
                with open(dashboard, "rb") as f:
                    content = f.read()
                self.send_response(200)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.send_header("Content-Length", len(content))
                self.end_headers()
                self.wfile.write(content)
            else:
                self.send_html("<h2>Dashboard file not found</h2>")
        else:
            self.send_html(build_form_html())

    def do_POST(self):
        length = int(self.headers.get("Content-Length", 0))
        body   = self.rfile.read(length).decode("utf-8")
        params = parse_qs(body)

        def g(k): return params.get(k, [""])[0].strip()

        amount_str  = g("amount")
        account     = g("account")
        cat_raw     = g("category")
        description = g("description")

        # Validate
        if not amount_str or not cat_raw:
            self.send_html(build_form_html("⚠️ Please fill in amount and category.", "#f87171"))
            return

        try:
            amount = float(amount_str)
        except ValueError:
            self.send_html(build_form_html("⚠️ Invalid amount entered.", "#f87171"))
            return

        cat_parts = cat_raw.split("|")
        category  = cat_parts[0]
        tx_type   = cat_parts[1] if len(cat_parts) > 1 else "needs"

        now = datetime.now()
        tx  = {
            "date":        now.strftime("%Y-%m-%d"),
            "time":        now.strftime("%H:%M"),
            "description": description,
            "category":    category,
            "type":        tx_type,
            "account":     account,
            "amount":      amount,
        }

        # Save to JSON log
        txs = load_log()
        txs.append(tx)
        save_log(txs)

        # Save to Excel
        excel_ok = append_to_excel(tx)
        excel_msg = " ✅ Excel updated." if excel_ok else " (Excel update skipped — check file isn't open)"

        sign = "+" if tx_type == "income" else "-"
        msg  = f"✅ Saved! &nbsp;{category} &nbsp;·&nbsp; {account} &nbsp;·&nbsp; {sign}KES {amount:,.0f}{excel_msg}"
        self.send_html(build_form_html(msg))

# ── Startup ────────────────────────────────────────────────────────────────────
def get_local_ip():
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
        s.close()
        return ip
    except Exception:
        return "your-pc-ip"

if __name__ == "__main__":
    ip = get_local_ip()
    print("=" * 58)
    print("  ✝️  Alfie's Budget Transaction Logger")
    print("=" * 58)
    print(f"\n  📊 DASHBOARD  →  http://localhost:{PORT}/dashboard")
    print(f"  📱 LOG SPEND  →  http://localhost:{PORT}")
    print(f"\n  On your phone (same WiFi):")
    print(f"  📊 Dashboard  →  http://{ip}:{PORT}/dashboard")
    print(f"  📱 Log spend  →  http://{ip}:{PORT}")
    print(f"\n  Transactions  →  transactions_log.json")
    print(f"  Excel file    →  2026_Budget.xlsx")
    print(f"\n  Press Ctrl+C to stop.\n")
    print("=" * 58)
    try:
        server = HTTPServer(("0.0.0.0", PORT), Handler)
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n  Server stopped. Goodbye!")
        sys.exit(0)
