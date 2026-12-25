from flask import Flask, render_template, jsonify, request
import openpyxl
from datetime import datetime
import os
import json

app = Flask(__name__)
EXCEL_FILE  = os.path.join(os.path.dirname(__file__), "MonthlyExpenses.xlsx")
DATA_FILE   = os.path.join(os.path.dirname(__file__), "data.json")
PAID_FILE   = os.path.join(os.path.dirname(__file__), "paid_status.json")
LOANS_FILE  = os.path.join(os.path.dirname(__file__), "loans.json")


# ── Paid-status helpers ──────────────────────────────────────────────────────

def load_paid():
    if os.path.exists(PAID_FILE):
        with open(PAID_FILE) as f:
            return set(json.load(f))
    return set()

def save_paid(paid_set):
    with open(PAID_FILE, "w") as f:
        json.dump(list(paid_set), f)


# ── JSON data-store helpers ──────────────────────────────────────────────────

def load_data():
    """Load all months from data.json."""
    with open(DATA_FILE) as f:
        return json.load(f)

def save_data(months):
    """Persist all months to data.json."""
    with open(DATA_FILE, "w") as f:
        json.dump(months, f, indent=2, default=str)


# ── Excel migration (runs once) ──────────────────────────────────────────────

MONTH_ORDER = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec","June","July"]

def normalize_month_name(name):
    m = {
        "January":"Jan","February":"Feb","March":"Mar","April":"Apr",
        "May":"May","June":"Jun","July":"Jul","August":"Aug",
        "September":"Sep","October":"Oct","November":"Nov","December":"Dec",
        "Jun":"Jun","Jul":"Jul",
    }
    for k, v in m.items():
        if name.startswith(k):
            return name.replace(k, v)
    return name

def parse_sheet_month(sheet_name):
    normalized = normalize_month_name(sheet_name)
    for fmt in ("%b %Y", "%B %Y"):
        try:
            dt = datetime.strptime(normalized, fmt)
            return sheet_name, dt
        except ValueError:
            pass
    return sheet_name, datetime(1900, 1, 1)

def parse_sheet(ws):
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return None

    data = {
        "credit_cards": [],
        "cc_total_statement": 0,
        "cc_total_balance": 0,
        "cc_total_diff": 0,
        "cc_credit_limit": 0,
        "cc_util_pct": 0,
        "salary_sources": [],
        "total_salary": 0,
        "bills": [],
        "total_bills": 0,
        "balance": None,
        "savings": None,
    }

    header_row = rows[1] if len(rows) > 1 else []
    header_vals = [str(v).lower() if v else "" for v in header_row]

    has_st_date = "st date" in header_vals
    has_credit_limit_in_header = "credit limit" in header_vals

    # --- Credit cards ---
    cc_total_row = None
    for i, row in enumerate(rows[2:], 2):
        if row[0] == "Total":
            cc_total_row = i
            break

    for i, row in enumerate(rows[2:], 2):
        if i == cc_total_row:
            break
        if not row[0] or not isinstance(row[0], str):
            continue
        name = row[0].strip()
        if name in ("Table 1", "Credit card"):
            continue

        stmt_bal = row[1] if isinstance(row[1], (int, float)) else 0
        credit_limit = None
        stmt_date = None
        due_date = None
        if has_st_date:
            stmt_date    = row[4] if len(row) > 4 and hasattr(row[4], 'strftime') else None
            due_date     = row[5] if len(row) > 5 and hasattr(row[5], 'strftime') else None
            credit_limit = row[6] if len(row) > 6 and isinstance(row[6], (int, float)) else None
        elif has_credit_limit_in_header:
            due_date     = row[4] if len(row) > 4 and hasattr(row[4], 'strftime') else None
            credit_limit = row[5] if len(row) > 5 and isinstance(row[5], (int, float)) else None

        derived_util = round(stmt_bal / credit_limit * 100, 2) if credit_limit and credit_limit > 0 else None

        data["credit_cards"].append({
            "name": name,
            "statement_balance": stmt_bal,
            "credit_limit": credit_limit,
            "util_pct": derived_util,
            "stmt_date": stmt_date.strftime("%Y-%m-%d") if stmt_date else None,
            "due_date":  due_date.strftime("%Y-%m-%d")  if due_date  else None,
        })

    data["cc_total_statement"] = round(sum(c["statement_balance"] for c in data["credit_cards"]), 2)
    limits = [c["credit_limit"] for c in data["credit_cards"] if c["credit_limit"]]
    data["cc_credit_limit"] = sum(limits) if limits else 0
    if data["cc_credit_limit"] > 0:
        data["cc_util_pct"] = round(data["cc_total_statement"] / data["cc_credit_limit"] * 100, 2)

    # --- Salary ---
    salary_col = None
    bills_col = None
    for idx, val in enumerate(header_vals):
        if val == "salary":
            salary_col = idx
        if val == "bills":
            bills_col = idx
    if salary_col is None:
        salary_col = 5
        bills_col = 7

    salary_total_row = None
    for i, row in enumerate(rows[2:], 2):
        if len(row) > salary_col and row[salary_col] == "Total":
            salary_total_row = i
            break

    SKIP_LABELS = {"Salary","Table 1","Credit card","Total","Bills","Balance","Savings","Rewards","Checking"}
    for i, row in enumerate(rows[2:], 2):
        if i == salary_total_row:
            break
        if len(row) <= salary_col:
            continue
        src = row[salary_col]
        if not src or not isinstance(src, str):
            continue
        src = src.strip()
        if src in SKIP_LABELS:
            continue
        amt = row[salary_col + 1] if len(row) > salary_col + 1 else None
        if isinstance(amt, (int, float)):
            data["salary_sources"].append({"source": src, "amount": amt})

    data["total_salary"] = round(sum(s["amount"] for s in data["salary_sources"]), 2)
    if salary_total_row is not None:
        trow = rows[salary_total_row]
        cell_val = trow[salary_col + 1] if len(trow) > salary_col + 1 else None
        if isinstance(cell_val, (int, float)) and cell_val > 0:
            data["total_salary"] = cell_val

    if data["total_salary"] == 0:
        sched_start = None
        sched_end = None
        for i, row in enumerate(rows):
            if len(row) > 5 and row[4] == "Type" and row[5] == "Bank":
                sched_start = i + 1
            if sched_start and len(row) > 5 and row[5] == "Total":
                sched_end = i
                break
        if sched_start and sched_end:
            total = 0.0
            sources_from_schedule = {}
            for row in rows[sched_start:sched_end]:
                bank = row[5] if len(row) > 5 and isinstance(row[5], str) else None
                if bank:
                    amt = sum(v for v in row[6:] if isinstance(v, (int, float)))
                    if amt > 0:
                        sources_from_schedule[bank] = sources_from_schedule.get(bank, 0) + amt
                        total += amt
            if total > 0:
                data["total_salary"] = round(total, 2)
                data["salary_sources"] = [{"source": k, "amount": round(v, 2)} for k, v in sources_from_schedule.items()]

    # --- Bills ---
    bills_total_row = None
    for i, row in enumerate(rows[2:], 2):
        if len(row) > bills_col and row[bills_col] == "Total":
            bills_total_row = i
            break

    SKIP_BILL_LABELS = {"Bills","Table 1","Total","Balance","Savings","Rewards","Checking"}
    for i, row in enumerate(rows[2:], 2):
        if i == bills_total_row:
            break
        if len(row) <= bills_col:
            continue
        cat = row[bills_col]
        if not cat or not isinstance(cat, str):
            continue
        cat = cat.strip()
        if cat in SKIP_BILL_LABELS:
            continue
        amt = row[bills_col + 1] if len(row) > bills_col + 1 else None
        if isinstance(amt, (int, float)):
            data["bills"].append({"category": cat, "amount": amt})

    cc_bill = next((b for b in data["bills"] if b["category"] == "Credit Cards"), None)
    if cc_bill is None and data["cc_total_statement"] > 0:
        data["bills"].append({"category": "Credit Cards", "amount": data["cc_total_statement"]})
    elif cc_bill is not None and cc_bill["amount"] == 0 and data["cc_total_statement"] > 0:
        cc_bill["amount"] = data["cc_total_statement"]

    data["total_bills"] = round(sum(b["amount"] for b in data["bills"]), 2)

    effective_bills_total_row = bills_total_row if bills_total_row is not None else cc_total_row
    if effective_bills_total_row is not None:
        trow = rows[effective_bills_total_row]
        if len(trow) > bills_col + 1:
            raw_total = trow[bills_col + 1]
            if isinstance(raw_total, (int, float)) and raw_total > 0:
                data["total_bills"] = raw_total

    # --- Balance/savings ---
    for row in rows:
        for j, val in enumerate(row):
            if j < 4:
                continue
            if val == "Balance" and j + 1 < len(row):
                nxt = row[j + 1]
                if isinstance(nxt, (int, float)):
                    data["balance"] = nxt
            if val == "Savings" and j + 1 < len(row):
                nxt = row[j + 1]
                if isinstance(nxt, (int, float)):
                    data["savings"] = nxt

    if data["balance"] is None and data["savings"] is None and data["total_salary"] > 0:
        data["balance"] = round(data["total_salary"] - data["total_bills"], 2)

    return data


def migrate_excel_to_json():
    """One-time: read Excel and write data.json. Called only if data.json is missing."""
    print("Migrating MonthlyExpenses.xlsx → data.json ...")
    wb = openpyxl.load_workbook(EXCEL_FILE, data_only=True)
    months = []
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        label, sort_dt = parse_sheet_month(sheet_name)
        sheet_data = parse_sheet(ws)
        if sheet_data:
            months.append({
                "month": label,
                "sort_key": sort_dt.isoformat(),
                "total_salary": sheet_data["total_salary"],
                "total_bills": sheet_data["total_bills"],
                "balance": sheet_data["balance"],
                "savings": sheet_data["savings"],
                "salary_sources": sheet_data["salary_sources"],
                "bills": sheet_data["bills"],
                "credit_cards": sheet_data["credit_cards"],
                "cc_total_statement": sheet_data["cc_total_statement"],
                "cc_credit_limit": sheet_data["cc_credit_limit"],
                "cc_util_pct": sheet_data["cc_util_pct"],
            })
    months.sort(key=lambda x: x["sort_key"])
    save_data(months)
    print(f"  Migrated {len(months)} months → data.json")


def load_loans():
    if os.path.exists(LOANS_FILE):
        with open(LOANS_FILE) as f:
            return json.load(f)
    return []

def save_loans(loans):
    with open(LOANS_FILE, "w") as f:
        json.dump(loans, f, indent=2)


def recalc_cc_totals(month_obj):
    """Recompute cc aggregate fields from the credit_cards list in-place."""
    cards = month_obj.get("credit_cards", [])
    total_stmt = round(sum(c.get("statement_balance", 0) for c in cards), 2)
    total_limit = sum(c.get("credit_limit") or 0 for c in cards)
    util = round(total_stmt / total_limit * 100, 2) if total_limit > 0 else 0
    month_obj["cc_total_statement"] = total_stmt
    month_obj["cc_credit_limit"] = total_limit
    month_obj["cc_util_pct"] = util

    # Keep the "Credit Cards" bill entry in sync with cc_total_statement
    bills = month_obj.get("bills", [])
    cc_bill = next((b for b in bills if b.get("category") == "Credit Cards"), None)
    if cc_bill is not None:
        cc_bill["amount"] = total_stmt
    elif total_stmt > 0:
        bills.append({"category": "Credit Cards", "amount": total_stmt})
        month_obj["bills"] = bills
    month_obj["total_bills"] = round(sum(b.get("amount", 0) for b in month_obj.get("bills", [])), 2)
    month_obj["balance"] = round(month_obj.get("total_salary", 0) - month_obj["total_bills"], 2)


# ── Routes ───────────────────────────────────────────────────────────────────

@app.after_request
def no_cache(response):
    response.headers["Cache-Control"] = "no-store, no-cache, must-revalidate"
    response.headers["Pragma"] = "no-cache"
    return response

@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/data")
def api_data():
    return jsonify(load_data())


@app.route("/api/paid_status")
def api_paid_status():
    return jsonify(list(load_paid()))


@app.route("/api/mark_paid", methods=["POST"])
def api_mark_paid():
    key = request.json.get("key")
    if not key:
        return jsonify({"error": "missing key"}), 400
    paid = load_paid()
    paid.add(key)
    save_paid(paid)
    return jsonify({"status": "ok", "paid": list(paid)})


@app.route("/api/unmark_paid", methods=["POST"])
def api_unmark_paid():
    key = request.json.get("key")
    if not key:
        return jsonify({"error": "missing key"}), 400
    paid = load_paid()
    paid.discard(key)
    save_paid(paid)
    return jsonify({"status": "ok", "paid": list(paid)})


@app.route("/api/update_cards", methods=["POST"])
def api_update_cards():
    """Replace credit-card list for a given month and persist to data.json."""
    payload = request.json
    month_label = payload.get("month")
    new_cards = payload.get("credit_cards", [])

    months = load_data()
    target = next((m for m in months if m["month"] == month_label), None)
    if target is None:
        return jsonify({"error": f"Month '{month_label}' not found"}), 404

    # Normalise incoming cards
    clean_cards = []
    for c in new_cards:
        clean_cards.append({
            "name": c.get("name", "").strip(),
            "statement_balance": float(c.get("statement_balance") or 0),
            "credit_limit": float(c["credit_limit"]) if c.get("credit_limit") else None,
            "util_pct": None,  # recalculated below
            "stmt_date": c.get("stmt_date") or None,
            "due_date":  c.get("due_date")  or None,
        })
        lim = clean_cards[-1]["credit_limit"]
        stmt = clean_cards[-1]["statement_balance"]
        if lim and lim > 0:
            clean_cards[-1]["util_pct"] = round(stmt / lim * 100, 2)

    target["credit_cards"] = clean_cards
    recalc_cc_totals(target)
    save_data(months)

    return jsonify({"status": "ok", "data": {
        "credit_cards":       target["credit_cards"],
        "cc_total_statement": target["cc_total_statement"],
        "cc_util_pct":        target["cc_util_pct"],
        "cc_credit_limit":    target["cc_credit_limit"],
    }})


@app.route("/api/save", methods=["POST"])
def api_save():
    """Add a new month or update an existing one."""
    payload = request.json
    month_label   = payload.get("month")
    salary_sources = payload.get("salary_sources", [])
    bills          = payload.get("bills", [])
    credit_cards   = payload.get("credit_cards", [])

    months = load_data()
    target = next((m for m in months if m["month"] == month_label), None)

    total_salary = round(sum(s.get("amount", 0) for s in salary_sources), 2)
    total_bills  = round(sum(b.get("amount", 0) for b in bills), 2)
    balance      = round(total_salary - total_bills, 2)

    clean_cards = []
    for c in credit_cards:
        stmt = float(c.get("statement_balance") or 0)
        lim  = float(c["credit_limit"]) if c.get("credit_limit") else None
        util = round(stmt / lim * 100, 2) if lim and lim > 0 else None
        clean_cards.append({
            "name": c.get("name", "").strip(),
            "statement_balance": stmt,
            "credit_limit": lim,
            "util_pct": util,
            "stmt_date": c.get("stmt_date") or None,
            "due_date":  c.get("due_date")  or None,
        })

    if target is None:
        # Compute sort key for insertion
        label_norm = normalize_month_name(month_label)
        sort_dt = datetime(1900, 1, 1)
        for fmt in ("%b %Y", "%B %Y"):
            try:
                sort_dt = datetime.strptime(label_norm, fmt)
                break
            except ValueError:
                pass
        target = {"month": month_label, "sort_key": sort_dt.isoformat()}
        months.append(target)
        months.sort(key=lambda x: x.get("sort_key", ""))

    target["salary_sources"] = salary_sources
    target["total_salary"]   = total_salary
    target["bills"]          = bills
    target["total_bills"]    = total_bills
    target["balance"]        = balance
    target["savings"]        = None
    target["credit_cards"]   = clean_cards
    recalc_cc_totals(target)

    save_data(months)
    return jsonify({"status": "ok", "month": month_label})


@app.route("/api/loans")
def api_loans():
    return jsonify(load_loans())


@app.route("/api/loans/save", methods=["POST"])
def api_loans_save():
    import time
    loan = request.json
    if not loan.get("id"):
        loan["id"] = str(int(time.time() * 1000))
    loans = load_loans()
    idx = next((i for i, l in enumerate(loans) if l["id"] == loan["id"]), -1)
    if idx >= 0:
        loans[idx] = loan
    else:
        loans.append(loan)
    save_loans(loans)
    return jsonify({"status": "ok", "loan": loan})


@app.route("/api/loans/delete", methods=["POST"])
def api_loans_delete():
    loan_id = request.json.get("id")
    if not loan_id:
        return jsonify({"error": "missing id"}), 400
    loans = load_loans()
    loans = [l for l in loans if l["id"] != loan_id]
    save_loans(loans)
    return jsonify({"status": "ok"})


@app.route("/api/delete_month", methods=["POST"])
def api_delete_month():
    month_label = request.json.get("month")
    if not month_label:
        return jsonify({"error": "missing month"}), 400
    months = load_data()
    before = len(months)
    months = [m for m in months if m["month"] != month_label]
    if len(months) == before:
        return jsonify({"error": f"Month '{month_label}' not found"}), 404
    save_data(months)
    return jsonify({"status": "ok"})


if __name__ == "__main__":
    if not os.path.exists(DATA_FILE):
        migrate_excel_to_json()
    else:
        # Backfill: ensure bills CC entry is in sync with cc_total_statement
        months = load_data()
        for m in months:
            recalc_cc_totals(m)
        save_data(months)
    debug = os.environ.get("FLASK_ENV") != "production"
    app.run(host="0.0.0.0", port=5050, debug=debug)
