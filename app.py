from flask import Flask, render_template, request, redirect, jsonify, send_file, url_for, session
from werkzeug.security import generate_password_hash, check_password_hash
import os
import io
import json
import glob
import subprocess
from urllib.parse import quote
import pandas as pd
import openpyxl
from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.datavalidation import DataValidation
from datetime import datetime
from dateutil.relativedelta import relativedelta
import win32com.client  # ✅ for maximizing Excel window
import win32com.client as win32  # add at the top if not present
from urllib.parse import unquote
from utils import open_excel_file

app = Flask(__name__)
app.secret_key = os.environ.get("FLASK_SECRET_KEY", "garment-studio-dev-secret-key")

# File paths
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
WORKERS_FILE = os.path.join(BASE_DIR, "workers.xlsx")
PRODUCTS_FILE = os.path.join(BASE_DIR, "products.xlsx")
SALES_FILE = os.path.join(BASE_DIR, "sales.xlsx")
REPORTS_FOLDER = os.path.join(BASE_DIR, "reports")
DAILY_REPORT_FOLDER = os.path.join(BASE_DIR, "daily_reports.xlsx")
ADMIN_FILE = os.path.join(BASE_DIR, "admin_config.json")

DEFAULT_ADMIN_USERNAME = os.environ.get("ADMIN_USERNAME", "admin")
DEFAULT_ADMIN_PASSWORD = os.environ.get("ADMIN_PASSWORD", "123")


def load_admin_accounts():
    if os.path.exists(ADMIN_FILE):
        try:
            with open(ADMIN_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
            accounts = data.get("accounts", {})
            if isinstance(accounts, dict) and accounts:
                return accounts
        except Exception:
            pass

    accounts = {
        DEFAULT_ADMIN_USERNAME: {
            "password_hash": generate_password_hash(DEFAULT_ADMIN_PASSWORD),
            "role": "Admin",
            "created_at": datetime.today().strftime("%Y-%m-%d"),
        }
    }
    save_admin_accounts(accounts)
    return accounts


def save_admin_accounts(accounts):
    with open(ADMIN_FILE, "w", encoding="utf-8") as f:
        json.dump({"accounts": accounts}, f, indent=2)


def verify_admin_credentials(username, password):
    accounts = load_admin_accounts()
    record = accounts.get(username)
    if record and check_password_hash(record.get("password_hash", ""), password):
        return True, record.get("role", "Admin")
    return False, None


def is_safe_next_url(target):
    return bool(target and target.startswith("/") and not target.startswith("//"))


@app.before_request
def require_admin_login():
    open_endpoints = {"login", "static"}
    if request.endpoint in open_endpoints:
        return None
    if not session.get("admin_logged_in"):
        if request.path.startswith("/api/"):
            return jsonify({"error": "Authentication required"}), 401
        next_path = request.full_path.rstrip("?")
        if next_path and next_path != "/":
            return redirect(url_for("login", next=next_path))
        return redirect(url_for("login"))
    return None


@app.route("/login", methods=["GET", "POST"])
def login():
    if session.get("admin_logged_in"):
        return redirect(url_for("home"))

    error = ""
    next_url = request.args.get("next") or request.form.get("next") or "/"
    if not is_safe_next_url(next_url):
        next_url = "/"

    if request.method == "POST":
        username = (request.form.get("username") or "").strip()
        password = request.form.get("password") or ""
        ok, role = verify_admin_credentials(username, password)
        if ok:
            session["admin_logged_in"] = True
            session["admin_user"] = username
            session["admin_role"] = role
            return redirect(next_url)
        error = "Invalid username or password."
        return render_template("login.html", error=error, next_url=next_url, username=username), 401

    logged_out = request.args.get("logged_out") == "1"
    return render_template("login.html", error=error, next_url=next_url, logged_out=logged_out, username="")


@app.route("/logout", methods=["GET", "POST"])
def logout():
    session.clear()
    return redirect(url_for("login", logged_out=1))


@app.route("/account", methods=["GET", "POST"])
def manage_account():
    accounts = load_admin_accounts()
    current_user = session.get("admin_user", DEFAULT_ADMIN_USERNAME)

    if request.method == "POST":
        action = request.form.get("action")

        if action == "update":
            current_password = request.form.get("current_password") or ""
            new_username = (request.form.get("new_username") or "").strip()
            new_password = request.form.get("new_password") or ""
            confirm_password = request.form.get("confirm_password") or ""

            ok, _ = verify_admin_credentials(current_user, current_password)
            if not ok:
                return redirect(url_for("manage_account", msg="Current password is incorrect.", msg_type="danger"))
            if not new_username or not new_password:
                return redirect(url_for("manage_account", msg="New username and new password are required.", msg_type="danger"))
            if new_password != confirm_password:
                return redirect(url_for("manage_account", msg="New password and confirmation do not match.", msg_type="danger"))
            if new_username != current_user and new_username in accounts:
                return redirect(url_for("manage_account", msg=f"Username '{new_username}' already exists.", msg_type="warning"))

            existing_info = accounts.pop(current_user, {})
            accounts[new_username] = {
                "password_hash": generate_password_hash(new_password),
                "role": existing_info.get("role", "Admin"),
                "created_at": existing_info.get("created_at", datetime.today().strftime("%Y-%m-%d")),
            }
            save_admin_accounts(accounts)
            session["admin_user"] = new_username
            return redirect(url_for("manage_account", msg=f"Updated credentials for '{new_username}'.", msg_type="success"))

        if action == "create":
            new_user = (request.form.get("username") or "").strip()
            new_pwd = request.form.get("password") or ""
            confirm_pwd = request.form.get("confirm_password") or ""
            role = (request.form.get("role") or "Owner").strip()
            if role not in ("Admin", "Owner"):
                role = "Owner"

            if not new_user or not new_pwd:
                return redirect(url_for("manage_account", msg="Username and password are required.", msg_type="danger"))
            if new_pwd != confirm_pwd:
                return redirect(url_for("manage_account", msg="Password and confirmation do not match.", msg_type="danger"))
            if new_user in accounts:
                return redirect(url_for("manage_account", msg=f"Account '{new_user}' already exists.", msg_type="warning"))

            accounts[new_user] = {
                "password_hash": generate_password_hash(new_pwd),
                "role": role,
                "created_at": datetime.today().strftime("%Y-%m-%d"),
            }
            save_admin_accounts(accounts)
            return redirect(url_for("manage_account", msg=f"Created new {role} account '{new_user}'.", msg_type="success"))

        if action == "delete":
            target_user = (request.form.get("target_username") or "").strip()
            if len(accounts) <= 1:
                return redirect(url_for("manage_account", msg="Cannot delete the last remaining account.", msg_type="danger"))
            if target_user == current_user:
                return redirect(url_for("manage_account", msg="Cannot delete the currently signed-in account.", msg_type="warning"))
            if target_user in accounts:
                accounts.pop(target_user)
                save_admin_accounts(accounts)
                return redirect(url_for("manage_account", msg=f"Deleted account '{target_user}'.", msg_type="success"))
            return redirect(url_for("manage_account", msg="Account not found.", msg_type="warning"))

    account_list = [
        {
            "username": uname,
            "role": info.get("role", "Admin"),
            "created_at": info.get("created_at", "-"),
            "is_current": uname == current_user,
        }
        for uname, info in accounts.items()
    ]
    return render_template(
        "account.html",
        accounts=account_list,
        current_user=current_user,
        msg=request.args.get("msg", ""),
        msg_type=request.args.get("msg_type", "info"),
    )

os.makedirs(REPORTS_FOLDER, exist_ok=True)

# Headers
WORKERS_HEADERS = [
    "Worker ID", "Full Name", "Gender", "Mobile Number", "Address",
    "Joining Date", "Next Billing Date", "Billing", "Product", "Status"
]
SALES_HEADERS = [
    "Sale ID", "Date", "Product", "Buyer", "Quantity",
    "Unit Price", "Total Amount", "Status"
]


# Create Excel with headers if not exists
def create_excel_if_not_exists(filename, headers):
    if not os.path.exists(filename):
        wb = Workbook()
        ws = wb.active
        ws.append(headers)
        wb.save(filename)

# Get next worker ID
def get_next_worker_id():
    create_excel_if_not_exists(WORKERS_FILE, WORKERS_HEADERS)
    wb = load_workbook(WORKERS_FILE)
    ws = wb.active
    ids = [row[0].value for row in ws.iter_rows(min_row=2) if isinstance(row[0].value, int)]
    return max(ids, default=0) + 1
def load_workers():
    if os.path.exists(WORKERS_FILE):
        return pd.read_excel(WORKERS_FILE)
    return pd.DataFrame(columns=WORKERS_HEADERS)


def load_products():
    if os.path.exists(PRODUCTS_FILE):
        return pd.read_excel(PRODUCTS_FILE)
    return pd.DataFrame(columns=["Product Name", "Rate"])


def load_sales():
    create_excel_if_not_exists(SALES_FILE, SALES_HEADERS)
    df = pd.read_excel(SALES_FILE)
    if df.empty:
        return pd.DataFrame(columns=SALES_HEADERS)
    for col in SALES_HEADERS:
        if col not in df.columns:
            df[col] = "" if col in ("Product", "Buyer", "Status", "Date") else 0
    df["Date_dt"] = pd.to_datetime(df["Date"], errors="coerce")
    df = df.dropna(subset=["Date_dt"]).copy()
    df["Date"] = df["Date_dt"].dt.strftime("%Y-%m-%d")
    df["Month"] = df["Date_dt"].dt.strftime("%Y-%m")
    df["Year"] = df["Date_dt"].dt.strftime("%Y")
    df["Quantity"] = pd.to_numeric(df["Quantity"], errors="coerce").fillna(0).astype(int)
    df["Unit Price"] = pd.to_numeric(df["Unit Price"], errors="coerce").fillna(0.0)
    df["Total Amount"] = pd.to_numeric(df["Total Amount"], errors="coerce").fillna(0.0)
    df["Sale ID"] = pd.to_numeric(df["Sale ID"], errors="coerce").fillna(0).astype(int)
    df["Product"] = df["Product"].fillna("").astype(str).str.strip()
    df["Buyer"] = df["Buyer"].fillna("Walk-in / Direct").astype(str).str.strip()
    df["Status"] = df["Status"].fillna("Paid").astype(str).str.strip()
    return df


def load_all_production():
    if not os.path.exists(REPORTS_FOLDER):
        return pd.DataFrame(columns=["Date", "Worker", "Product", "Quantity", "Rate", "Subtotal", "Date_dt", "Month", "Year"])

    frames = []
    for path in glob.glob(os.path.join(REPORTS_FOLDER, "*.xlsx")):
        if os.path.basename(path).startswith("~$"):
            continue
        try:
            df = pd.read_excel(path)
            if df.empty:
                continue
            if "Worker" not in df.columns:
                inferred_worker = os.path.splitext(os.path.basename(path))[0].replace("_", " ")
                df["Worker"] = inferred_worker
            frames.append(df)
        except Exception as e:
            print(f"⚠️ Error reading report {path}: {e}")

    if not frames:
        return pd.DataFrame(columns=["Date", "Worker", "Product", "Quantity", "Rate", "Subtotal", "Date_dt", "Month", "Year"])

    combined = pd.concat(frames, ignore_index=True)
    combined["Date_dt"] = pd.to_datetime(combined["Date"], errors="coerce")
    combined = combined.dropna(subset=["Date_dt"]).copy()
    combined["Date"] = combined["Date_dt"].dt.strftime("%Y-%m-%d")
    combined["Month"] = combined["Date_dt"].dt.strftime("%Y-%m")
    combined["Year"] = combined["Date_dt"].dt.strftime("%Y")
    combined["Worker"] = combined["Worker"].fillna("").astype(str).str.strip()
    combined["Product"] = combined["Product"].fillna("").astype(str).str.strip()
    combined["Quantity"] = pd.to_numeric(combined["Quantity"], errors="coerce").fillna(0).astype(int)
    combined["Rate"] = pd.to_numeric(combined["Rate"], errors="coerce").fillna(0.0)
    combined["Subtotal"] = pd.to_numeric(combined["Subtotal"], errors="coerce").fillna(0.0)
    return combined


def record_production_entry(worker_name, quantity, entry_date=None):
    workers_df = load_workers()
    if workers_df.empty or worker_name not in workers_df["Full Name"].values:
        raise ValueError(f"Worker '{worker_name}' not found")

    worker_row = workers_df[workers_df["Full Name"] == worker_name].iloc[0]
    product = str(worker_row["Product"])
    rate = get_product_rate(product)
    subtotal = round(int(quantity) * float(rate), 2)

    if entry_date:
        date_str = datetime.strptime(entry_date, "%Y-%m-%d").strftime("%Y-%m-%d")
    else:
        date_str = datetime.today().strftime("%Y-%m-%d")

    safe_name = worker_name.replace(" ", "_")
    os.makedirs(REPORTS_FOLDER, exist_ok=True)
    file_path = os.path.join(REPORTS_FOLDER, f"{safe_name}.xlsx")

    if os.path.exists(file_path):
        df = pd.read_excel(file_path)
    else:
        df = pd.DataFrame(columns=["Date", "Worker", "Product", "Quantity", "Rate", "Subtotal"])

    new_row = {
        "Date": date_str,
        "Worker": worker_name,
        "Product": product,
        "Quantity": int(quantity),
        "Rate": float(rate),
        "Subtotal": subtotal,
    }
    if df.empty:
        df = pd.DataFrame([new_row])
    else:
        df = pd.concat([df, pd.DataFrame([new_row])], ignore_index=True)
    df.to_excel(file_path, index=False)

    workers_df["Billing"] = pd.to_numeric(workers_df["Billing"], errors="coerce").fillna(0.0)
    idx = workers_df[workers_df["Full Name"] == worker_name].index[0]
    workers_df.at[idx, "Billing"] = round(float(workers_df.at[idx, "Billing"]) + subtotal, 2)
    workers_df.to_excel(WORKERS_FILE, index=False)
    return {
        "date": date_str,
        "worker": worker_name,
        "product": product,
        "quantity": int(quantity),
        "rate": float(rate),
        "subtotal": subtotal,
    }


def build_dashboard_payload(year=None, month=None, product=None, worker=None):
    workers_df = load_workers()
    products_df = load_products()
    prod_df = load_all_production()
    sales_df = load_sales()

    # Available filter options from unfiltered datasets
    all_years = sorted(
        set(prod_df["Year"].dropna().tolist() if not prod_df.empty else [])
        | set(sales_df["Year"].dropna().tolist() if not sales_df.empty else []),
        reverse=True,
    )
    all_months = sorted(
        set(prod_df["Month"].dropna().tolist() if not prod_df.empty else [])
        | set(sales_df["Month"].dropna().tolist() if not sales_df.empty else []),
        reverse=True,
    )
    all_products = sorted(
        set(products_df["Product Name"].dropna().astype(str).tolist() if not products_df.empty else [])
        | set(prod_df["Product"].dropna().astype(str).tolist() if not prod_df.empty else [])
        | set(sales_df["Product"].dropna().astype(str).tolist() if not sales_df.empty else [])
    )
    all_workers = sorted(
        set(workers_df["Full Name"].dropna().astype(str).tolist() if not workers_df.empty else [])
        | set(prod_df["Worker"].dropna().astype(str).tolist() if not prod_df.empty else [])
    )

    # Filter series for monthly timeline (exclude month filter so bars remain comparable)
    prod_timeline = prod_df.copy()
    sales_timeline = sales_df.copy()

    if year:
        if not prod_timeline.empty:
            prod_timeline = prod_timeline[prod_timeline["Year"] == year]
        if not sales_timeline.empty:
            sales_timeline = sales_timeline[sales_timeline["Year"] == year]
    if product:
        if not prod_timeline.empty:
            prod_timeline = prod_timeline[prod_timeline["Product"] == product]
        if not sales_timeline.empty:
            sales_timeline = sales_timeline[sales_timeline["Product"] == product]
    if worker and not prod_timeline.empty:
        prod_timeline = prod_timeline[prod_timeline["Worker"] == worker]

    timeline_months = sorted(
        set(prod_timeline["Month"].tolist() if not prod_timeline.empty else [])
        | set(sales_timeline["Month"].tolist() if not sales_timeline.empty else [])
    )

    monthly = []
    for m in timeline_months:
        p_m = prod_timeline[prod_timeline["Month"] == m] if not prod_timeline.empty else pd.DataFrame()
        s_m = sales_timeline[sales_timeline["Month"] == m] if not sales_timeline.empty else pd.DataFrame()
        produced_qty = int(p_m["Quantity"].sum()) if not p_m.empty else 0
        production_cost = round(float(p_m["Subtotal"].sum()), 2) if not p_m.empty else 0.0
        sold_qty = int(s_m["Quantity"].sum()) if not s_m.empty else 0
        sales_revenue = round(float(s_m["Total Amount"].sum()), 2) if not s_m.empty else 0.0
        label = datetime.strptime(m, "%Y-%m").strftime("%b %Y")
        monthly.append({
            "month": m,
            "label": label,
            "produced_qty": produced_qty,
            "production_cost": production_cost,
            "sold_qty": sold_qty,
            "sales_revenue": sales_revenue,
            "net_margin": round(sales_revenue - production_cost, 2),
        })

    # Apply month filter for KPIs, breakdowns, and logs
    prod_filtered = prod_timeline[prod_timeline["Month"] == month] if (month and not prod_timeline.empty) else prod_timeline
    sales_filtered = sales_timeline[sales_timeline["Month"] == month] if (month and not sales_timeline.empty) else sales_timeline

    # Product breakdown
    prod_grp = (
        prod_filtered.groupby("Product", as_index=False).agg(produced_qty=("Quantity", "sum"), production_cost=("Subtotal", "sum"))
        if not prod_filtered.empty
        else pd.DataFrame(columns=["Product", "produced_qty", "production_cost"])
    )
    sales_grp = (
        sales_filtered.groupby("Product", as_index=False).agg(sold_qty=("Quantity", "sum"), sales_revenue=("Total Amount", "sum"))
        if not sales_filtered.empty
        else pd.DataFrame(columns=["Product", "sold_qty", "sales_revenue"])
    )
    merged_prod = pd.merge(prod_grp, sales_grp, on="Product", how="outer")
    for col in ("produced_qty", "production_cost", "sold_qty", "sales_revenue"):
        merged_prod[col] = pd.to_numeric(merged_prod[col], errors="coerce").fillna(0)
    by_product = []
    for _, r in merged_prod.iterrows():
        by_product.append({
            "product": str(r["Product"]),
            "produced_qty": int(r["produced_qty"]),
            "production_cost": round(float(r["production_cost"]), 2),
            "sold_qty": int(r["sold_qty"]),
            "sales_revenue": round(float(r["sales_revenue"]), 2),
        })
    by_product.sort(key=lambda x: (x["produced_qty"] + x["sold_qty"]), reverse=True)

    # Worker breakdown
    by_worker = []
    if not prod_filtered.empty:
        w_grp = (
            prod_filtered.groupby("Worker", as_index=False)
            .agg(produced_qty=("Quantity", "sum"), production_cost=("Subtotal", "sum"), entries=("Quantity", "count"))
            .sort_values("produced_qty", ascending=False)
        )
        for _, r in w_grp.iterrows():
            by_worker.append({
                "worker": str(r["Worker"]),
                "produced_qty": int(r["produced_qty"]),
                "production_cost": round(float(r["production_cost"]), 2),
                "entries": int(r["entries"]),
            })

    # Pending worker billing from workers.xlsx
    pending_worker_billing = 0.0
    workers_summary = []
    worker_product_map = {}
    if not workers_df.empty:
        workers_df["Billing"] = pd.to_numeric(workers_df["Billing"], errors="coerce").fillna(0.0)
        for _, r in workers_df.iterrows():
            status = str(r.get("Status", "Pending"))
            billing = round(float(r.get("Billing", 0.0)), 2)
            if status.strip().lower() != "paid":
                pending_worker_billing += billing
            name = str(r.get("Full Name", ""))
            prod_name = str(r.get("Product", ""))
            worker_product_map[name] = prod_name
            workers_summary.append({
                "id": int(r["Worker ID"]) if pd.notna(r.get("Worker ID")) else 0,
                "name": name,
                "product": prod_name,
                "billing": billing,
                "next_billing": str(r.get("Next Billing Date", "")),
                "status": status,
            })

    product_rates = {}
    if not products_df.empty:
        for _, r in products_df.iterrows():
            if pd.notna(r.get("Product Name")) and pd.notna(r.get("Rate")):
                product_rates[str(r["Product Name"])] = round(float(r["Rate"]), 2)

    total_produced_qty = int(prod_filtered["Quantity"].sum()) if not prod_filtered.empty else 0
    total_production_cost = round(float(prod_filtered["Subtotal"].sum()), 2) if not prod_filtered.empty else 0.0
    total_sold_qty = int(sales_filtered["Quantity"].sum()) if not sales_filtered.empty else 0
    total_sales_revenue = round(float(sales_filtered["Total Amount"].sum()), 2) if not sales_filtered.empty else 0.0
    pending_sales_amount = (
        round(float(sales_filtered[sales_filtered["Status"].str.lower() != "paid"]["Total Amount"].sum()), 2)
        if not sales_filtered.empty
        else 0.0
    )

    production_logs = []
    if not prod_filtered.empty:
        sorted_prod = prod_filtered.sort_values("Date_dt", ascending=False)
        for _, r in sorted_prod.iterrows():
            production_logs.append({
                "date": str(r["Date"]),
                "worker": str(r["Worker"]),
                "product": str(r["Product"]),
                "quantity": int(r["Quantity"]),
                "rate": round(float(r["Rate"]), 2),
                "subtotal": round(float(r["Subtotal"]), 2),
            })

    sales_logs = []
    if not sales_filtered.empty:
        sorted_sales = sales_filtered.sort_values(["Date_dt", "Sale ID"], ascending=[False, False])
        for _, r in sorted_sales.iterrows():
            sales_logs.append({
                "sale_id": int(r["Sale ID"]),
                "date": str(r["Date"]),
                "product": str(r["Product"]),
                "buyer": str(r["Buyer"]),
                "quantity": int(r["Quantity"]),
                "unit_price": round(float(r["Unit Price"]), 2),
                "total_amount": round(float(r["Total Amount"]), 2),
                "status": str(r["Status"]),
            })

    return {
        "filters": {
            "years": all_years,
            "months": [{"value": m, "label": datetime.strptime(m, "%Y-%m").strftime("%b %Y")} for m in all_months],
            "products": all_products,
            "workers": all_workers,
        },
        "kpis": {
            "total_produced_qty": total_produced_qty,
            "total_production_cost": total_production_cost,
            "production_entries": len(production_logs),
            "total_sold_qty": total_sold_qty,
            "total_sales_revenue": total_sales_revenue,
            "sales_entries": len(sales_logs),
            "net_margin": round(total_sales_revenue - total_production_cost, 2),
            "pending_worker_billing": round(pending_worker_billing, 2),
            "pending_sales_amount": pending_sales_amount,
            "active_workers": len(workers_summary),
        },
        "monthly": monthly,
        "by_product": by_product,
        "by_worker": by_worker,
        "production_logs": production_logs,
        "sales_logs": sales_logs,
        "workers_summary": workers_summary,
        "meta": {
            "worker_product_map": worker_product_map,
            "product_rates": product_rates,
        },
    }

def get_worker_product(worker_name):
    df = load_workers()
    row = df[df['Full Name'] == worker_name]
    return row.iloc[0]['Product'] if not row.empty else ''

def get_product_rate(product_name):
    df = load_products()
    row = df[df['Product Name'] == product_name]
    return float(row.iloc[0]['Rate']) if not row.empty else 0.0

def update_worker_billing(worker_name, subtotal):
    df = load_workers()
    if worker_name in df['Full Name'].values:
        df.loc[df['Full Name'] == worker_name, 'Billing'] += subtotal
        df.to_excel(WORKERS_FILE, index=False)

def save_daily_report(worker_name, product, quantity, rate, subtotal):
    date = datetime.today().strftime('%Y-%m-%d')
    filename = os.path.join(DAILY_REPORT_FOLDER, f"{worker_name}.xlsx")

    if os.path.exists(filename):
        df = pd.read_excel(filename)
    else:
        df = pd.DataFrame(columns=['Date', 'Product', 'Quantity', 'Rate', 'Subtotal'])

    new_row = pd.DataFrame([{
        'Date': date,
        'Product': product,
        'Quantity': quantity,
        'Rate': rate,
        'Subtotal': subtotal
    }])

    df = pd.concat([df, new_row], ignore_index=True)
    df.to_excel(filename, index=False)


def open_excel_maximized(file_path):
    if os.name == 'nt':
        try:
            abs_path = os.path.abspath(file_path)
            subprocess.Popen(f'start "" /MAX excel "{abs_path}"', shell=True)
        except Exception as e:
            print("❌ Could not open Excel file:", e)
       


@app.route('/')
def home():
    dashboard_data = build_dashboard_payload()
    return render_template('home.html', dashboard_data=dashboard_data)


@app.route('/api/dashboard')
def api_dashboard():
    year = request.args.get('year') or None
    month = request.args.get('month') or None
    product = request.args.get('product') or None
    worker = request.args.get('worker') or None
    return jsonify(build_dashboard_payload(year=year, month=month, product=product, worker=worker))


@app.route('/api/production', methods=['POST'])
def api_add_production():
    data = request.get_json(silent=True) or {}
    worker_name = (data.get('worker_name') or '').strip()
    entry_date = (data.get('date') or '').strip() or None
    try:
        quantity = int(data.get('quantity', 0))
    except (TypeError, ValueError):
        return jsonify({"error": "Invalid quantity"}), 400

    if not worker_name or quantity <= 0:
        return jsonify({"error": "Worker and positive quantity are required"}), 400

    try:
        record = record_production_entry(worker_name, quantity, entry_date=entry_date)
    except ValueError as e:
        return jsonify({"error": str(e)}), 400

    return jsonify({"status": "ok", "record": record}), 201


@app.route('/api/sales', methods=['POST'])
def api_add_sale():
    data = request.get_json(silent=True) or {}
    sale_date = (data.get('date') or '').strip() or datetime.today().strftime("%Y-%m-%d")
    product = (data.get('product') or '').strip()
    buyer = (data.get('buyer') or '').strip() or "Direct Sale"
    status = (data.get('status') or 'Paid').strip()
    if status not in ("Paid", "Pending"):
        status = "Paid"

    try:
        datetime.strptime(sale_date, "%Y-%m-%d")
        quantity = int(data.get('quantity', 0))
        unit_price = float(data.get('unit_price', 0))
    except (TypeError, ValueError):
        return jsonify({"error": "Invalid date, quantity, or unit price"}), 400

    if not product or quantity <= 0 or unit_price < 0:
        return jsonify({"error": "Product, positive quantity, and valid price are required"}), 400

    create_excel_if_not_exists(SALES_FILE, SALES_HEADERS)
    wb = load_workbook(SALES_FILE)
    ws = wb.active
    existing_ids = [row[0].value for row in ws.iter_rows(min_row=2) if isinstance(row[0].value, int)]
    next_id = max(existing_ids, default=0) + 1
    total_amount = round(quantity * unit_price, 2)

    ws.append([next_id, sale_date, product, buyer, quantity, round(unit_price, 2), total_amount, status])
    wb.save(SALES_FILE)

    return jsonify({
        "status": "ok",
        "sale": {
            "sale_id": next_id,
            "date": sale_date,
            "product": product,
            "buyer": buyer,
            "quantity": quantity,
            "unit_price": round(unit_price, 2),
            "total_amount": total_amount,
            "status": status,
        }
    }), 201


@app.route('/api/sales/<int:sale_id>/toggle', methods=['PATCH'])
def api_toggle_sale(sale_id):
    if not os.path.exists(SALES_FILE):
        return jsonify({"error": "Sales file not found"}), 404
    wb = load_workbook(SALES_FILE)
    ws = wb.active
    for row in ws.iter_rows(min_row=2):
        if row[0].value == sale_id:
            current = str(row[7].value or "Pending").strip()
            new_status = "Pending" if current.lower() == "paid" else "Paid"
            row[7].value = new_status
            wb.save(SALES_FILE)
            return jsonify({"status": "ok", "sale_id": sale_id, "new_status": new_status})
    return jsonify({"error": "Sale not found"}), 404


@app.route('/api/sales/<int:sale_id>', methods=['DELETE'])
def api_delete_sale(sale_id):
    if not os.path.exists(SALES_FILE):
        return jsonify({"error": "Sales file not found"}), 404
    wb = load_workbook(SALES_FILE)
    ws = wb.active
    for row in ws.iter_rows(min_row=2):
        if row[0].value == sale_id:
            ws.delete_rows(row[0].row, 1)
            wb.save(SALES_FILE)
            return jsonify({"status": "ok", "deleted_id": sale_id})
    return jsonify({"error": "Sale not found"}), 404

def query_salary_report(worker_name=None, from_date=None, to_date=None, product=None):
    prod_df = load_all_production()
    workers_df = load_workers()
    products_df = load_products()

    filtered = prod_df.copy()
    if not filtered.empty:
        if worker_name:
            filtered = filtered[filtered["Worker"] == worker_name]
        if product:
            filtered = filtered[filtered["Product"] == product]
        if from_date:
            filtered = filtered[filtered["Date"] >= from_date]
        if to_date:
            filtered = filtered[filtered["Date"] <= to_date]
        filtered = filtered.sort_values("Date_dt", ascending=False)

    entries = []
    if not filtered.empty:
        for _, r in filtered.iterrows():
            entries.append({
                "date": str(r["Date"]),
                "worker": str(r["Worker"]),
                "product": str(r["Product"]),
                "quantity": int(r["Quantity"]),
                "rate": round(float(r["Rate"]), 2),
                "subtotal": round(float(r["Subtotal"]), 2),
            })

    worker_info_map = {}
    if not workers_df.empty:
        workers_df["Billing"] = pd.to_numeric(workers_df["Billing"], errors="coerce").fillna(0.0)
        for _, r in workers_df.iterrows():
            worker_info_map[str(r["Full Name"])] = {
                "product": str(r.get("Product", "")),
                "current_billing": round(float(r.get("Billing", 0.0)), 2),
                "next_billing": str(r.get("Next Billing Date", "")),
                "status": str(r.get("Status", "Pending")),
            }

    worker_summaries = []
    if not filtered.empty:
        grp = (
            filtered.groupby("Worker", as_index=False)
            .agg(total_qty=("Quantity", "sum"), total_earned=("Subtotal", "sum"), entries=("Quantity", "count"))
            .sort_values("total_earned", ascending=False)
        )
        for _, r in grp.iterrows():
            w_name = str(r["Worker"])
            info = worker_info_map.get(w_name, {})
            worker_summaries.append({
                "worker": w_name,
                "product": info.get("product", ""),
                "entries": int(r["entries"]),
                "total_qty": int(r["total_qty"]),
                "total_earned": round(float(r["total_earned"]), 2),
                "current_billing": info.get("current_billing", 0.0),
                "next_billing": info.get("next_billing", "-"),
                "status": info.get("status", "Pending"),
            })

    all_workers = sorted(
        set(workers_df["Full Name"].dropna().astype(str).tolist() if not workers_df.empty else [])
        | set(prod_df["Worker"].dropna().astype(str).tolist() if not prod_df.empty else [])
    )
    all_products = sorted(
        set(products_df["Product Name"].dropna().astype(str).tolist() if not products_df.empty else [])
        | set(prod_df["Product"].dropna().astype(str).tolist() if not prod_df.empty else [])
    )

    return {
        "entries": entries,
        "worker_summaries": worker_summaries,
        "totals": {
            "entries": len(entries),
            "total_qty": sum(e["quantity"] for e in entries),
            "total_salary": round(sum(e["subtotal"] for e in entries), 2),
        },
        "workers": all_workers,
        "products": all_products,
        "filters": {
            "worker_name": worker_name or "",
            "from_date": from_date or "",
            "to_date": to_date or "",
            "product": product or "",
        },
    }


def make_excel_download(sheets, filename):
    """Build an in-memory multi-sheet .xlsx response."""
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for sheet_name, df in sheets.items():
            df.to_excel(writer, sheet_name=sheet_name[:31], index=False)
    output.seek(0)
    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/reset-dates")
def reset_dates():
    if not os.path.exists(WORKERS_FILE):
        return redirect(url_for("list_workers", msg="workers.xlsx not found", msg_type="danger"))

    try:
        wb = load_workbook(WORKERS_FILE)
        ws = wb.active
        changes = 0

        for row in ws.iter_rows(min_row=2):
            status_cell = row[9]
            joining_cell = row[5]
            billing_cell = row[6]
            billing_amount_cell = row[7]

            if str(status_cell.value).strip().lower() == "paid":
                try:
                    joining_date = datetime.strptime(str(joining_cell.value)[:10], "%Y-%m-%d")
                    billing_date = datetime.strptime(str(billing_cell.value)[:10], "%Y-%m-%d")

                    new_joining = joining_date + relativedelta(months=1)
                    new_billing = billing_date + relativedelta(months=1)

                    joining_cell.value = new_joining.strftime("%Y-%m-%d")
                    billing_cell.value = new_billing.strftime("%Y-%m-%d")
                    billing_amount_cell.value = 0
                    status_cell.value = "Pending"
                    changes += 1
                except Exception as e:
                    print("⚠️ Error updating row:", e)
                    continue

        if ws.max_row >= 2:
            dv = DataValidation(type="list", formula1='"Pending,Paid"', allow_blank=True)
            ws.add_data_validation(dv)
            dv.add(f"J2:J{ws.max_row}")

        if changes > 0:
            wb.save(WORKERS_FILE)
            return redirect(url_for(
                "list_workers",
                msg=f"Updated {changes} paid worker(s): billing reset to ₹0, dates shifted +1 month, and status set to Pending.",
                msg_type="success",
            ))
        return redirect(url_for(
            "list_workers",
            msg="No 'Paid' workers found to reset.",
            msg_type="warning",
        ))
    except Exception as e:
        return redirect(url_for("list_workers", msg=f"Error resetting dates: {e}", msg_type="danger"))


@app.route('/list')
def list_workers():
    create_excel_if_not_exists(WORKERS_FILE, WORKERS_HEADERS)
    df = load_workers()
    workers = []
    pending_billing = 0.0
    paid_count = 0
    pending_count = 0

    if not df.empty:
        df["Billing"] = pd.to_numeric(df["Billing"], errors="coerce").fillna(0.0)
        for _, r in df.iterrows():
            status = str(r.get("Status", "Pending")).strip() or "Pending"
            billing = round(float(r.get("Billing", 0.0)), 2)
            if status.lower() == "paid":
                paid_count += 1
            else:
                pending_count += 1
                pending_billing += billing

            workers.append({
                "id": int(r["Worker ID"]) if pd.notna(r.get("Worker ID")) else 0,
                "name": str(r.get("Full Name", "")),
                "gender": str(r.get("Gender", "")),
                "mobile": str(r.get("Mobile Number", "")),
                "address": str(r.get("Address", "")),
                "joining_date": str(r.get("Joining Date", ""))[:10],
                "next_billing": str(r.get("Next Billing Date", ""))[:10],
                "billing": billing,
                "product": str(r.get("Product", "")),
                "status": status,
            })

    return render_template(
        "workers.html",
        workers=workers,
        stats={
            "total": len(workers),
            "pending_count": pending_count,
            "paid_count": paid_count,
            "pending_billing": round(pending_billing, 2),
        },
        msg=request.args.get("msg", ""),
        msg_type=request.args.get("msg_type", "info"),
    )


@app.route('/workers/<int:worker_id>/toggle-status', methods=['POST'])
def toggle_worker_status(worker_id):
    if not os.path.exists(WORKERS_FILE):
        return redirect(url_for("list_workers", msg="workers.xlsx not found", msg_type="danger"))
    wb = load_workbook(WORKERS_FILE)
    ws = wb.active
    for row in ws.iter_rows(min_row=2):
        if row[0].value == worker_id:
            current = str(row[9].value or "Pending").strip()
            new_status = "Pending" if current.lower() == "paid" else "Paid"
            row[9].value = new_status
            wb.save(WORKERS_FILE)
            return redirect(url_for("list_workers", msg=f"Updated worker #{worker_id} status to {new_status}.", msg_type="success"))
    return redirect(url_for("list_workers", msg="Worker not found.", msg_type="warning"))


@app.route('/workers/<int:worker_id>/delete', methods=['POST'])
def delete_worker(worker_id):
    if not os.path.exists(WORKERS_FILE):
        return redirect(url_for("list_workers", msg="workers.xlsx not found", msg_type="danger"))
    wb = load_workbook(WORKERS_FILE)
    ws = wb.active
    for row in ws.iter_rows(min_row=2):
        if row[0].value == worker_id:
            w_name = str(row[1].value or "")
            ws.delete_rows(row[0].row, 1)
            wb.save(WORKERS_FILE)
            return redirect(url_for("list_workers", msg=f"Removed worker {w_name}.", msg_type="success"))
    return redirect(url_for("list_workers", msg="Worker not found.", msg_type="warning"))


@app.route('/download/workers')
def download_workers():
    create_excel_if_not_exists(WORKERS_FILE, WORKERS_HEADERS)
    df = load_workers()
    if df.empty:
        df = pd.DataFrame(columns=WORKERS_HEADERS)
    fmt = request.args.get("format", "xlsx").lower()
    if fmt == "csv":
        csv_bytes = io.BytesIO(df.to_csv(index=False).encode("utf-8-sig"))
        return send_file(csv_bytes, as_attachment=True, download_name="workers_report.csv", mimetype="text/csv")
    return make_excel_download({"Workers": df}, "workers_report.xlsx")


@app.route('/register', methods=['GET', 'POST'])
def register():
    next_id = get_next_worker_id()

    create_excel_if_not_exists(PRODUCTS_FILE, ['Product Name', 'Rate'])
    wb_prod = load_workbook(PRODUCTS_FILE)
    ws_prod = wb_prod.active
    products = [row[0].value for row in ws_prod.iter_rows(min_row=2) if row[0].value]

    if request.method == 'POST':
        name = request.form.get('name')
        gender = request.form.get('gender')
        mobile = request.form.get('mobile')
        address = request.form.get('address')
        start_date = request.form.get('start_date')
        product = request.form.get('product')

        if not all([name, gender, mobile, address, start_date, product]):
            return "❌ All fields are required", 400
        if not (mobile.isdigit() and len(mobile) == 10 and mobile[0] in '987'):
            return "❌ Invalid mobile number", 400

        next_billing = (datetime.strptime(start_date, "%Y-%m-%d") + relativedelta(months=1)).strftime('%Y-%m-%d')

        wb = load_workbook(WORKERS_FILE)
        ws = wb.active
        ws.append([
            next_id, name, gender, mobile, address, start_date,
            next_billing, 0, product, "Pending"
        ])
        dv = DataValidation(type="list", formula1='"Pending,Paid"', showDropDown=True)
        ws.add_data_validation(dv)
        dv.add(f"J{ws.max_row}")
        wb.save(WORKERS_FILE)
        return redirect(url_for("list_workers", msg=f"Registered worker {name} successfully.", msg_type="success"))

    return render_template('register.html', next_id=next_id, products=products)


@app.route("/products", methods=["GET", "POST"])
def manage_products():
    if not os.path.exists(PRODUCTS_FILE):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Products"
        ws.append(["Product Name", "Rate"])
        wb.save(PRODUCTS_FILE)

    wb = openpyxl.load_workbook(PRODUCTS_FILE)
    ws = wb.active

    if request.method == "POST":
        action = request.form.get("action")

        if action == "add":
            pname = (request.form.get("pname") or "").strip()
            rate = request.form.get("rate")
            if pname and rate is not None:
                try:
                    rate_val = round(float(rate), 2)
                    if rate_val < 0:
                        return redirect(url_for("manage_products", msg="Rate cannot be negative.", msg_type="danger"))
                except ValueError:
                    return redirect(url_for("manage_products", msg="Invalid price value.", msg_type="danger"))

                existing = [str(row[0].value).strip().lower() for row in ws.iter_rows(min_row=2) if row[0].value]
                if pname.lower() in existing:
                    return redirect(url_for("manage_products", msg=f"Product '{pname}' already exists. Use Update Price instead.", msg_type="warning"))

                ws.append([pname, rate_val])
                wb.save(PRODUCTS_FILE)
                return redirect(url_for("manage_products", msg=f"Added product '{pname}' at ₹{rate_val:.2f}.", msg_type="success"))

        elif action == "update":
            pname = (request.form.get("update_product") or "").strip()
            new_rate = request.form.get("rate")
            if pname and new_rate is not None:
                try:
                    rate_val = round(float(new_rate), 2)
                    if rate_val < 0:
                        return redirect(url_for("manage_products", msg="Price cannot be negative.", msg_type="danger"))
                except ValueError:
                    return redirect(url_for("manage_products", msg="Invalid price entered.", msg_type="danger"))

                for row in ws.iter_rows(min_row=2):
                    if str(row[0].value or "").strip() == pname:
                        row[1].value = rate_val
                        wb.save(PRODUCTS_FILE)
                        return redirect(url_for("manage_products", msg=f"Updated price for '{pname}' to ₹{rate_val:.2f}.", msg_type="success"))
                return redirect(url_for("manage_products", msg=f"Product '{pname}' not found.", msg_type="warning"))

        elif action == "delete":
            pname = (request.form.get("delete_product") or "").strip()
            if pname:
                for row in ws.iter_rows(min_row=2):
                    if str(row[0].value or "").strip() == pname:
                        ws.delete_rows(row[0].row, 1)
                        wb.save(PRODUCTS_FILE)
                        return redirect(url_for("manage_products", msg=f"Deleted product '{pname}'.", msg_type="success"))

        return redirect("/products")

    products = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] and row[1] is not None:
            products.append((row[0], float(row[1])))

    return render_template(
        "products.html",
        products=products,
        msg=request.args.get("msg", ""),
        msg_type=request.args.get("msg_type", "info"),
    )


@app.route("/work-entry", methods=["GET", "POST"])
def work_entry():
    create_excel_if_not_exists(WORKERS_FILE, WORKERS_HEADERS)
    workers_df = pd.read_excel(WORKERS_FILE)
    worker_names = workers_df["Full Name"].dropna().tolist() if not workers_df.empty else []
    worker_product_map = dict(zip(workers_df["Full Name"], workers_df["Product"])) if not workers_df.empty else {}

    if request.method == "POST":
        name = request.form["worker_name"]
        quantity = int(request.form["quantity"])
        entry_date = (request.form.get("entry_date") or "").strip() or None
        record_production_entry(name, quantity, entry_date=entry_date)
        return redirect(url_for("work_entry", msg=f"Recorded {quantity} pcs for {name}.", msg_type="success"))

    return render_template(
        "work_entry.html",
        workers=worker_names,
        worker_product_map=worker_product_map,
        msg=request.args.get("msg", ""),
        msg_type=request.args.get("msg_type", "info"),
    )


@app.route("/salary-report")
def salary_report():
    worker_name = (request.args.get("worker_name") or "").strip() or None
    from_date = (request.args.get("from_date") or "").strip() or None
    to_date = (request.args.get("to_date") or "").strip() or None
    product = (request.args.get("product") or "").strip() or None
    report = query_salary_report(worker_name=worker_name, from_date=from_date, to_date=to_date, product=product)
    return render_template("salary_report.html", report=report)


@app.route("/view-report-excel/<worker_name>")
def view_report_excel(worker_name):
    return redirect(url_for("salary_report", worker_name=worker_name))


@app.route("/view-report-excel-filtered")
def view_filtered_report():
    worker_name = (request.args.get("worker_name") or "").strip()
    from_date = (request.args.get("from_date") or "").strip()
    to_date = (request.args.get("to_date") or "").strip()
    return redirect(url_for("salary_report", worker_name=worker_name, from_date=from_date, to_date=to_date))


@app.route("/download/salary-report")
def download_salary_report():
    worker_name = (request.args.get("worker_name") or "").strip() or None
    from_date = (request.args.get("from_date") or "").strip() or None
    to_date = (request.args.get("to_date") or "").strip() or None
    product = (request.args.get("product") or "").strip() or None
    fmt = request.args.get("format", "xlsx").lower()

    report = query_salary_report(worker_name=worker_name, from_date=from_date, to_date=to_date, product=product)
    detail_cols = ["Date", "Worker", "Product", "Quantity", "Rate (₹)", "Subtotal (₹)"]
    detail_df = pd.DataFrame([
        {
            "Date": e["date"],
            "Worker": e["worker"],
            "Product": e["product"],
            "Quantity": e["quantity"],
            "Rate (₹)": e["rate"],
            "Subtotal (₹)": e["subtotal"],
        }
        for e in report["entries"]
    ], columns=detail_cols)

    if fmt == "csv":
        csv_bytes = io.BytesIO(detail_df.to_csv(index=False).encode("utf-8-sig"))
        return send_file(csv_bytes, as_attachment=True, download_name="salary_report.csv", mimetype="text/csv")

    summary_cols = ["Worker", "Product", "Entries", "Total Quantity", "Total Earned (₹)", "Current Billing (₹)", "Next Billing Date", "Status"]
    summary_df = pd.DataFrame([
        {
            "Worker": w["worker"],
            "Product": w["product"],
            "Entries": w["entries"],
            "Total Quantity": w["total_qty"],
            "Total Earned (₹)": w["total_earned"],
            "Current Billing (₹)": w["current_billing"],
            "Next Billing Date": w["next_billing"],
            "Status": w["status"],
        }
        for w in report["worker_summaries"]
    ], columns=summary_cols)

    return make_excel_download(
        {"Salary Detail": detail_df, "Worker Summary": summary_df},
        "salary_production_report.xlsx",
    )


@app.route("/sales")
def sales_page():
    payload = build_dashboard_payload()
    return render_template("sales.html", dashboard_data=payload)


@app.route("/download/sales")
def download_sales():
    df = load_sales()
    export_cols = ["Sale ID", "Date", "Product", "Buyer", "Quantity", "Unit Price", "Total Amount", "Status"]
    export_df = df[export_cols] if not df.empty else pd.DataFrame(columns=export_cols)
    fmt = request.args.get("format", "xlsx").lower()
    if fmt == "csv":
        csv_bytes = io.BytesIO(export_df.to_csv(index=False).encode("utf-8-sig"))
        return send_file(csv_bytes, as_attachment=True, download_name="monthly_sellings_report.csv", mimetype="text/csv")
    return make_excel_download({"Monthly Sellings": export_df}, "monthly_sellings_report.xlsx")


@app.route("/download/dashboard-report")
def download_dashboard_report():
    year = request.args.get("year") or None
    month = request.args.get("month") or None
    product = request.args.get("product") or None
    worker = request.args.get("worker") or None

    payload = build_dashboard_payload(year=year, month=month, product=product, worker=worker)

    monthly_df = pd.DataFrame(payload["monthly"], columns=[
        "month", "label", "produced_qty", "production_cost", "sold_qty", "sales_revenue", "net_margin"
    ])
    prod_df = pd.DataFrame(payload["production_logs"], columns=[
        "date", "worker", "product", "quantity", "rate", "subtotal"
    ])
    sales_df = pd.DataFrame(payload["sales_logs"], columns=[
        "sale_id", "date", "product", "buyer", "quantity", "unit_price", "total_amount", "status"
    ])
    workers_df = pd.DataFrame(payload["workers_summary"], columns=[
        "id", "name", "product", "billing", "next_billing", "status"
    ])

    return make_excel_download(
        {
            "Monthly Summary": monthly_df,
            "Production Logs": prod_df,
            "Monthly Sellings": sales_df,
            "Workers": workers_df,
        },
        "garment_dashboard_report.xlsx",
    )


if __name__ == '__main__':
    create_excel_if_not_exists(WORKERS_FILE, WORKERS_HEADERS)
    create_excel_if_not_exists(PRODUCTS_FILE, ["Product Name", "Rate"])
    create_excel_if_not_exists(SALES_FILE, SALES_HEADERS)
    app.run(debug=True)
