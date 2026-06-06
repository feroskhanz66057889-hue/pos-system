
from flask import (Flask,render_template,request,jsonify,redirect,session,flash,url_for)
from flask import (Flask,render_template,request,redirect,session,flash)
from flask import render_template, request, redirect
from datetime import datetime, timedelta
from flask import send_from_directory
from collections import defaultdict
from flask import jsonify
from flask import Flask
import win32print
import tempfile
import secrets
import win32api
import json
import os
import csv
import ast
import time

REPORT_INDEX_FILE = "reports/index.json"
SALES_FILE = "data/sales.json"
PRODUCT_FILE = "data/products.json"
# ---------------- FILES ----------------
USERS_FILE = "users.csv"
PRODUCT_FILE = "products.csv"
REFUND_FILE = "refunds.csv"
SALES_FILE = "sales.csv"
RECEIVED_FILE = "received_orders.csv"
UPLOAD_FOLDER = "static/uploads"
DELETED_ORDERS_FILE = "deleted_orders.csv"
RECEIVED_ORDERS_FILE = "received_orders.csv"
LOGIN_LOG_FILE = "login_logs.csv"
DELETED_FILE = "deleted_orders.csv"

os.makedirs(UPLOAD_FOLDER, exist_ok=True)
REPORT_FOLDER = "reports"

os.makedirs(REPORT_FOLDER, exist_ok=True)

app = Flask(__name__)
import secrets
app.secret_key = secrets.token_hex(16)

# ================= PERMISSION HELPER =================

def has_permission(permission):
    return (
        session.get("role") == "admin"
        or session.get(permission) == "yes"
    )

if not os.path.exists(USERS_FILE):

    with open(
        USERS_FILE,
        "w",
        newline="",
        encoding="utf-8"
    ) as f:

        writer = csv.DictWriter(
            f,
            fieldnames=[
                "username",
                "password",
                "role"
            ]
        )

        writer.writeheader()

        writer.writerow({

            "username": "admin",
            "password": "1234",
            "role": "admin"

        })


def load_users():

    users = []

    if os.path.exists(USERS_FILE):

        with open(
            USERS_FILE,
            newline="",
            encoding="utf-8"
        ) as f:

            users = list(csv.DictReader(f))

    return users


def save_users(users):

    fieldnames = [
        "username",
        "password",
        "role",
        "view_reports",
        "refunds",
        "inventory",
        "dashboard",
        "pos",
        "online"
    ]

    clean_rows = []

    for row in users:
        clean_rows.append({
            "username": row.get("username", ""),
            "password": row.get("password", ""),
            "role": row.get("role", ""),
            "view_reports": row.get("view_reports", "no"),
            "refunds": row.get("refunds", "no"),
            "inventory": row.get("inventory", "no"),
            "dashboard": row.get("dashboard", "no"),
            "pos": row.get("pos", "no"),
            "online": row.get("online", "0")
        })

    with open(USERS_FILE, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(
            f,
            fieldnames=fieldnames,
            extrasaction="ignore"
        )

        writer.writeheader()
        writer.writerows(clean_rows)


def is_admin():

    return session.get("role") == "admin"


def get_products():
    products = []

    try:
        with open("products.csv", "r", encoding="utf-8") as file:
            reader = csv.DictReader(file)

            for row in reader:
                products.append(row)

    except FileNotFoundError:
        print("products.csv not found")

    return products

def save_report_index(filename):

    os.makedirs("reports", exist_ok=True)

    index = []

    if os.path.exists(REPORT_INDEX_FILE):
        with open(REPORT_INDEX_FILE, "r") as f:
            index = json.load(f)

    index.append({
        "filename": filename,
        "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    })

    with open(REPORT_INDEX_FILE, "w") as f:
        json.dump(index, f, indent=4)


def load_csv(file_path):

    if not os.path.exists(file_path):
        return []

    with open(file_path, newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))

def load_deleted_orders():
    data = []

    if not os.path.exists(DELETED_FILE):
        return data

    with open(DELETED_FILE, "r", newline="", encoding="utf-8") as f:
        reader = csv.DictReader(f)

        for row in reader:
            data.append(row)

    return data


# =========================
# SAVE CSV
# =========================
def save_csv(file_path, rows):

    if not rows:
        return

    with open(file_path, "w", newline="", encoding="utf-8") as f:

        writer = csv.DictWriter(
            f,
            fieldnames=rows[0].keys()
        )

        writer.writeheader()
        writer.writerows(rows)

def save_deleted_orders(data):
    fieldnames = [
        "order_code",
        "product",
        "qty",
        "unit",
        "supplier",
        "mobile",
        "email",
        "address",
        "cost",
        "invoice_no",
        "invoice_amount",
        "paid_amount",
        "balance",
        "payment_done_by",
        "delivered_by",
        "received_date",
        "received_qty"
    ]

    with open("deleted_orders.csv", "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)

        writer.writeheader()

        for row in data:
            # SAFE WRITE (avoid crash if missing keys)
            clean_row = {key: row.get(key, "") for key in fieldnames}
            writer.writerow(clean_row)

# ================= LOAD DATA =================
def load_json(file):
    try:
        with open(file, "r") as f:
            return json.load(f)
    except:
        return []

import json
from collections import defaultdict

def get_sold_map():

    sold_map = defaultdict(int)

    for sale in load_sales():   # your existing function

        items = sale.get("items", [])

        # items is JSON string sometimes
        if isinstance(items, str):
            items = json.loads(items)

        for item in items:

            barcode = str(item.get("barcode", "")).strip()
            qty = int(item.get("qty", 0))

            sold_map[barcode] += qty

    return dict(sold_map)

def save_json(file, data):
    with open(file, "w") as f:
        json.dump(data, f, indent=4)

def print_receipt(text):

    try:
        printer_name = win32print.GetDefaultPrinter()
        print("USING PRINTER:", printer_name)

        filename = tempfile.mktemp(".txt")

        with open(filename, "w", encoding="utf-8") as f:
            f.write(text)

        # FORCE PRINT USING NOTEPAD (VERY STABLE)
        win32api.ShellExecute(
            0,
            "printto",
            filename,
            f'"{printer_name}"',
            ".",
            0
        )

        print("PRINT SENT SUCCESSFULLY")
        return True

    except Exception as e:
        print("PRINT ERROR:", e)
        return False


def generate_order_code():

    year = datetime.now().year

    numbers = []

    files = ["orders.csv", "received_orders.csv"]

    for file_name in files:

        if os.path.exists(file_name):

            with open(file_name, "r", newline="", encoding="utf-8") as f:

                reader = csv.DictReader(f)

                for row in reader:

                    code = row.get("order_code", "")

                    if code.startswith(f"ORDER-{year}-"):

                        try:
                            num = int(code.split("-")[-1])
                            numbers.append(num)

                        except:
                            pass

    next_no = max(numbers, default=0) + 1

    return f"ORDER-{year}-{str(next_no).zfill(2)}"


def init_file(file, header):
    if not os.path.exists(file):
        with open(file, "w", newline="", encoding="utf-8") as f:
            csv.writer(f).writerow(header)

init_file(PRODUCT_FILE, [
    "barcode",
    "name",
    "cost",
    "sell",
    "discount",
    "stock",
    "unit",
    "image",
    "expire_date",
    "removed_qty"
])
init_file(SALES_FILE, [
    "id",
    "date",

    "payment_method",

    "gross",
    "total",
    "profit",

    "item_discount",
    "bill_discount",

    "cash",

    "card_type",
    "card_amount",

    "bank_ref",

    "mix_cash",
    "mix_card",
    "mix_type",

    "balance",

    "items",
    "units",

    "refund_status",
    "refund_reason",
    "refund_name",
    "refund_mobile"
])

init_file(REFUND_FILE, [
    "id",
    "bill_id",
    "date",
    "name",
    "mobile",
    "reason",
    "items",
    "total"
])

init_file(RECEIVED_FILE, [
    "order_code",
    "product",
    "qty",
    "unit",

    "supplier",
    "mobile",
    "email",
    "address",

    "received_date",

    "invoice_no",

    "delivered_by",

    "received_qty",

    "cost",

    "invoice_amount",

    "paid_amount",

    "balance",

    "payment_done_by"
])


# ---------------- SAFE ----------------
def to_float(v):
    try:
        return float(v)
    except:
        return 0.0

def to_int(v):
    try:
        return int(v)
    except:
        return 0

# ---------------- AUTH ----------------
def auth():
    return session.get("user") is not None

def load_refunds():
    import json, os

    if not os.path.exists("refunds.json"):
        return []

    with open("refunds.json", "r") as f:
        return json.load(f)


def get_expired_products(products):
    today = datetime.today().date()
    expired = []

    for p in products:
        try:
            if not p.get("expire_date"):
                continue

            exp = datetime.strptime(p["expire_date"], "%Y-%m-%d").date()

            if exp < today:
                expired.append(p)

        except:
            pass

    return expired


def get_expiring_products(products, days=5):
    today = datetime.today().date()
    limit = today + timedelta(days=days)

    expiring = []

    for p in products:
        try:
            if not p.get("expire_date"):
                continue

            exp = datetime.strptime(p["expire_date"], "%Y-%m-%d").date()

            if today <= exp <= limit:
                expiring.append(p)

        except:
            pass

    return expiring


def get_sales():
    sales = []

    if os.path.exists(SALES_FILE):
        with open(SALES_FILE, "r", encoding="utf-8") as f:
            reader = csv.DictReader(f)
            for row in reader:
                sales.append(row)

    return sales


def build_sold_map(sales):
    sold_map = {}

    for s in sales:
        try:
            barcode = s.get("barcode")
            qty = int(s.get("qty", 0))
        except:
            continue

        if not barcode:
            continue

        sold_map[barcode] = sold_map.get(barcode, 0) + qty


    for s in sales:
        barcode = str(s["barcode"])
        sold_map[barcode] = sold_map.get(barcode, 0) + s["qty"]

    return sold_map

def get_sales_analysis(sales):
    item_count = {}

    total_profit = {}

    for s in sales:
        try:
            items = ast.literal_eval(s.get("items", "[]"))
        except:
            items = []

        for i in items:
            name = i.get("name")
            qty = int(i.get("qty", 1))

            if not name:
                continue

            item_count[name] = item_count.get(name, 0) + qty

    # FAST / SLOW
    sorted_items = sorted(item_count.items(), key=lambda x: x[1], reverse=True)

    fast_selling = [{"name": k, "qty": v} for k, v in sorted_items[:5]]
    slow_selling = [{"name": k, "qty": v} for k, v in sorted_items[-5:]]

    return fast_selling, slow_selling


def load_sales():
    sales = []

    if os.path.exists(SALES_FILE):
        with open(SALES_FILE, newline="", encoding="utf-8") as f:
            reader = csv.DictReader(f)
            for row in reader:
                sales.append(row)

    return sales

def get_expiring_products(products):

    expiring = []
    today = datetime.today().date()

    for p in products:

        try:
            expiry_date = datetime.strptime(
                p.get("expire_date", ""),
                "%Y-%m-%d"
            ).date()

            days_left = (expiry_date - today).days

            if 0 <= days_left <= 5:
                expiring.append(p)

        except:
            continue

    return expiring

def log_login(username, role, status):
    file_exists = os.path.exists("login_logs.csv")

    with open("login_logs.csv", "a", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)

        # write header only once
        if not file_exists:
            writer.writerow(["username", "role", "time", "status"])

        writer.writerow([
            username,
            role,
            datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            status
        ])

# ---------------- PRODUCT FUNCTIONS ----------------
def load_products():
    data = []

    if os.path.exists(PRODUCT_FILE):
        with open(PRODUCT_FILE, newline="", encoding="utf-8") as f:
            for p in csv.DictReader(f):

                data.append({
                    # ================= BASIC =================
                    "barcode": p.get("barcode", ""),
                    "name": p.get("name", ""),

                    "cost": to_float(p.get("cost", 0)),
                    "sell": to_float(p.get("sell", 0)),
                    "discount": to_float(p.get("discount", 0)),

                    "stock": to_int(p.get("stock", 0)),
                    "unit": p.get("unit", ""),

                    "image": p.get("image", ""),
                    "expire_date": p.get("expire_date", ""),

                    "removed_qty": to_int(p.get("removed_qty", 0)),

                    # ================= SUPPLIER DETAILS =================
                    "supplier_name": p.get("supplier_name", ""),
                    "supplier_tel": p.get("supplier_tel", ""),
                    "supplier_mobile": p.get("supplier_mobile", ""),
                    "supplier_email": p.get("supplier_email", ""),
                    "supplier_address": p.get("supplier_address", "")
                })

    return data
    return data

def save_products(data):
    with open(PRODUCT_FILE, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)

        w.writerow([
            "barcode",
            "name",
            "cost",
            "sell",
            "discount",
            "stock",
            "unit",
            "image",
            "expire_date",

            "supplier_name",
            "supplier_tel",
            "supplier_mobile",
            "supplier_email",
            "supplier_address",

            "removed_qty"
        ])

        for p in data:
            w.writerow([
                p.get("barcode", ""),
                p.get("name", ""),
                p.get("cost", 0),
                p.get("sell", 0),
                p.get("discount", 0),
                p.get("stock", 0),
                p.get("unit", ""),
                p.get("image", ""),
                p.get("expire_date", ""),

                p.get("supplier_name", ""),
                p.get("supplier_tel", ""),
                p.get("supplier_mobile", ""),
                p.get("supplier_email", ""),
                p.get("supplier_address", ""),

                p.get("removed_qty", 0)
            ])

# ---------------- INVENTORY REPORT ----------------
@app.route("/inventory_report")
def inventory_report():


    products = load_products()
    sales = load_sales()

    # ================= EXPIRING =================
    expiring_products = get_expiring_products(products)

    # ================= SOLD MAP =================
    sold_map = {}

    for s in sales:

        try:
            items = ast.literal_eval(s.get("items", "[]"))

            if not isinstance(items, list):
                items = []

        except:
            items = []

        for item in items:

            barcode = str(item.get("barcode", "")).strip()

            try:
                qty = int(item.get("qty", 0))
            except:
                qty = 0

            if barcode:
                sold_map[barcode] = sold_map.get(barcode, 0) + qty

    # ================= PRODUCT REPORT =================
    products_report = []

    for p in products:

        barcode = str(p.get("barcode", "")).strip()

        try:
            cost = float(p.get("cost", 0))
        except:
            cost = 0

        try:
            sell = float(p.get("sell", 0))
        except:
            sell = 0

        try:
            stock = int(p.get("stock", 0))
        except:
            stock = 0

        sold_qty = sold_map.get(barcode, 0)

        available_qty = stock

        profit = sell - cost

        products_report.append({
            "name": p.get("name", ""),
            "barcode": barcode,
            "expire": p.get("expire_date", ""),
            "cost": cost,
            "sell": sell,
            "discount": p.get("discount", 0),
            "stock": stock,
            "sold_qty": sold_qty,
            "available_qty": available_qty,
            "profit": profit
        })

    # ================= FAST / SLOW =================
    fast_selling, slow_selling = get_sales_analysis(sales)

    # ================= RETURN =================
    return render_template(
    "inventory_report.html",
    products_report=products_report,
    expiring_products=expiring_products,
    fast_selling=fast_selling,
    slow_selling=slow_selling
)

    # ================= SOLD MAP =================
    sold_map = {}

    for s in sales:
        try:
            items = ast.literal_eval(s.get("items", "[]"))
        except:
            items = []

        for item in items:
            barcode = str(item.get("barcode", "")).strip()
            qty = int(item.get("qty", 0))
            sold_map[barcode] = sold_map.get(barcode, 0) + qty

    # ================= EXPIRING =================
    expiring_products = get_expiring_products(products)

    # ================= PRODUCT REPORT =================
    products_report = []

    for p in products:
        barcode = str(p.get("barcode", "")).strip()

        cost = float(p.get("cost", 0))
        sell = float(p.get("sell", 0))
        stock = int(p.get("stock", 0))

        sold_qty = sold_map.get(barcode, 0)

        products_report.append({
            "name": p.get("name", ""),
            "barcode": barcode,
            "expire": p.get("expire_date", ""),
            "cost": cost,
            "sell": sell,
            "discount": p.get("discount", 0),
            "stock": stock,
            "sold_qty": sold_qty,
            "available_qty": stock,
            "profit": sell - cost
        })

    # ================= FAST / SLOW =================
    fast_selling, slow_selling = get_sales_analysis(sales)

    # ================= ORDERS =================
    orders = []

    if os.path.exists("orders.csv"):
        with open("orders.csv", newline="", encoding="utf-8") as f:
            orders = list(csv.DictReader(f))

    ordered_items = [
        o for o in orders
        if str(o.get("status", "")).strip().upper() == "ORDERED"
    ]

    # ================= RETURN (MUST BE LAST) =================
@app.route("/add_order", methods=["POST"])
def add_order():

    product = request.form.get("product")
    qty = request.form.get("qty")
    unit = request.form.get("unit")

    supplier = request.form.get("supplier")
    mobile = request.form.get("mobile")
    email = request.form.get("email")
    address = request.form.get("address")

    status = request.form.get("status")
    date = request.form.get("order_date")

    # CREATE FILE
    if not os.path.exists("orders.csv"):

        with open("orders.csv", "w", newline="", encoding="utf-8") as f:

            writer = csv.writer(f)

            writer.writerow([
                "order_code",
                "product",
                "qty",
                "unit",
                "supplier",
                "mobile",
                "email",
                "address",
                "status",
                "date"
            ])

    # COUNT ORDERS
    order_code = generate_order_code()
    # SAVE
    with open("orders.csv", "a", newline="", encoding="utf-8") as f:

        writer = csv.writer(f)

        writer.writerow([
            order_code,
            product,
            qty,
            unit,
            supplier,
            mobile,
            email,
            address,
            status.upper(),
            date
        ])

    return redirect("/order_management")
    
@app.route("/print_receipt/<int:bill_id>")
def print_receipt_route(bill_id):

    receipt_text = "MY SHOP\n"
    receipt_text += "-----------------\n"
    receipt_text += f"BILL: {bill_id}\n"

    print_receipt(receipt_text)

    return jsonify({"success": True})

@app.route("/check_refund/<bill_id>")
def check_refund(bill_id):

    # file not exist
    if not os.path.exists("refunds.json"):
        return jsonify({"refunded": False})

    # load refunds
    with open("refunds.json", "r") as f:
        refunds = json.load(f)

    # check bill
    for r in refunds:

        saved_bill = str(r.get("bill_id")).strip()
        current_bill = str(bill_id).strip()

        if saved_bill == current_bill:

            return jsonify({
                "refunded": True
            })

    return jsonify({
        "refunded": False
    })


@app.route("/logout")
def logout():

    username = session.get("username")
    role = session.get("role")

    if username:

        # mark user offline
        users = load_users()

        for u in users:
            if u["username"] == username:
                u["online"] = "0"

        save_users(users)

        # log logout
        log_login(username, role, "LOGOUT")

    session.clear()

    return redirect("/login")

@app.route("/login_logs")
def login_logs():

    logs = []

    with open("login_logs.csv", newline="", encoding="utf-8") as f:
        reader = csv.DictReader(f)

        logs = list(reader)

    print("LOGS FOUND:", logs)

    return render_template("login_logs.html", logs=logs)

# ---------------- REFUND REPORTS ----------------
@app.route("/refund_reports")
def refund_reports():

  
    if not has_permission("refunds"):
        return "Access Denied", 403

    filter_type = request.args.get("filter", "all")

    refunds = []

    if os.path.exists(REFUND_FILE):
        with open(REFUND_FILE, newline="", encoding="utf-8") as f:
            refunds = list(csv.DictReader(f))

    from datetime import datetime, date

    today = date.today()
    current_month = today.month
    current_year = today.year

    filtered = []
    total_amount = 0
    total_items = 0

    for r in refunds:

        try:
            r_date = datetime.strptime(r["date"], "%Y-%m-%d %H:%M:%S").date()
        except:
            continue

        include = False

        # TODAY
        if filter_type == "today":
            include = (r_date == today)

        # THIS MONTH
        elif filter_type == "month":
            include = (r_date.month == current_month and r_date.year == current_year)

        # THIS YEAR
        elif filter_type == "year":
            include = (r_date.year == current_year)

        # ALL
        else:
            include = True

        if include:

            try:
                items = ast.literal_eval(r.get("items", "[]"))
            except:
                items = []

            r["items_list"] = items

            total_amount += float(r.get("total", 0))

            for i in items:
                total_items += int(i.get("qty", 0))

            filtered.append(r)

    return render_template(
        "refund_reports.html",
        refunds=filtered,
        total_refund_amount=round(total_amount, 2),
        total_refund_items=total_items,
        filter_type=filter_type
    )
# ---------------- POS ----------------
@app.route("/pos")
def pos():

    if session.get("pos") != "yes" and session.get("role") != "admin":
        return "Access Denied", 403

    return render_template("pos.html")

# ---------------- PRODUCTS PAGE ----------------
@app.route("/products")
def products():


    products = load_products()

    today = datetime.today().date()

    for p in products:

        try:

            expire_date = datetime.strptime(
                p["expire_date"],
                "%Y-%m-%d"
            ).date()

            days_left = (expire_date - today).days

            p["days_left"] = days_left

            if days_left < 0:
                p["expire_status"] = "EXPIRED"

            elif days_left <= 5:
                p["expire_status"] = "EXPIRING"

            else:
                p["expire_status"] = "GOOD"

        except:

            p["days_left"] = ""
            p["expire_status"] = ""

    return render_template(
        "products.html",
        products=products
    )

# ---------------- ADD PRODUCT ----------------
@app.route("/add_product", methods=["POST"])
def add_product():

    barcode = request.form.get("barcode", "").strip()
    name = request.form.get("name", "").strip()

    cost = to_float(request.form.get("cost", 0))
    sell = to_float(request.form.get("sell", 0))
    discount = to_float(request.form.get("discount", 0))
    stock = to_int(request.form.get("stock", 0))
    unit = request.form.get("unit", "pcs")
    expire_date = request.form.get("expire_date", "")

    # ================= SUPPLIER DETAILS =================
    supplier_name = request.form.get("supplier_name", "")
    supplier_tel = request.form.get("supplier_tel", "")
    supplier_mobile = request.form.get("supplier_mobile", "")
    supplier_email = request.form.get("supplier_email", "")
    supplier_address = request.form.get("supplier_address", "")

    # ================= IMAGE =================
    image_file = request.files.get("image")
    image_name = ""

    if image_file and image_file.filename != "":
        image_name = str(int(time.time())) + "_" + image_file.filename
        image_file.save(os.path.join(UPLOAD_FOLDER, image_name))

    products = load_products()

    # ================= DUPLICATE CHECK =================
    for p in products:
        if p["barcode"] == barcode:
            return redirect("/products")

    # ================= SAVE PRODUCT =================
    products.append({
        "barcode": barcode,
        "name": name,
        "cost": cost,
        "sell": sell,
        "discount": discount,
        "stock": stock,
        "unit": unit,
        "image": image_name,
        "expire_date": expire_date,

        # 🏢 SUPPLIER DATA (FIXED)
        "supplier_name": supplier_name,
        "supplier_tel": supplier_tel,
        "supplier_mobile": supplier_mobile,
        "supplier_email": supplier_email,
        "supplier_address": supplier_address,

        "removed_qty": 0
    })

    save_products(products)

    return redirect("/products")

# ---------------- GET BILL ----------------
@app.route("/get_bill/<ref>")
def get_bill(ref):

    try:

        if not os.path.exists(SALES_FILE):

            return jsonify({
                "success": False,
                "error": "NO SALES FILE"
            }), 404

        with open(
            SALES_FILE,
            newline="",
            encoding="utf-8"
        ) as f:

            sales = list(csv.DictReader(f))

        for s in sales:

            bill_id = str(
                s.get("id", "")
            ).strip()

            if bill_id == str(ref).strip():

                # 🔥 BLOCK REFUNDED BILL
                refund_status = str(
                    s.get("refund_status", "")
                ).strip().upper()

                if refund_status == "REFUNDED":

                    return jsonify({
                        "success": False,
                        "error": "THIS BILL WAS ALREADY REFUNDED"
                    }), 400

                # LOAD ITEMS
                raw = s.get("items", "[]")

                try:

                    items = ast.literal_eval(raw)

                    if not isinstance(items, list):
                        items = []

                except:

                    items = []

                return jsonify({

                    "success": True,

                    "id": s.get("id"),

                    "items": items,

                    "total": s.get("total", 0),

                    "date": s.get("date", "")
                })

        return jsonify({
            "success": False,
            "error": "BILL NOT FOUND"
        }), 404

    except Exception as e:

        print("GET BILL ERROR:", e)

        return jsonify({
            "success": False,
            "error": str(e)
        }), 500

# ---------------- EDIT PRODUCT ----------------
@app.route("/edit_product/<barcode>", methods=["GET", "POST"])
def edit_product(barcode):

    products = load_products()

    product = None

    for p in products:
        if p["barcode"] == barcode:
            product = p
            break

    if not product:
        return "Product not found"

    if request.method == "POST":

        # PRODUCT DETAILS
        product["name"] = request.form.get("name", "")
        product["cost"] = to_float(request.form.get("cost", 0))
        product["sell"] = to_float(request.form.get("sell", 0))
        product["discount"] = to_float(request.form.get("discount", 0))
        product["stock"] = to_int(request.form.get("stock", 0))
        product["unit"] = request.form.get("unit", "pcs")
        product["expire_date"] = request.form.get("expire_date", "")

        # =========================
        # SUPPLIER DETAILS
        # =========================
        product["supplier_name"] = request.form.get(
            "supplier_name", ""
        )

        product["supplier_tel"] = request.form.get(
            "supplier_tel", ""
        )

        product["supplier_mobile"] = request.form.get(
            "supplier_mobile", ""
        )

        product["supplier_email"] = request.form.get(
            "supplier_email", ""
        )

        product["supplier_address"] = request.form.get(
            "supplier_address", ""
        )

        # =========================
        # IMAGE UPLOAD
        # =========================
        image_file = request.files.get("image")

        if image_file and image_file.filename != "":

            image_name = (
                str(int(time.time()))
                + "_"
                + image_file.filename
            )

            image_file.save(
                os.path.join(
                    UPLOAD_FOLDER,
                    image_name
                )
            )

            product["image"] = image_name

        save_products(products)

        return redirect("/products")

    return render_template(
        "edit_product.html",
        product=product
    )

# ---------------- DELETE PRODUCT ----------------
@app.route("/delete_product/<barcode>")
def delete_product(barcode):



    products = load_products()

    updated = []

    for p in products:

        if p["barcode"] != barcode:
            updated.append(p)

    save_products(updated)

    return redirect("/products")

# ---------------- SCAN ----------------
@app.route("/scan", methods=["POST"])
def scan():

    try:
        data = request.json
        code = str(data.get("barcode", "")).strip()

        if not code:
            return jsonify({"error": "Empty barcode"})

        products = load_products()

        for p in products:

            if str(p.get("barcode", "")).strip() == code:

                return jsonify({

                    "barcode": p.get("barcode", ""),
                    "name": p.get("name", ""),

                    "cost": to_float(p.get("cost", 0)),
                    "sell": to_float(p.get("sell", 0)),
                    "discount": to_float(p.get("discount", 0)),

                    # STOCK (KG / GRAM / ML / PCS)
                    "stock": to_float(p.get("stock", 0)),

                    # UNIT
                    "unit": p.get("unit", "EACH"),

                    "image": (
                        "/static/uploads/" + p.get("image", "")
                        if p.get("image", "")
                        else ""
                    )

                })

        return jsonify({"error": "Product not found"})

    except Exception as e:
        print("SCAN ERROR:", e)
        return jsonify({"error": str(e)})

# ================= SALES TRANSACTION DETAIL REPORT =================
@app.route("/sales_transaction_report")
def sales_transaction_report():

    sales = []

    # LOAD SALES CSV
    if os.path.exists(SALES_FILE):

        with open(SALES_FILE, newline="", encoding="utf-8") as f:

            sales = list(csv.DictReader(f))

    filter_type = request.args.get("filter", "daily")

    from_date = request.args.get("from_date", "")
    to_date = request.args.get("to_date", "")

    now = datetime.now()

    filtered_sales = []

    total_sales = 0
    total_profit = 0
    total_orders = 0
    total_qty = 0

    # ================= FILTER SALES =================

    for s in sales:

        try:
            sale_date = datetime.strptime(
                s["date"],
                "%Y-%m-%d %H:%M:%S"
            )

        except:
            continue

        include = False

        # DAILY
        if filter_type == "daily":

            if sale_date.date() == now.date():
                include = True

        # WEEKLY
        elif filter_type == "weekly":

            if sale_date.isocalendar()[1] == now.isocalendar()[1]:
                include = True

        # MONTHLY
        elif filter_type == "monthly":

            if (
                sale_date.month == now.month
                and
                sale_date.year == now.year
            ):
                include = True

        # YEARLY
        elif filter_type == "yearly":

            if sale_date.year == now.year:
                include = True

        # CUSTOM DATE
        if from_date and to_date:

            try:

                from_d = datetime.strptime(
                    from_date,
                    "%Y-%m-%d"
                )

                to_d = datetime.strptime(
                    to_date,
                    "%Y-%m-%d"
                )

                if from_d.date() <= sale_date.date() <= to_d.date():
                    include = True
                else:
                    include = False

            except:
                pass

        if include:

            # ================= ITEMS =================
            try:
                items_list = json.loads(s.get("items", "[]"))
            except:
                items_list = []

            s["items_list"] = items_list

            filtered_sales.append(s)

            total_sales += float(s.get("total", 0))
            total_profit += float(s.get("profit", 0))
            total_orders += 1

            for item in items_list:

                total_qty += int(item.get("qty", 0))

    # ================= SORT NEWEST FIRST =================
    filtered_sales = sorted(
        filtered_sales,
        key=lambda x: x["date"],
        reverse=True
    )

    # ================= RENDER =================
    return render_template(

        "sales_transaction_report.html",

        sales=filtered_sales,

        current_date=datetime.now().strftime(
            "%d/%m/%Y %H:%M:%S"
        ),

        total_sales=round(total_sales, 2),

        total_profit=round(total_profit, 2),

        total_orders=total_orders,

        total_qty=total_qty
    )

# ---------------- CHECKOUT (UPGRADED VERSION) ----------------
@app.route("/checkout", methods=["POST"])
def checkout():

    data = request.json
    cart = data.get("cart", [])

    gross = 0
    profit = 0
    item_discount = 0
    units = 0

    items = []

    products = load_products()
    product_map = {p["barcode"]: p for p in products}

    payment_method = data.get("payment_method", "CASH")
    bill_discount = to_float(data.get("discount", 0))

    cash = 0
    card_type = ""
    card_amount = 0

    bank_ref = ""

    mix_cash = 0
    mix_card = 0
    mix_type = ""

    # ---------------- PAYMENT ----------------
    if payment_method == "CASH":
        cash = to_float(data.get("cash", 0))

    elif payment_method == "CARD":
        card_type = data.get("card_type", "")
        card_amount = to_float(data.get("card_amount", 0))

    elif payment_method == "BANK":
        bank_ref = data.get("bank_ref", "")

    elif payment_method == "MIXED":
        mix_cash = to_float(data.get("mix_cash", 0))
        mix_card = to_float(data.get("mix_card", 0))
        mix_type = data.get("mix_type", "")

    # ---------------- CART PROCESS ----------------
    for i in cart:

        qty = to_int(i.get("qty", 1))
        barcode = i.get("barcode", "")

        sell = to_float(i.get("sell", 0))
        disc = to_float(i.get("discount", 0))

        product = product_map.get(barcode)

        if product:
            cost = to_float(product.get("cost", 0))
            image = product.get("image", "")
        else:
            cost = sell * 0.7
            image = ""

        final_price = sell - disc

        gross += sell * qty
        item_discount += disc * qty
        profit += (final_price - cost) * qty
        units += qty

        items.append({

    "barcode": barcode,

    "name": i.get("name", ""),

    "qty": qty,

    # SELL PRICE
    "price": round(sell, 2),

    # 🔥 COST PRICE
    "cost": round(cost, 2),

    "discount": round(disc, 2),

    "final": round(final_price, 2),

    "total": round(final_price * qty, 2),

    # 🔥 ITEM PROFIT
    "profit": round((final_price - cost) * qty, 2),

    "image": f"/static/uploads/{image}" if image else ""

})
        # ---------------- STOCK UPDATE ----------------
        if product:
            try:
                product["stock"] = max(0, int(product.get("stock", 0)) - qty)
            except:
                product["stock"] = 0

    save_products(products)

    # ---------------- TOTAL ----------------
    total = gross - item_discount - bill_discount
    if total < 0:
        total = 0

    # ---------------- BALANCE ----------------
    if payment_method == "CASH":
        balance = cash - total

    elif payment_method == "CARD":
        balance = card_amount - total

    elif payment_method == "MIXED":
        balance = (mix_cash + mix_card) - total

    else:
        balance = 0

    # ---------------- LOAD SALES (CSV SAFE) ----------------
    sales = []

    if os.path.exists(SALES_FILE):
        with open(SALES_FILE, newline="", encoding="utf-8") as f:
            sales = list(csv.DictReader(f))

    bill_id = len(sales) + 1

    # ---------------- FINAL SALE RECORD ----------------
    sale = {
        "id": bill_id,
        "date": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "payment_method": payment_method,

        "gross": round(gross, 2),
        "total": round(total, 2),
        "profit": round(profit, 2),

        "item_discount": round(item_discount, 2),
        "bill_discount": round(bill_discount, 2),

        "cash": round(cash, 2),
        "card_type": card_type,
        "card_amount": round(card_amount, 2),

        "bank_ref": bank_ref,

        "mix_cash": round(mix_cash, 2),
        "mix_card": round(mix_card, 2),
        "mix_type": mix_type,

        "balance": round(balance, 2),

        # 🔥 IMPORTANT FIX (JSON safe)
        "items": json.dumps(items),

        "units": units,

        "refund_status": "",
        "refund_reason": "",
        "refund_name": "",
        "refund_mobile": ""
    }

    sales.append(sale)

    # ---------------- SAVE CSV ----------------
    with open(SALES_FILE, "w", newline="", encoding="utf-8") as f:

        writer = csv.DictWriter(f, fieldnames=[
            "id","date","payment_method","gross","total","profit",
            "item_discount","bill_discount","cash",
            "card_type","card_amount","bank_ref",
            "mix_cash","mix_card","mix_type",
            "balance","items","units",
            "refund_status","refund_reason","refund_name","refund_mobile"
        ])

        writer.writeheader()
        writer.writerows(sales)

    # ---------------- RECEIPT ----------------
    try:
        receipt_text = "MY SHOP\n"
        receipt_text += "----------------------\n"
        receipt_text += f"BILL NO: {bill_id}\n"
        receipt_text += "----------------------\n"

        for item in items:
            receipt_text += f"{item['name']} x{item['qty']} = {item['total']}\n"

        receipt_text += "----------------------\n"
        receipt_text += f"TOTAL: {total}\n"

        print_receipt(receipt_text)

    except Exception as e:
        print("PRINT ERROR:", e)

    return jsonify({
        "success": True,
        "bill_id": bill_id,
        "total": total,
        "profit": profit
    })

@app.route("/load_compare_report")
def load_compare_report():

    file = request.args.get("file")

    path = os.path.join("reports", file)

    if not os.path.exists(path):
        return jsonify([])

    rows = []

    with open(path, encoding="utf-8") as f:
        reader = csv.DictReader(f)

        for row in reader:
            rows.append(row)

    return jsonify(rows)

# ---------------- REPORTS ----------------
@app.route("/reports")
def reports():

    filter_type = request.args.get("filter_type", "daily")
    from_date = request.args.get("from_date")
    to_date = request.args.get("to_date")

    sales = []

    if os.path.exists(SALES_FILE):
        with open(SALES_FILE, newline="", encoding="utf-8") as f:
            sales = list(csv.DictReader(f))

    today = datetime.now().date()

    filtered = []

    for s in sales:

        try:
            s_date = datetime.strptime(
                s["date"],
                "%Y-%m-%d %H:%M:%S"
            ).date()

        except:
            continue

        include = False

        # DAILY
        if filter_type == "daily":
            include = (s_date == today)

        # WEEKLY
        elif filter_type == "weekly":
            include = (
                today - timedelta(days=7)
                <= s_date <= today
            )

        # MONTHLY
        elif filter_type == "monthly":
            include = (
                s_date.month == today.month
                and
                s_date.year == today.year
            )

        # YEARLY
        elif filter_type == "yearly":
            include = (s_date.year == today.year)

        # RANGE
        elif (
            filter_type == "range"
            and from_date
            and to_date
        ):

            f = datetime.strptime(
                from_date,
                "%Y-%m-%d"
            ).date()

            t = datetime.strptime(
                to_date,
                "%Y-%m-%d"
            ).date()

            include = (f <= s_date <= t)

        if include:

            gross = float(s.get("gross", 0))
            total = float(s.get("total", 0))
            profit = float(s.get("profit", 0))

            # REFUND VALUES NEGATIVE
            if s.get("refund_status") == "REFUNDED":

                gross = -abs(gross)
                total = -abs(total)
                profit = -abs(profit)

            s["gross"] = round(gross, 2)
            s["total"] = round(total, 2)
            s["profit"] = round(profit, 2)

            s["item_discount"] = float(
                s.get("item_discount", 0)
            )

            s["bill_discount"] = float(
                s.get("bill_discount", 0)
            )

            try:
                s["items_list"] = ast.literal_eval(
                    s["items"]
                )
            except:
                s["items_list"] = []

            filtered.append(s)

    # TOTALS
    total_sales = sum(
        float(s["total"])
        for s in filtered
    )

    total_profit = sum(
        float(s["profit"])
        for s in filtered
    )

    total_item_discount = sum(
        float(s["item_discount"])
        for s in filtered
    )

    total_bill_discount = sum(
        float(s["bill_discount"])
        for s in filtered
    )

    return render_template(
        "sales_report.html",
        sales=filtered,
        total_sales=round(total_sales, 2),
        total_profit=round(total_profit, 2),
        total_item_discount=round(total_item_discount, 2),
        total_bill_discount=round(total_bill_discount, 2)
    )

# ---------------- CHECK REFUND STATUS ----------------
def is_refunded(bill_id):

    if not os.path.exists(SALES_FILE):
        return False

    with open(SALES_FILE, newline="", encoding="utf-8") as f:
        sales = list(csv.DictReader(f))

    for s in sales:

        saved_id = str(s.get("id", "")).strip()

        if saved_id == str(bill_id).strip():

            refund_status = str(
                s.get("refund_status", "")
            ).strip().upper()

            if refund_status == "REFUNDED":
                return True

    return False

# ---------------- REFUND ----------------
@app.route("/refund/<int:bill_id>", methods=["POST"])
def refund(bill_id):

    try:

        if not auth():
            return jsonify({
                "success": False,
                "error": "UNAUTHORIZED"
            })

        if not os.path.exists(SALES_FILE):
            return jsonify({
                "success": False,
                "error": "SALES FILE NOT FOUND"
            })

        with open(SALES_FILE, newline="", encoding="utf-8") as f:
            sales = list(csv.DictReader(f))

        target = None

        for s in sales:

            if str(s.get("id")) == str(bill_id):

                target = s
                break

        if not target:
            return jsonify({
                "success": False,
                "error": "BILL NOT FOUND"
            })

        # BLOCK DOUBLE REFUND
        if str(target.get("refund_status", "")).upper() == "REFUNDED":

            return jsonify({
                "success": False,
                "error": "ALREADY REFUNDED"
            })

        # LOAD ITEMS
        try:
            items = ast.literal_eval(
                target.get("items", "[]")
            )
        except:
            items = []

        # RESTORE STOCK
        products = load_products()

        for item in items:

            for p in products:

                if p["barcode"] == item.get("barcode"):

                    p["stock"] += int(
                        item.get("qty", 0)
                    )

        save_products(products)


        # ---------------- SAVE REFUND REPORT ----------------
        refunds = []

        if os.path.exists(REFUND_FILE):

            with open(
                REFUND_FILE,
                newline="",
                encoding="utf-8"
            ) as f:

                refunds = list(csv.DictReader(f))

        refund_data = {

            "id": len(refunds) + 1,

            "bill_id": bill_id,

            "date": datetime.now().strftime(
                "%Y-%m-%d %H:%M:%S"
            ),

            "name": request.json.get(
                "name",
                ""
            ),

            "mobile": request.json.get(
                "mobile",
                ""
            ),

            "reason": request.json.get(
                "reason",
                ""
            ),

            "items": str(items),

            "total": target.get("total", 0)
        }

        refunds.append(refund_data)

        with open(
            REFUND_FILE,
            "w",
            newline="",
            encoding="utf-8"
        ) as f:

            writer = csv.DictWriter(
                f,
                fieldnames=[
                    "id",
                    "bill_id",
                    "date",
                    "name",
                    "mobile",
                    "reason",
                    "items",
                    "total"
                ]
            )

            writer.writeheader()
            writer.writerows(refunds)
        # SAVE REFUND STATUS
        target["refund_status"] = "REFUNDED"

        target["refund_reason"] = request.json.get(
            "reason",
            ""
        )

        target["refund_name"] = request.json.get(
            "name",
            ""
        )

        target["refund_mobile"] = request.json.get(
            "mobile",
            ""
        )

        # SAVE SALES FILE
        with open(SALES_FILE, "w", newline="", encoding="utf-8") as f:

            writer = csv.DictWriter(
                f,
                fieldnames=[
                    "id","date","payment_method",
                    "gross","total","profit",
                    "item_discount","bill_discount",
                    "cash",
                    "card_type","card_amount",
                    "bank_ref",
                    "mix_cash","mix_card","mix_type",
                    "balance",
                    "items","units",
                    "refund_status",
                    "refund_reason",
                    "refund_name",
                    "refund_mobile"
                ]
            )

            writer.writeheader()
            writer.writerows(sales)

        # PRINT REFUND RECEIPT
        receipt_text = ""
        receipt_text += "Lakbima Traders\n"
        receipt_text += "Hemathagama Road Mawanella\n"
        receipt_text += "Tel: +9466057889\n"
        receipt_text += f"{target.get('date','')}\n"
        receipt_text += "Cashier: admin\n"
        receipt_text += "***** REFUND RECEIPT *****\n"
        receipt_text += "--------------------------------\n"

        for item in items:

            receipt_text += (
                f"{item.get('name')} "
                f"x{item.get('qty')} "
                f"= {item.get('total')}\n"
            )

        receipt_text += "--------------------------------\n"
        receipt_text += (
            f"TOTAL: LKR "
            f"{target.get('total',0)}\n"
        )

        receipt_text += "*** REFUNDED ***\n"
        receipt_text += f"Ref: {bill_id}\n"

        print_receipt(receipt_text)

        return jsonify({
            "success": True
        })

    except Exception as e:

        print("REFUND ERROR:", e)

        return jsonify({
            "success": False,
            "error": str(e)
        })

@app.route("/refund_receipt/<int:bill_id>")
def refund_receipt(bill_id):

    if not os.path.exists(SALES_FILE):
        return "Sales file missing"

    with open(SALES_FILE, newline="", encoding="utf-8") as f:
        sales = list(csv.DictReader(f))

    for s in sales:

        if str(s.get("id")) == str(bill_id):

            try:
                items = ast.literal_eval(
                    s.get("items", "[]")
                )

            except:
                items = []

            refunded = (
                str(
                    s.get("refund_status", "")
                ).upper() == "REFUNDED"
            )

            return render_template(

                "refund_receipt.html",

                bill_id=int(s["id"]),
                date=s.get("date", ""),

                items=items,

                gross=float(s.get("gross", 0)),
                total=float(s.get("total", 0)),
                cash=float(s.get("cash", 0)),
                balance=float(s.get("balance", 0)),

                item_discount=float(
                    s.get("item_discount", 0)
                ),

                bill_discount=float(
                    s.get("bill_discount", 0)
                ),

                units=int(
                    s.get("units", 0)
                ),

                payment_method=s.get(
                    "payment_method",
                    "REFUND"
                ),

                refund_status=s.get(
                    "refund_status",
                    ""
                ),

                refund_reason=s.get(
                    "refund_reason",
                    ""
                ),

                refund_name=s.get(
                    "refund_name",
                    ""
                ),

                refund_mobile=s.get(
                    "refund_mobile",
                    ""
                ),

                is_refunded=refunded
            )

    return "Refund receipt not found"

@app.route("/compare_reports")
def compare_reports():

    if not os.path.exists(REPORT_INDEX_FILE):
        return render_template("compare_reports.html", reports=[])

    with open(REPORT_INDEX_FILE, "r") as f:
        reports = json.load(f)

    return render_template("compare_reports.html", reports=reports)

@app.route("/open_report/<filename>")
def open_report(filename):

    path = os.path.join("reports", filename)

    if not os.path.exists(path):
        return "Report not found"

    with open(path, "r", encoding="utf-8") as f:
        content = f.read()

    return render_template("view_report.html", content=content)


# ---------------- INVENTORY ----------------
@app.route("/inventory")
def inventory():

    # PERMISSION CHECK
    if not has_permission("inventory"):
        return "Access Denied", 403

    products = load_products()

    total_products = len(products)

    total_stock = 0
    stock_value = 0
    low_stock = []

    for p in products:

        qty = to_int(p.get("stock", 0))

        total_stock += qty
        stock_value += to_float(p.get("cost", 0)) * qty

        if qty <= 5:
            low_stock.append(p)

    expired_products = get_expired_products(products)
    expiring_products = get_expiring_products(products)

    sold_map = get_sold_map()

    return render_template(
        "inventory.html",
        products=products,
        total_products=total_products,
        total_stock=total_stock,
        stock_value=round(stock_value, 2),
        low_stock=low_stock,
        expired_products=expired_products,
        expiring_products=expiring_products,
        sold_map=sold_map
    )
@app.route("/receive_order/<order_code>", methods=["POST"])
def receive_order(order_code):
    orders = []

    with open("orders.csv", newline="", encoding="utf-8") as f:
        orders = list(csv.DictReader(f))

    target = None
    remaining = []

    for o in orders:

        if o["order_code"] == order_code:
            target = o
        else:
            remaining.append(o)

    if not target:
        return "ORDER NOT FOUND"

    invoice_no = request.form.get("invoice_no")

    delivered_by = request.form.get("delivered_by")

    received_qty = int(
        request.form.get("received_qty", 0)
    )

    cost = float(
        request.form.get("cost", 0)
    )

    invoice_amount = float(
        request.form.get("invoice_amount", 0)
    )

    paid_amount = float(
        request.form.get("paid_amount", 0)
    )

    payment_done_by = request.form.get(
        "payment_done_by"
    )

    balance = invoice_amount - paid_amount

    received_data = {

        "order_code": target["order_code"],

        "product": target["product"],

        "qty": target["qty"],
     

        "unit": target["unit"],

        "supplier": target["supplier"],

        "mobile": target["mobile"],

        "email": target["email"],

        "address": target["address"],

        "received_date": datetime.now().strftime(
            "%Y-%m-%d %H:%M:%S"
        ),

        "invoice_no": invoice_no,

        "delivered_by": delivered_by,

        "received_qty": str(received_qty),

        "cost": cost,

        "invoice_amount": invoice_amount,

        "paid_amount": paid_amount,

        "balance": balance,

        "payment_done_by": payment_done_by
    }

    with open(
        RECEIVED_FILE,
        "a",
        newline="",
        encoding="utf-8"
    ) as f:

        writer = csv.DictWriter(
            f,
            fieldnames=[
                "order_code",
                "product",
                "qty",
                "unit",
                "supplier",
                "mobile",
                "email",
                "address",
                "received_date",
                "invoice_no",
                "delivered_by",
                "received_qty",
                "cost",
                "invoice_amount",
                "paid_amount",
                "balance",
                "payment_done_by"
            ]
        )

        if f.tell() == 0:
            writer.writeheader()

        writer.writerow(received_data)

    with open(
        "orders.csv",
        "w",
        newline="",
        encoding="utf-8"
    ) as f:

        writer = csv.DictWriter(
            f,
            fieldnames=[
                "order_code",
                "product",
                "qty",
                "unit",
                "supplier",
                "mobile",
                "email",
                "address",
                "status",
                "date"
            ]
        )

        writer.writeheader()
        writer.writerows(remaining)

    return redirect("/received_orders")
 
@app.route("/received_orders")
def received_orders():

    data = []

    if os.path.exists(RECEIVED_FILE):

        with open(RECEIVED_FILE, newline="", encoding="utf-8") as f:
            data = list(csv.DictReader(f))

    return render_template(
        "received_orders.html",
        data=data
    )

@app.route("/print_received/<order_code>")
def print_received(order_code):

    if not os.path.exists(RECEIVED_FILE):
        return "RECEIVED FILE NOT FOUND"

    with open(RECEIVED_FILE, newline="", encoding="utf-8") as f:
        rows = list(csv.DictReader(f))

    for r in rows:

        if str(r.get("order_code")) == str(order_code):

            return render_template(
                "received_print.html",
                r=r
            )

    return "ORDER NOT FOUND"

@app.route("/save_compare_report", methods=["POST"])
def save_compare_report():

    data = request.get_json()

    csv_data = data.get("csv")

    now = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")

    filename = f"compare_report_{now}.csv"

    path = os.path.join(REPORT_FOLDER, filename)

    with open(path, "w", encoding="utf-8") as f:
        f.write(csv_data)

    return jsonify({
        "message": f"✅ REPORT SAVED SUCCESSFULLY\n{filename}"
    })

@app.route("/get_compare_reports")
def get_compare_reports():

    folder = "reports"   # <-- USE ONE FOLDER ONLY

    if not os.path.exists(folder):
        return jsonify([])

    files = [
        f for f in os.listdir(folder)
        if f.endswith(".csv")
    ]

    files.sort(reverse=True)

    print("REPORT FILES:", files)

    return jsonify(files)

@app.route("/order_management")
def order_management():


    products = load_products()
    sales = load_sales()

    # ================= SOLD MAP =================
    sold_map = {}

    for s in sales:

        try:
            items = ast.literal_eval(s.get("items", "[]"))

            if not isinstance(items, list):
                items = []

        except:
            items = []

        for item in items:

            barcode = str(item.get("barcode", "")).strip()

            try:
                qty = int(item.get("qty", 0))
            except:
                qty = 0

            if barcode:
                sold_map[barcode] = sold_map.get(barcode, 0) + qty

    # ================= PRODUCTS REPORT =================
    products_report = []

    for p in products:

        barcode = str(p.get("barcode", "")).strip()

        try:
            cost = float(p.get("cost", 0))
        except:
            cost = 0

        try:
            sell = float(p.get("sell", 0))
        except:
            sell = 0

        try:
            stock = int(p.get("stock", 0))
        except:
            stock = 0

        sold_qty = sold_map.get(barcode, 0)

        available_qty = stock

        products_report.append({

            "name": p.get("name", ""),
            "barcode": barcode,

            "expire": p.get("expire_date", ""),

            "cost": cost,
            "sell": sell,

            "discount": p.get("discount", 0),

            "sold_qty": sold_qty,
            "available_qty": available_qty,

            "profit": sell - cost,

            "image": (
                "/static/uploads/" + p.get("image", "")
                if p.get("image", "")
                else ""
            )

        })

    # ================= LOW STOCK =================
    low_stock = [
        p for p in products
        if int(p.get("stock", 0)) < 5
    ]

    # ================= ORDERS =================
    ordered_items = []
    orders = []

    if os.path.exists("orders.csv"):

        with open(
            "orders.csv",
            newline="",
            encoding="utf-8"
        ) as f:

            orders = list(csv.DictReader(f))

    for o in orders:

        status = str(
            o.get("status", "")
        ).strip().upper()

        if status == "ORDERED":
            ordered_items.append(o)

    # ================= RETURN =================
    return render_template(

        "order_management.html",

        products=products,

        products_report=products_report,

        low_stock=low_stock,

        ordered_items=ordered_items,

        today=datetime.now().strftime("%Y-%m-%d")

    )

# =========================
# DELETED ORDERS PAGE
# =========================
@app.route("/deleted_orders")
def deleted_orders():

    deleted_data = load_csv(DELETED_ORDERS_FILE)

    return render_template(
        "deleted_orders.html",
        deleted_data=deleted_data
    )

# =========================
# DELETE SELECTED RECEIVED ORDERS
# MOVE TO DELETED CSV
# =========================
@app.route("/delete_selected_received_orders", methods=["POST"])
def delete_selected_received_orders():

    selected_orders = request.form.getlist("selected_orders")

    received_data = load_csv(RECEIVED_ORDERS_FILE)
    deleted_data = load_csv(DELETED_ORDERS_FILE)

    remaining_received = []

    for row in received_data:

        if row["order_code"] in selected_orders:

            # MOVE TO DELETED
            deleted_data.append(row)

        else:
            remaining_received.append(row)

    # SAVE RECEIVED
    if remaining_received:
        save_csv(RECEIVED_ORDERS_FILE, remaining_received)

    else:
        open(RECEIVED_ORDERS_FILE, "w").close()

    # SAVE DELETED
    if deleted_data:
        save_csv(DELETED_ORDERS_FILE, deleted_data)

    return redirect("/received_orders")


# =========================
# RESTORE DELETED ORDER
# =========================
@app.route("/restore_deleted_order/<order_code>")
def restore_deleted_order(order_code):

    deleted_data = load_csv(DELETED_ORDERS_FILE)
    received_data = load_csv(RECEIVED_ORDERS_FILE)

    remaining_deleted = []

    for row in deleted_data:

        if row["order_code"] == order_code:

            # RESTORE BACK
            received_data.append(row)

        else:
            remaining_deleted.append(row)

    # SAVE RECEIVED
    if received_data:
        save_csv(RECEIVED_ORDERS_FILE, received_data)

    # SAVE DELETED
    if remaining_deleted:
        save_csv(DELETED_ORDERS_FILE, remaining_deleted)

    else:
        open(DELETED_ORDERS_FILE, "w").close()

    return redirect("/deleted_orders")

@app.route("/delete_received_order/<order_code>")
def delete_received_order(order_code):

    received_data = load_csv(RECEIVED_ORDERS_FILE)
    deleted_data = load_csv(DELETED_ORDERS_FILE)

    new_received = []

    for row in received_data:

        if row["order_code"] == order_code:

            # MOVE TO DELETED
            deleted_data.append(row)

        else:
            new_received.append(row)

    # SAVE RECEIVED ORDERS
    if new_received:
        save_csv(RECEIVED_ORDERS_FILE, new_received)
    else:
        open(RECEIVED_ORDERS_FILE, "w").close()

    # SAVE DELETED ORDERS
    if deleted_data:
        save_csv(DELETED_ORDERS_FILE, deleted_data)

    return redirect("/received_orders")
    
# =========================
# DELETE FOREVER
# =========================
@app.route("/delete_forever/<order_code>")
def delete_forever(order_code):

    deleted_data = load_csv(DELETED_ORDERS_FILE)

    new_deleted = []

    for row in deleted_data:

        if row["order_code"] != order_code:
            new_deleted.append(row)

    if new_deleted:
        save_csv(DELETED_ORDERS_FILE, new_deleted)

    else:
        open(DELETED_ORDERS_FILE, "w").close()

    return redirect("/deleted_orders")

@app.route("/open_compare_report/<filename>")
def open_compare_report(filename):

    return send_from_directory(
        REPORT_FOLDER,
        filename
    )

# ==============================
# ADMIN PASSWORD CHECK PAGE
# ==============================

@app.route("/admin_delete_check/<order_code>", methods=["GET", "POST"])
def admin_delete_check(order_code):

  

    if request.method == "POST":

        entered_password = request.form.get("password")

        if entered_password == ADMIN_PASSWORD:

            deleted_orders = load_deleted_orders()

            updated_orders = []

            for row in deleted_orders:

                if row["order_code"] != order_code:
                    updated_orders.append(row)

            save_deleted_orders(updated_orders)

            flash("ORDER DELETED PERMANENTLY")

            return redirect("/deleted_orders")

        else:
            flash("WRONG ADMIN PASSWORD")
            return redirect(f"/admin_delete_check/{order_code}")

    return render_template(
        "admin_delete_check.html",
        order_code=order_code
    )

# ABOUT PAGE
@app.route("/login", methods=["GET", "POST"])
def login():

    if request.method == "POST":

        username = request.form["username"]
        password = request.form["password"]

        users = load_users()

        matched_user = None

        for user in users:
            if user["username"] == username and user["password"] == password:
                matched_user = user
                break

        if matched_user:

            # ---------------- SESSION ----------------
            session["username"] = matched_user["username"]
            session["role"] = matched_user["role"]

            # ---------------- ONLINE STATUS ----------------
            for u in users:
                if "online" not in u:
                    u["online"] = "0"

                if u["username"] == username:
                    u["online"] = "1"

            save_users(users)

            # ---------------- LOGIN LOG ----------------
            log_login(
                username,
                matched_user["role"],
                "LOGIN"
            )

            # ---------------- PERMISSIONS ----------------
            if matched_user["role"] == "admin":

                session["view_reports"] = "yes"
                session["refunds"] = "yes"
                session["inventory"] = "yes"
                session["dashboard"] = "yes"
                session["pos"] = "yes"

            else:

                session["view_reports"] = matched_user.get("view_reports", "no")
                session["refunds"] = matched_user.get("refunds", "no")
                session["inventory"] = matched_user.get("inventory", "no")
                session["dashboard"] = matched_user.get("dashboard", "no")
                session["pos"] = matched_user.get("pos", "no")

            # ---------------- REDIRECT ----------------
            if matched_user["role"] == "cashier":
                return redirect("/pos")

            return redirect("/dashboard")

        return render_template(
            "login.html",
            error="Invalid Username or Password"
        )

    return render_template("login.html")

@app.route("/")
def home():
    return redirect("/dashboard")

# ---------------- DASHBOARD ----------------
@app.route("/dashboard")
def dashboard():

    # SECURITY
    if (
        session.get("dashboard") != "yes"
        and session.get("role") != "admin"
    ):
        return "Access Denied", 403

    # USERS
    users = load_users()
    total_users = len(users)

    online_users = sum(1 for u in users if u.get("online", "0") == "1")
    offline_users = total_users - online_users

    # PRODUCTS
    products = load_products()

    # SALES
    sales = []
    if os.path.exists(SALES_FILE):
        with open(SALES_FILE, newline="", encoding="utf-8") as f:
            sales = list(csv.DictReader(f))

    total_sales = sum(float(s.get("total", 0) or 0) for s in sales)
    total_profit = sum(float(s.get("profit", 0) or 0) for s in sales)

    product_names = [p.get("name", "") for p in products if p.get("name")]

    sales_items = []
    for s in sales:
        try:
            items = ast.literal_eval(s.get("items", "[]"))
            for i in items:
                name = i.get("name")
                qty = i.get("qty", 1)
                if name:
                    sales_items.append(f"{name} x{qty}")
        except:
            pass

    low_stock = [p for p in products if int(p.get("stock", 0) or 0) <= 5]

    recent_sales = list(reversed(sales))[:5]

    # EXPIRY SYSTEM
    today = datetime.now().date()
    soon_limit = today + timedelta(days=7)

    expired_products = []
    expiring_products = []

    for p in products:

        exp = p.get("expire_date", "")
        if not exp:
            continue

        try:
            exp_date = datetime.strptime(exp, "%Y-%m-%d").date()
        except:
            continue

        qty = int(p.get("stock", 0) or 0)
        unit = p.get("unit", "N/A")

        cost = float(p.get("cost", 0) or 0)
        total_cost = qty * cost

        item = {
            "name": p.get("name", "N/A"),
            "expire_date": exp,
            "qty": qty,
            "unit": unit,
            "cost": cost,
            "total_cost": total_cost,
            "supplier_name": p.get("supplier_name", "N/A"),
            "supplier_mobile": p.get("supplier_mobile") or p.get("supplier_tel", "N/A"),
            "supplier_tel": p.get("supplier_tel", "N/A"),
        }

        if exp_date < today:
            expired_products.append(item)
        elif today <= exp_date <= soon_limit:
            expiring_products.append(item)

    return render_template(
        "dashboard.html",
        products=len(products),
        sales=len(sales),
        total_sales=total_sales,
        total_profit=total_profit,
        product_names=product_names,
        sales_items=sales_items,
        low_stock=low_stock,
        recent_sales=recent_sales,
        expired_products=expired_products,
        expiring_products=expiring_products,
        today=datetime.now().strftime("%d-%m-%Y %I:%M:%S %p"),
        total_users=total_users,
        online_users=online_users,
        offline_users=offline_users
    )
@app.route("/admin_delete_verify/<barcode>", methods=["GET", "POST"])
def admin_delete_verify(barcode):



    if request.method == "POST":

        password = request.form.get("password")

        if password == ADMIN_PASSWORD:

            products = load_products()

            products = [
                p for p in products
                if p.get("barcode") != barcode
            ]

            save_products(products)

            return redirect("/products")

        else:

            return render_template(
                "admin_delete_verify.html",
                error=True
            )

    return render_template(
        "admin_delete_verify.html"
    )
    
@app.route("/verify_admin_password", methods=["POST"])
def verify_admin_password():

    data = request.get_json()

    password = data.get("password")


    if password == ADMIN_PASSWORD:

        return jsonify({
            "success": True
        })

    return jsonify({
        "success": False
    })

@app.route("/save_user", methods=["POST"])
def save_user():


    if not is_admin():
        return "ADMIN ONLY"

    username = request.form.get("username").strip()

    password = request.form.get("password").strip()

    role = request.form.get("role").strip()

    users = load_users()

    for u in users:

        if u["username"] == username:

            flash("USERNAME ALREADY EXISTS")

            return redirect("/create_user")

    users.append({

        "username": username,
        "password": password,
        "role": role

    })

    save_users(users)

    flash("USER CREATED")

    return redirect("/create_user")


@app.route("/edit_user/<username>", methods=["GET", "POST"])
def edit_user(username):

    if session.get("role") != "admin":
        return "Access Denied", 403

    fieldnames = [
        "username",
        "password",
        "role",
        "view_reports",
        "refunds",
        "inventory",
        "dashboard",
        "pos",
        "online"
    ]

    if request.method == "POST":

        rows = []

        with open("users.csv", newline="", encoding="utf-8") as f:
            reader = csv.DictReader(f)

            for row in reader:

                # ensure field exists (prevents crash)
                if "online" not in row:
                    row["online"] = "0"

                if row["username"] == username:

                    row["view_reports"] = "yes" if "view_reports" in request.form else "no"
                    row["refunds"] = "yes" if "refunds" in request.form else "no"
                    row["inventory"] = "yes" if "inventory" in request.form else "no"
                    row["dashboard"] = "yes" if "dashboard" in request.form else "no"
                    row["pos"] = "yes" if "pos" in request.form else "no"

                rows.append(row)

        with open("users.csv", "w", newline="", encoding="utf-8") as f:

            writer = csv.DictWriter(
                f,
                fieldnames=fieldnames,
                extrasaction="ignore"
            )

            writer.writeheader()
            writer.writerows(rows)

        return redirect("/create_user")

    # GET REQUEST
    user = None

    with open("users.csv", newline="", encoding="utf-8") as f:
        reader = csv.DictReader(f)

        for row in reader:
            if row["username"] == username:
                user = row
                break

    return render_template("edit_user.html", user=user)
@app.route("/create_user")
def create_user():

    users = []

    with open("users.csv", "r", newline="") as f:
        reader = csv.DictReader(f)

        for i, row in enumerate(reader, start=1):

            users.append({
                "id": i,
                "username": row["username"],
                "role": row.get("role", "cashier")
            })

    return render_template(
        "create_user.html",
        users=users
    )

@app.route("/admin/control")
def admin_control():

    if "username" not in session:
        return redirect("/login")

    if session.get("role") != "admin":
        return "Access Denied", 403

    return render_template("admin_control_panel.html")



@app.route("/edit_permissions/<username>")
def edit_permissions(username):
    return render_template("edit_permissions.html")


users = [
    {
        "id": 1,
        "name": "Cashier A",
        "permissions": ["create_sale"]
    },
    {
        "id": 2,
        "name": "Cashier B",
        "permissions": ["create_sale", "view_sales"]
    }
]


@app.route("/add_user", methods=["GET", "POST"])
def add_user():

    if request.method == "POST":

        username = request.form.get("username")
        password = request.form.get("password")

        with open("users.csv", "a", newline="") as f:
            f.write(f"{username},{password},cashier\n")

        return redirect("/create_user")

    return render_template("add_user.html")

@app.route("/online_users")
def online_users():

    if session.get("role") != "admin":
        return "Access Denied", 403

    users = load_users()

    online = [u for u in users if u.get("online") == "1"]

    return render_template("online_users.html", users=online)

@app.route("/delete_user/<username>")
def delete_user(username):
    users = load_users()
    users = [u for u in users if u.get("username") != username]
    save_users(users)
    return redirect("/create_user")



# ================= POS GUIDE =================

@app.route("/about")
def about():

    if "username" not in session:
        return redirect("/")

    return render_template("about.html")

# ---------------- RECEIPT ----------------
@app.route("/receipt/<int:bill_id>")
def receipt(bill_id):

    copy = request.args.get("copy", "0")

    if not os.path.exists(SALES_FILE):
        return "Sales file missing"

    with open(SALES_FILE, newline="", encoding="utf-8") as f:
        sales = list(csv.DictReader(f))

    for s in sales:

        if int(s["id"]) == bill_id:

            try:
                items = ast.literal_eval(s["items"])
            except:
                items = []

            return render_template(

                "receipt.html",

                bill_id=int(s["id"]),
                date=s["date"],

                refund_status=s.get("refund_status", ""),
                refund_reason=s.get("refund_reason", ""),


                gross=float(s.get("gross", 0)),
                total=float(s.get("total", 0)),
                cash=float(s.get("cash", 0)),
                balance=float(s.get("balance", 0)),

                item_discount=float(
                    s.get("item_discount", 0)
                ),

                bill_discount=float(
                    s.get("bill_discount", 0)
                ),

                units=int(s.get("units", 0)),

                items=items,

                payment_method=s.get(
                    "payment_method",
                    "CASH"
                ),

                card_type=s.get(
                    "card_type",
                    ""
                ),

                card_amount=float(
                    s.get("card_amount", 0)
                ),

                mix_cash=float(
                    s.get("mix_cash", 0)
                ),

                mix_card=float(
                    s.get("mix_card", 0)
                ),

                is_copy=(copy == "1")
            )

    


if __name__ == "__main__":
    app.run()