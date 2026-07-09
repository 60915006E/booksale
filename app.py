"""
PurchaseSystem v5 - Main Flask application.
Enforces sequential ID formats, step-by-step ceiling rounding,
FIFO group boundary splits, and multi-tab Excel writer format.
No emojis.
"""

ENABLE_OUTLOOK_QUERY = False
SHARED_MAILBOX = "your_shared_email@company.com"

import io
import math
import os
import sqlite3
import threading
from datetime import datetime

import pandas as pd
from flask import Flask, jsonify, render_template, request, session, redirect, url_for, send_file

app = Flask(
    __name__,
    template_folder="app/templates",
    static_folder="app/static",
)
app.secret_key = "very-secret-key-for-local-offline-use"

DATABASE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "database", "purchase.db")


# ----------------------------------------------------------------
# Database helper
# ----------------------------------------------------------------
def get_db():
    conn = sqlite3.connect(DATABASE)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


# ----------------------------------------------------------------
# Settings helper
# ----------------------------------------------------------------
def get_setting(key, default="0"):
    db = get_db()
    cur = db.cursor()
    cur.execute("SELECT value FROM settings WHERE key = ?", (key,))
    row = cur.fetchone()
    db.close()
    return row[0] if row else default


# ----------------------------------------------------------------
# Email background delivery
# ----------------------------------------------------------------
def send_checkout_email(tx_id, reader_name, department, extension_phone,
                       mobile_phone, items, total_collected, backup_strategy,
                       paid, change, operator_name):
    """Send email in background thread via Outlook COM after successful commit.
    Uses SHARED_MAILBOX as SentOnBehalfOfName. No emojis."""
    try:
        import pythoncom
        pythoncom.CoInitialize()
        import win32com.client

        outlook = win32com.client.Dispatch("Outlook.Application")
        mail = outlook.CreateItem(0)
        mail.SentOnBehalfOfName = SHARED_MAILBOX

        strategy_label = {
            "Strategy_1": "全額退費",
            "Strategy_2": "若未成團，則改由7折方案購買",
        }.get(backup_strategy, "無")

        rows_html = ""
        for it in items:
            rows_html += (
                "<tr>"
                "<td>{book_id}</td>"
                "<td>{title}</td>"
                "<td>{list_price}</td>"
                "<td>{scheme}</td>"
                "<td>{unit_price}</td>"
                "<td>{qty}</td>"
                "<td>{subtotal}</td>"
                "</tr>"
            ).format(
                book_id=it["book_id"], title=it["title"],
                list_price=it["list_price"], scheme=it["scheme_used"],
                unit_price=it["final_unit_price"], qty=it["quantity"],
                subtotal=it["subtotal"]
            )

        body = (
            "<html><body>"
            "<h3>書展購書結帳明細</h3>"
            "<table border='0' cellpadding='4' style='border-collapse:collapse;'>"
            "<tr><td><b>訂單編號</b></td><td>{tx_id}</td></tr>"
            "<tr><td><b>讀者姓名</b></td><td>{reader_name}</td></tr>"
            "<tr><td><b>單位</b></td><td>{department}</td></tr>"
            "<tr><td><b>分機</b></td><td>{ext}</td></tr>"
            "<tr><td><b>手機</b></td><td>{mobile}</td></tr>"
            "<tr><td><b>若未成團應對方式</b></td><td>{strategy}</td></tr>"
            "<tr><td><b>應收金額</b></td><td>{total}</td></tr>"
            "<tr><td><b>實收金額</b></td><td>{paid}</td></tr>"
            "<tr><td><b>找零</b></td><td>{change}</td></tr>"
            "<tr><td><b>操作人員</b></td><td>{operator}</td></tr>"
            "</table>"
            "<br>"
            "<table border='1' cellpadding='4' style='border-collapse:collapse;'>"
            "<tr style='background:#f0f0f0;'>"
            "<th>書籍編號</th><th>書名</th><th>定價</th>"
            "<th>方案</th><th>單價</th><th>數量</th><th>小計</th>"
            "</tr>"
            "{rows}"
            "</table>"
            "</body></html>"
        ).format(
            tx_id=tx_id, reader_name=reader_name,
            department=department or "", ext=extension_phone,
            mobile=mobile_phone or "", strategy=strategy_label,
            total=total_collected, paid=paid, change=change,
            operator=operator_name, rows=rows_html
        )

        mail.Subject = f"書展購書明細 - {reader_name} ({tx_id})"
        mail.HTMLBody = body
        mail.Send()
        pythoncom.CoUninitialize()
    except Exception:
        pass


# ----------------------------------------------------------------
# Auth routes
# ----------------------------------------------------------------
@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        name = request.form.get("operator_name", "").strip()
        if name:
            session["operator_name"] = name
            return redirect(url_for("index"))
        return render_template("login.html", error="請輸入操作人員姓名")
    return render_template("login.html")


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


def get_operator():
    return session.get("operator_name")


# ----------------------------------------------------------------
# Page routes
# ----------------------------------------------------------------
@app.route("/")
def index():
    if not get_operator():
        return redirect(url_for("login"))
    return render_template("index.html", operator=get_operator())


@app.route("/admin")
def admin():
    if not get_operator():
        return redirect(url_for("login"))
    return render_template("admin.html", operator=get_operator())


# ----------------------------------------------------------------
# API: Settings toggle
# ----------------------------------------------------------------
@app.route("/api/admin/settings", methods=["GET", "POST"])
def admin_settings():
    if not get_operator():
        return jsonify({"success": False, "message": "Unauthorized"}), 401
    db = get_db()
    cur = db.cursor()
    if request.method == "POST":
        data = request.get_json()
        val = data.get("show_backup_strategy")
        if val in ("0", "1"):
            cur.execute("INSERT OR REPLACE INTO settings (key, value) VALUES ('show_backup_strategy', ?)", (val,))
            db.commit()
            db.close()
            return jsonify({"success": True, "show_backup_strategy": val})
        db.close()
        return jsonify({"success": False, "message": "Invalid value"}), 400
    else:
        cur.execute("SELECT value FROM settings WHERE key = 'show_backup_strategy'")
        row = cur.fetchone()
        val = row[0] if row else "0"
        db.close()
        return jsonify({"success": True, "show_backup_strategy": val})


# ----------------------------------------------------------------
# API: Book (Lookup & Add)
# ----------------------------------------------------------------
@app.route("/api/book/<book_id>", methods=["GET"])
def get_book(book_id):
    db = get_db()
    row = db.execute(
        "SELECT * FROM books WHERE book_id = ? OR isbn = ?",
        (book_id, book_id)
    ).fetchone()
    db.close()
    if row:
        pts = math.ceil(row["list_price"] / 500)
        return jsonify({
            "success": True,
            "book_id": row["book_id"],
            "isbn": row["isbn"] or "",
            "title": row["title"],
            "list_price": row["list_price"],
            "points": pts,
        })
    return jsonify({"success": False, "message": "查無此書籍 ID 或 ISBN"})


@app.route("/api/book", methods=["POST"])
def add_book():
    data = request.get_json()
    mode = data.get("mode")
    title = (data.get("title") or "").strip()
    lp = data.get("list_price")
    isbn = (data.get("isbn") or "").strip() or None

    if not title or lp is None:
        return jsonify({"success": False, "message": "書名與定價為必填"})
    try:
        lp = int(lp)
        if lp <= 0:
            raise ValueError
    except (ValueError, TypeError):
        return jsonify({"success": False, "message": "定價必須為正整數"})

    db = get_db()
    try:
        book_id = ""
        if mode == "manual":
            book_id = (data.get("book_id") or "").strip()
            if not book_id:
                return jsonify({"success": False, "message": "手動編號必須填寫 ID"})
        elif mode == "auto":
            row = db.execute(
                "SELECT book_id FROM books "
                "WHERE CAST(book_id AS INTEGER) BETWEEN 9000 AND 9999 "
                "ORDER BY CAST(book_id AS INTEGER) ASC LIMIT 1"
            ).fetchone()
            if row:
                next_id = int(row["book_id"]) - 1
                if next_id < 9000:
                    return jsonify({"success": False, "message": "自動編號已用盡 (低於 9000)"})
                book_id = str(next_id)
            else:
                book_id = "9999"
        else:
            return jsonify({"success": False, "message": "未知的建立模式"})

        db.execute(
            "INSERT INTO books (book_id, title, list_price, isbn, is_manual) VALUES (?, ?, ?, ?, 1)",
            (book_id, title, lp, isbn)
        )
        db.commit()
        pts = math.ceil(lp / 500)
        return jsonify({"success": True, "book_id": book_id, "title": title, "list_price": lp, "points": pts})
    except sqlite3.IntegrityError:
        return jsonify({"success": False, "message": f"書籍編號 {book_id} 已存在資料庫中"})
    finally:
        db.close()


# ----------------------------------------------------------------
# API: Checkout
# ----------------------------------------------------------------
@app.route("/api/checkout", methods=["POST"])
def checkout():
    if not get_operator():
        return jsonify({"success": False, "message": "尚未登入操作人員"})
    data = request.get_json()

    reader_name = (data.get("reader_name") or "").strip()
    reader_card_id = (data.get("reader_card_id") or "").strip()
    department = (data.get("department") or "").strip()
    extension_phone = (data.get("extension_phone") or "").strip()
    mobile_phone = (data.get("mobile_phone") or "").strip()

    total_price_collected = int(data.get("total_price_collected", 0))
    backup_strategy = data.get("backup_strategy") or None
    paid = int(data.get("paid", 0))
    change_amt = paid - total_price_collected
    items = data.get("items", [])

    if not reader_name or not extension_phone:
        return jsonify({"success": False, "message": "姓名與分機為必填欄位"})
    if not items:
        return jsonify({"success": False, "message": "購物車為空"})
    if paid < total_price_collected:
        return jsonify({"success": False, "message": "實收金額不足"})

    db = get_db()
    cur = db.cursor()

    # Determine sequential Order ID
    cur.execute("SELECT transaction_id FROM transactions")
    existing_ids = [r[0] for r in cur.fetchall()]
    nums = []
    for tid in existing_ids:
        if tid.startswith("Order-"):
            try:
                nums.append(int(tid.split("-")[1]))
            except ValueError:
                pass
    next_num = max(nums) + 1 if nums else 1
    tx_id = f"Order-{next_num:02d}"

    try:
        cur.execute(
            """INSERT INTO transactions
               (transaction_id, reader_name, reader_card_id, department,
                extension_phone, mobile_phone, total_price_collected,
                backup_strategy, paid, change, operator_name)
               VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
            (tx_id, reader_name, reader_card_id, department,
             extension_phone, mobile_phone, total_price_collected,
             backup_strategy, paid, change_amt, get_operator())
        )
        for it in items:
            cur.execute(
                """INSERT INTO transaction_items
                   (transaction_id, book_id, title, list_price, points_per_book,
                    scheme_used, final_unit_price, quantity, subtotal, group_id, is_ordered_7折)
                   VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, NULL, 0)""",
                (tx_id, it["book_id"], it["title"], int(it["list_price"]),
                 int(it["points"]), it["scheme_used"],
                 int(it["final_unit_price"]), int(it["quantity"]), int(it["subtotal"]))
            )
        db.commit()

        # Send email in background
        threading.Thread(
            target=send_checkout_email,
            args=(tx_id, reader_name, department, extension_phone,
                  mobile_phone, items, total_price_collected,
                  backup_strategy, paid, change_amt, get_operator()),
            daemon=True
        ).start()

        db.close()
        return jsonify({"success": True, "transaction_id": tx_id, "change": change_amt})
    except Exception as exc:
        db.rollback()
        db.close()
        return jsonify({"success": False, "message": str(exc)})


# ----------------------------------------------------------------
# FIFO Settlement Engine
# ----------------------------------------------------------------
def run_fifo_preview():
    db = get_db()
    cur = db.cursor()
    cur.execute("""
        SELECT ti.item_id, ti.transaction_id, ti.book_id, ti.title, ti.list_price, 
               ti.points_per_book, ti.final_unit_price, ti.quantity, ti.subtotal,
               t.reader_name, t.extension_phone, t.department, t.created_at
        FROM transaction_items ti
        JOIN transactions t ON ti.transaction_id = t.transaction_id
        WHERE ti.scheme_used = '跟團扣點' AND ti.group_id IS NULL
        ORDER BY t.created_at ASC, ti.item_id ASC
    """)
    rows = [dict(r) for r in cur.fetchall()]
    db.close()

    groups = []
    current_group_items = []
    current_group_points = 0

    for item in rows:
        qty = item['quantity']
        pts_per_book = item['points_per_book']

        for _ in range(qty):
            if current_group_points + pts_per_book <= 36:
                existing = next((x for x in current_group_items if x['item_id'] == item['item_id']), None)
                if existing:
                    existing['quantity'] += 1
                    existing['subtotal'] = math.ceil(existing['final_unit_price'] * existing['quantity'])
                else:
                    new_unit = dict(item)
                    new_unit['quantity'] = 1
                    new_unit['subtotal'] = item['final_unit_price']
                    current_group_items.append(new_unit)
                current_group_points += pts_per_book

                if current_group_points == 36:
                    groups.append({
                        "points": 36,
                        "items": current_group_items
                    })
                    current_group_items = []
                    current_group_points = 0
            else:
                if current_group_items:
                    groups.append({
                        "points": current_group_points,
                        "items": current_group_items
                    })
                new_unit = dict(item)
                new_unit['quantity'] = 1
                new_unit['subtotal'] = item['final_unit_price']
                current_group_items = [new_unit]
                current_group_points = pts_per_book

                if current_group_points == 36:
                    groups.append({
                        "points": 36,
                        "items": current_group_items
                    })
                    current_group_items = []
                    current_group_points = 0

    remainder = current_group_items
    return groups, remainder


@app.route("/api/admin/fifo_preview", methods=["GET"])
def api_fifo_preview():
    if not get_operator():
        return jsonify({"success": False, "message": "Unauthorized"}), 401
    groups, remainder = run_fifo_preview()
    return jsonify({
        "success": True,
        "groups": groups,
        "remainder": remainder
    })


@app.route("/api/admin/generate_group_orders", methods=["POST"])
def generate_group_orders():
    if not get_operator():
        return jsonify({"success": False, "message": "Unauthorized"}), 401

    db = get_db()
    cur = db.cursor()

    cur.execute("""
        SELECT SUM(points_per_book * quantity) 
        FROM transaction_items 
        WHERE scheme_used = '跟團扣點' AND group_id IS NULL
    """)
    total_pts = cur.fetchone()[0] or 0

    if total_pts < 36:
        db.close()
        return jsonify({"success": False, "message": "目前點數不足以生成成團訂單 (未滿 36 點)"})

    try:
        # Generate next GXX sequential label
        cur.execute("SELECT DISTINCT group_id FROM transaction_items WHERE group_id LIKE 'G%'")
        existing_gids = [r[0] for r in cur.fetchall()]
        nums = []
        for gid in existing_gids:
            try:
                nums.append(int(gid[1:]))
            except ValueError:
                pass
        next_num = max(nums) + 1 if nums else 1
        new_gid = f"G{next_num:02d}"

        needed_pts = 36
        while needed_pts > 0:
            cur.execute("""
                SELECT ti.item_id, ti.transaction_id, ti.book_id, ti.title, ti.list_price, 
                       ti.points_per_book, ti.final_unit_price, ti.quantity, ti.subtotal
                FROM transaction_items ti
                JOIN transactions t ON ti.transaction_id = t.transaction_id
                WHERE ti.scheme_used = '跟團扣點' AND ti.group_id IS NULL
                ORDER BY t.created_at ASC, ti.item_id ASC
                LIMIT 1
            """)
            item = cur.fetchone()
            if not item:
                break
            item = dict(item)

            item_pts = item['points_per_book'] * item['quantity']

            if item_pts <= needed_pts:
                cur.execute(
                    "UPDATE transaction_items SET group_id = ? WHERE item_id = ?",
                    (new_gid, item['item_id'])
                )
                needed_pts -= item_pts
            else:
                qty_to_fit = needed_pts // item['points_per_book']
                if qty_to_fit > 0:
                    remain_qty = item['quantity'] - qty_to_fit
                    remain_subtotal = math.ceil(item['final_unit_price'] * remain_qty)

                    cur.execute("""
                        INSERT INTO transaction_items 
                        (transaction_id, book_id, title, list_price, points_per_book, 
                         scheme_used, final_unit_price, quantity, subtotal, group_id, is_ordered_7折)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, NULL, 0)
                    """, (item['transaction_id'], item['book_id'], item['title'], item['list_price'],
                          item['points_per_book'], '跟團扣點', item['final_unit_price'], remain_qty, remain_subtotal))

                    fit_subtotal = math.ceil(item['final_unit_price'] * qty_to_fit)
                    cur.execute("""
                        UPDATE transaction_items 
                        SET quantity = ?, subtotal = ?, group_id = ?
                        WHERE item_id = ?
                    """, (qty_to_fit, fit_subtotal, new_gid, item['item_id']))

                    needed_pts -= qty_to_fit * item['points_per_book']
                else:
                    break
                    
        db.commit()
        db.close()
        return jsonify({"success": True, "group_id": new_gid, "message": f"成功生成成團訂單: {new_gid}"})
    except Exception as e:
        db.rollback()
        db.close()
        return jsonify({"success": False, "message": str(e)})


# ----------------------------------------------------------------
# API: Group Buy Progress
# ----------------------------------------------------------------
@app.route("/api/admin/group_progress", methods=["GET"])
def group_progress():
    db = get_db()
    cur = db.cursor()
    cur.execute("""
        SELECT SUM(points_per_book * quantity) 
        FROM transaction_items 
        WHERE scheme_used = '跟團扣點' AND group_id IS NULL
    """)
    val = cur.fetchone()[0] or 0
    db.close()

    remainder = val % 36
    points_to_go = 36 - remainder
    if remainder == 0:
        points_to_go = 36
    progress_percent = (remainder / 36.0) * 100

    return jsonify({
        "success": True,
        "current_ungrouped_points": val,
        "points_to_go": points_to_go,
        "progress_percent": progress_percent
    })


# ----------------------------------------------------------------
# Multi-Tab Excel generation helper
# ----------------------------------------------------------------
def map_strategy_text(strat):
    if strat == 'Strategy_1': return '全額退費'
    if strat == 'Strategy_2': return '若未成團，則改由7折方案購買'
    return '無'


def make_multi_tab_excel(items_list, operator, is_overall=False, include_summaries=True, is_7discount=False, exclude_backup_strategy=False, group_id_for_refunds=None):
    # Metadata
    meta_text = f"匯出時間: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} | 執行人員: {operator}"
    meta_df = pd.DataFrame([{"匯出報表資訊": meta_text}])
    
    show_strategy_on = (get_setting("show_backup_strategy", "0") == "1")
    
    # 1. Worksheet 1 (明細資料)
    mapped_w1 = []
    for r in items_list:
        if not show_strategy_on:
            backup_text = "無"
        else:
            if r.get('scheme_used') == '跟團扣點':
                backup_text = map_strategy_text(r.get('backup_strategy'))
            else:
                backup_text = "無"

        row_dict = {
            '訂單編號': r['transaction_id'],
            '購買者姓名': r['reader_name'],
            '員工編號': r['reader_card_id'] or '',
            '單位': r['department'] or '',
            '分機': r['extension_phone'],
            '手機': r['mobile_phone'] or '',
            '操作人員': r['operator_name'],
            '書籍編號': r['book_id'],
            '書名': r['title'],
            '定價': r['list_price'],
            '購書方案': r['scheme_used'],
        }
        if not exclude_backup_strategy:
            row_dict['若未成團應對方式'] = backup_text
            
        row_dict['書籍小計'] = r['subtotal']
        
        if is_overall:
            row_dict['最終成團狀態'] = r.get('最終成團狀態', '未成團')
            row_dict['團購編號'] = r.get('團購編號', '無')
            row_dict['最終應退款金額'] = r.get('最終應退款金額', 0)
            status_val = '無'
            if r.get('scheme_used') == '跟團扣點':
                status_val = '已成團' if r.get('group_id') is not None else '待成團'
            elif r.get('scheme_used') == '直接7折':
                status_val = '已下訂' if r.get('is_ordered_7折') == 1 else '尚未下訂'
            row_dict['狀態'] = status_val
            row_dict['扣點數'] = r.get('points_per_book', 0) * r.get('quantity', 1)
            
        if is_7discount:
            row_dict['狀態'] = '已下訂' if r.get('is_ordered_7折') == 1 else '尚未下訂'
            
        mapped_w1.append(row_dict)
    df_w1 = pd.DataFrame(mapped_w1)
    
    # 2. Worksheet 2 (每筆結帳紀錄清單)
    seen_tx = set()
    mapped_w2 = []
    tx_totals = {}
    for r in items_list:
        tx_id = r['transaction_id']
        tx_totals[tx_id] = tx_totals.get(tx_id, 0) + r['subtotal']
        
    for r in items_list:
        tx_id = r['transaction_id']
        if tx_id not in seen_tx:
            seen_tx.add(tx_id)
            mapped_w2.append({
                '訂單編號': tx_id,
                '購買者姓名': r['reader_name'],
                '單位': r['department'] or '',
                '分機': r['extension_phone'],
                '手機': r['mobile_phone'] or '',
                '訂單總金額': tx_totals[tx_id],
                '實收總金額': r['total_price_collected'],
                '找零': r.get('change') or 0,
                '操作人員': r['operator_name'],
                '結帳時間': r['created_at']
            })
    df_w2 = pd.DataFrame(mapped_w2)
    
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        w1_name = "【工作表 1：目前狀態總表】" if is_overall else "【工作表 1：明細資料】"
        df_w1.to_excel(writer, sheet_name=w1_name, index=False)
        df_w2.to_excel(writer, sheet_name="【工作表 2：每筆結帳紀錄清單】", index=False)
        
        if include_summaries:
            # 3. Worksheet 3
            group_buy_items = [r for r in items_list if r['scheme_used'] == '跟團扣點']
            if group_buy_items:
                df_gb = pd.DataFrame(group_buy_items)
                df_w3 = df_gb.groupby(['book_id', 'title', 'list_price', 'points_per_book']).agg({'quantity': 'sum'}).reset_index()
                df_w3['扣點數'] = df_w3['points_per_book'] * df_w3['quantity']
                df_w3 = df_w3[['book_id', 'title', 'list_price', 'quantity', '扣點數']]
                df_w3.columns = ['書籍編號', '書名', '定價', '總冊數', '扣點數']
            else:
                df_w3 = pd.DataFrame(columns=['書籍編號', '書名', '定價', '總冊數', '扣點數'])
            df_w3.to_excel(writer, sheet_name="【工作表 3：本批團購方案書籍清單】", index=False)
            
            if group_id_for_refunds is not None:
                # Add Worksheet: 溢收退款明細
                tx_refunds = {}
                for r in items_list:
                    if r.get('backup_strategy') == 'Strategy_2':
                        price_a = math.ceil(r['points_per_book'] * 245)
                        price_b = math.ceil(r['list_price'] * 0.7)
                        upfront = max(price_a, price_b) * r['quantity']
                        group_cost = price_a * r['quantity']
                        if upfront > group_cost:
                            diff = upfront - group_cost
                            tx_id = r['transaction_id']
                            if tx_id not in tx_refunds:
                                tx_refunds[tx_id] = {
                                    '訂單編號': tx_id,
                                    '購買者姓名': r['reader_name'],
                                    '單位': r['department'] or '',
                                    '分機': r['extension_phone'],
                                    '手機': r['mobile_phone'] or '',
                                    '溢收退款金額': 0
                                }
                            tx_refunds[tx_id]['溢收退款金額'] += diff
                if tx_refunds:
                    df_refunds = pd.DataFrame(list(tx_refunds.values()))
                else:
                    df_refunds = pd.DataFrame(columns=['訂單編號', '購買者姓名', '單位', '分機', '手機', '溢收退款金額'])
                df_refunds.to_excel(writer, sheet_name="溢收退款明細", index=False)
            else:
                # 4. Worksheet 4 (Only if NOT doing refunds)
                seven_fold_items = [r for r in items_list if r['scheme_used'] == '直接7折']
                if seven_fold_items:
                    df_sf = pd.DataFrame(seven_fold_items)
                    df_w4 = df_sf.groupby(['book_id', 'title', 'list_price']).agg({'quantity': 'sum'}).reset_index()
                    df_w4.columns = ['書籍編號', '書名', '定價', '總冊數']
                else:
                    df_w4 = pd.DataFrame(columns=['書籍編號', '書名', '定價', '總冊數'])
                df_w4.to_excel(writer, sheet_name="【工作表 4：本批7折方案書籍清單】", index=False)
                
        # Write "匯出報表資訊" sheet as the last (rightmost) tab
        meta_df.to_excel(writer, sheet_name="匯出報表資訊", index=False)
            
    output.seek(0)
    return output


# ----------------------------------------------------------------
# API: Group & 7-Discount exports
# ----------------------------------------------------------------
@app.route("/api/admin/export_group/<group_id>", methods=["GET"])
def export_group(group_id):
    if not get_operator():
        return "Unauthorized", 401
    db = get_db()
    cur = db.cursor()
    cur.execute("""
        SELECT ti.*, t.reader_name, t.reader_card_id, t.department, t.extension_phone, t.mobile_phone, t.created_at,
               t.operator_name, t.backup_strategy, t.total_price_collected, t.change
        FROM transaction_items ti
        JOIN transactions t ON ti.transaction_id = t.transaction_id
        WHERE ti.group_id = ?
        ORDER BY t.created_at ASC, ti.item_id ASC
    """, (group_id,))
    rows = [dict(r) for r in cur.fetchall()]
    db.close()

    if not rows:
        return "Group not found or empty", 404

    excel_io = make_multi_tab_excel(rows, get_operator(), include_summaries=True, group_id_for_refunds=group_id)
    excel_io.seek(0)
    timestamp = datetime.now().strftime('%Y%m%d%H%M')
    
    return send_file(
        excel_io,
        download_name=f"團購訂單_{group_id}_{timestamp}.xlsx",
        as_attachment=True,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


@app.route("/api/admin/export_7discount", methods=["GET"])
def export_7discount():
    if not get_operator():
        return jsonify({"success": False, "message": "Unauthorized"}), 401

    db = get_db()
    cur = db.cursor()
    cur.execute("""
        SELECT ti.*, t.reader_name, t.reader_card_id, t.department, t.extension_phone, t.mobile_phone, t.created_at,
               t.operator_name, t.backup_strategy, t.total_price_collected, t.change
        FROM transaction_items ti
        JOIN transactions t ON ti.transaction_id = t.transaction_id
        WHERE ti.scheme_used = '直接7折' AND ti.is_ordered_7折 = 0
        ORDER BY t.created_at ASC, ti.item_id ASC
    """)
    rows = [dict(r) for r in cur.fetchall()]

    if not rows:
        db.close()
        return jsonify({"success": False, "message": "無未排產的7折書籍明細"}), 400

    excel_io = make_multi_tab_excel(rows, get_operator(), is_overall=False, include_summaries=False, is_7discount=False, exclude_backup_strategy=True)
    excel_io.seek(0)

    cur.execute("UPDATE transaction_items SET is_ordered_7折 = 1 WHERE scheme_used = '直接7折' AND is_ordered_7折 = 0")
    db.commit()
    db.close()

    timestamp = datetime.now().strftime('%Y%m%d%H%M')
    return send_file(
        excel_io,
        download_name=f"7折訂單_{timestamp}.xlsx",
        as_attachment=True,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


@app.route("/api/admin/export_7discount_history", methods=["GET"])
def export_7discount_history():
    if not get_operator():
        return jsonify({"success": False, "message": "Unauthorized"}), 401

    db = get_db()
    cur = db.cursor()
    cur.execute("""
        SELECT ti.*, t.reader_name, t.reader_card_id, t.department, t.extension_phone, t.mobile_phone, t.created_at,
               t.operator_name, t.backup_strategy, t.total_price_collected, t.change
        FROM transaction_items ti
        JOIN transactions t ON ti.transaction_id = t.transaction_id
        WHERE ti.scheme_used = '直接7折'
        ORDER BY t.created_at ASC, ti.item_id ASC
    """)
    rows = [dict(r) for r in cur.fetchall()]
    db.close()

    if not rows:
        return jsonify({"success": False, "message": "無7折書籍歷史明細紀錄"}), 400

    excel_io = make_multi_tab_excel(rows, get_operator(), is_overall=False, include_summaries=False, is_7discount=True, exclude_backup_strategy=True)
    excel_io.seek(0)

    timestamp = datetime.now().strftime('%Y%m%d%H%M')
    return send_file(
        excel_io,
        download_name=f"歷史7折訂單_{timestamp}.xlsx",
        as_attachment=True,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


# ----------------------------------------------------------------
# API: Group Buy Failure Settlement (Button 2)
# ----------------------------------------------------------------
@app.route("/api/admin/export_group_failure", methods=["GET"])
def export_group_failure():
    if not get_operator():
        return "Unauthorized", 401

    db = get_db()
    cur = db.cursor()
    cur.execute("""
        SELECT ti.*, t.reader_name, t.reader_card_id, t.department, t.extension_phone, t.mobile_phone, t.created_at,
               t.operator_name, t.backup_strategy, t.total_price_collected, t.change
        FROM transaction_items ti
        JOIN transactions t ON ti.transaction_id = t.transaction_id
        WHERE ti.scheme_used = '跟團扣點' AND ti.group_id IS NULL
        ORDER BY t.created_at ASC, ti.item_id ASC
    """)
    rows = [dict(r) for r in cur.fetchall()]
    
    if not rows:
        db.close()
        return jsonify({"success": False, "message": "無目前未成團之跟團扣點書籍明細"}), 400

    # Worksheet 1: 未成團書籍訂購清單
    # Columns: 書籍編號, 書名, 定價, 總冊數, 處理方式, 7折單價
    w1_data = []
    for r in rows:
        proc_type = "7折訂書" if r['backup_strategy'] == 'Strategy_2' else "退款不訂"
        w1_data.append({
            '書籍編號': r['book_id'],
            '書名': r['title'],
            '定價': r['list_price'],
            'quantity': r['quantity'],
            '處理方式': proc_type,
            '7折單價': math.ceil(r['list_price'] * 0.7)
        })
    df_w1_raw = pd.DataFrame(w1_data)
    if not df_w1_raw.empty:
        df_w1 = df_w1_raw.groupby(['書籍編號', '書名', '定價', '處理方式', '7折單價']).agg({'quantity': 'sum'}).reset_index()
        df_w1.columns = ['書籍編號', '書名', '定價', '處理方式', '7折單價', '總冊數']
        df_w1 = df_w1[['書籍編號', '書名', '定價', '總冊數', '處理方式', '7折單價']]
    else:
        df_w1 = pd.DataFrame(columns=['書籍編號', '書名', '定價', '總冊數', '處理方式', '7折單價'])

    # Worksheet 2: 全額退款名冊 (Strategy 1)
    # Columns: 訂單編號, 購買者姓名, 單位, 分機, 手機, 應退款總金額
    w2_raw = [r for r in rows if r['backup_strategy'] == 'Strategy_1' or r['backup_strategy'] is None]
    w2_grouped = {}
    for r in w2_raw:
        tx_id = r['transaction_id']
        item_refund = math.ceil(r['points_per_book'] * 245) * r['quantity']
        if tx_id not in w2_grouped:
            w2_grouped[tx_id] = {
                '訂單編號': tx_id,
                '購買者姓名': r['reader_name'],
                '單位': r['department'] or '',
                '分機': r['extension_phone'],
                '手機': r['mobile_phone'] or '',
                '應退款總金額': 0
            }
        w2_grouped[tx_id]['應退款總金額'] += item_refund
    df_w2 = pd.DataFrame(list(w2_grouped.values()))
    if df_w2.empty:
        df_w2 = pd.DataFrame(columns=['訂單編號', '購買者姓名', '單位', '分機', '手機', '應退款總金額'])

    # Worksheet 3: 改7折退差額名冊 (Strategy 2)
    # Columns: 訂單編號, 購買者姓名, 單位, 分機, 手機, 書籍編號, 書名, 現場預收金額, 7折結案總價, 應退差額
    w3_raw = [r for r in rows if r['backup_strategy'] == 'Strategy_2']
    w3_data = []
    for r in w3_raw:
        price_a = math.ceil(r['points_per_book'] * 245)
        price_b = math.ceil(r['list_price'] * 0.7)
        
        # Upfront collected per item
        upfront_collected_item = max(price_a, price_b) * r['quantity']
        final_7_cost = price_b * r['quantity']
        diff = upfront_collected_item - final_7_cost
        
        w3_data.append({
            '訂單編號': r['transaction_id'],
            '購買者姓名': r['reader_name'],
            '單位': r['department'] or '',
            '分機': r['extension_phone'],
            '手機': r['mobile_phone'] or '',
            '書籍編號': r['book_id'],
            '書名': r['title'],
            '現場預收金額': upfront_collected_item,
            '7折結案總價': final_7_cost,
            '應退差額': diff
        })
    df_w3 = pd.DataFrame(w3_data)
    if df_w3.empty:
        df_w3 = pd.DataFrame(columns=['訂單編號', '購買者姓名', '單位', '分機', '手機', '書籍編號', '書名', '現場預收金額', '7折結案總價', '應退差額'])

    db.close()

    operator = get_operator()
    meta_text = f"匯出時間: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} | 執行人員: {operator}"
    meta_df = pd.DataFrame([{"匯出報表資訊": meta_text}])

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df_w1.to_excel(writer, sheet_name="未成團書籍訂購清單", index=False)
        df_w2.to_excel(writer, sheet_name="全額退款名冊", index=False)
        df_w3.to_excel(writer, sheet_name="改7折退差額名冊", index=False)
        meta_df.to_excel(writer, sheet_name="匯出報表資訊", index=False)
        
    output.seek(0)
    timestamp = datetime.now().strftime('%Y%m%d%H%M')
    return send_file(
        output,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name=f"成團失敗結算明細_{timestamp}.xlsx"
    )


@app.route("/api/admin/unsettled_groups", methods=["GET"])
def api_unsettled_groups_list():
    if not get_operator():
        return jsonify({"success": False, "message": "Unauthorized"}), 401
    db = get_db()
    cur = db.cursor()
    cur.execute("SELECT DISTINCT group_id FROM transaction_items WHERE group_id IS NOT NULL ORDER BY group_id ASC")
    gids = [r[0] for r in cur.fetchall()]
    cur.execute("SELECT COUNT(*) FROM transaction_items WHERE scheme_used = '直接7折' AND is_ordered_7折 = 0")
    unsettled_7_count = cur.fetchone()[0] or 0
    cur.execute("SELECT COUNT(*) FROM transaction_items WHERE scheme_used = '跟團扣點' AND group_id IS NULL")
    unsettled_group_count = cur.fetchone()[0] or 0
    db.close()
    return jsonify({
        "success": True,
        "group_ids": gids,
        "unsettled_7_count": unsettled_7_count,
        "unsettled_group_count": unsettled_group_count
    })


# ----------------------------------------------------------------
# Dual-Track Report exports
# ----------------------------------------------------------------
@app.route("/api/export/unexported", methods=["GET"])
def export_unexported():
    if not get_operator():
        return "Unauthorized", 401

    db = get_db()
    cur = db.cursor()
    cur.execute("""
        SELECT ti.*, t.reader_name, t.reader_card_id, t.department, t.extension_phone, t.mobile_phone, t.created_at,
               t.operator_name, t.backup_strategy, t.total_price_collected, t.change
        FROM transaction_items ti
        JOIN transactions t ON ti.transaction_id = t.transaction_id
        WHERE t.exported_at IS NULL
        ORDER BY t.created_at ASC, ti.item_id ASC
    """)
    rows = [dict(r) for r in cur.fetchall()]

    if not rows:
        db.close()
        return jsonify({"success": False, "message": "沒有未匯出的交易紀錄"})

    tx_ids = list(set([r['transaction_id'] for r in rows]))
    ph = ",".join("?" * len(tx_ids))
    cur.execute(f"UPDATE transactions SET exported_at = CURRENT_TIMESTAMP WHERE transaction_id IN ({ph})", tx_ids)
    db.commit()
    db.close()

    excel_io = make_multi_tab_excel(rows, get_operator(), include_summaries=True)
    excel_io.seek(0)
    timestamp = datetime.now().strftime('%Y%m%d%H%M')
    
    session.clear()
    
    return send_file(
        excel_io,
        download_name=f"班別轉換明細_{timestamp}.xlsx",
        as_attachment=True,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


@app.route("/api/export/today", methods=["GET"])
def export_today():
    if not get_operator():
        return "Unauthorized", 401

    db = get_db()
    cur = db.cursor()
    cur.execute("""
        SELECT ti.*, t.reader_name, t.reader_card_id, t.department, t.extension_phone, t.mobile_phone, t.created_at,
               t.operator_name, t.backup_strategy, t.total_price_collected, t.change
        FROM transaction_items ti
        JOIN transactions t ON ti.transaction_id = t.transaction_id
        WHERE date(t.created_at) = date('now', 'localtime')
        ORDER BY t.created_at ASC, ti.item_id ASC
    """)
    rows = [dict(r) for r in cur.fetchall()]
    db.close()

    if not rows:
        return jsonify({"success": False, "message": "今日尚無交易紀錄"})

    excel_io = make_multi_tab_excel(rows, get_operator(), include_summaries=True)
    excel_io.seek(0)
    timestamp = datetime.now().strftime('%Y%m%d%H%M')
    return send_file(
        excel_io,
        download_name=f"當日結帳明細_{timestamp}.xlsx",
        as_attachment=True,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


@app.route("/api/export/overall", methods=["GET"])
def export_overall():
    if not get_operator():
        return "Unauthorized", 401

    db = get_db()
    cur = db.cursor()
    cur.execute("""
        SELECT ti.*, t.reader_name, t.reader_card_id, t.department, t.extension_phone, t.mobile_phone, t.created_at,
               t.operator_name, t.backup_strategy, t.total_price_collected, t.change
        FROM transaction_items ti
        JOIN transactions t ON ti.transaction_id = t.transaction_id
        ORDER BY t.created_at ASC, ti.item_id ASC
    """)
    rows = [dict(r) for r in cur.fetchall()]
    db.close()

    if not rows:
        return jsonify({"success": False, "message": "資料庫內尚無交易明細紀錄"})

    # Compute transaction refunds
    tx_items = {}
    for r in rows:
        tx_items.setdefault(r['transaction_id'], []).append(r)

    tx_refunds = {}
    for tx_id, items_list in tx_items.items():
        total_collected = items_list[0]['total_price_collected']
        backup_strat = items_list[0]['backup_strategy']

        true_cost_sum = 0
        for item in items_list:
            if item['scheme_used'] == '直接7折':
                true_cost_sum += item['subtotal']
            else:
                if item['group_id'] is not None:
                    item_cost = math.ceil(item['points_per_book'] * 245) * item['quantity']
                    true_cost_sum += item_cost
                else:
                    if backup_strat == 'Strategy_1':
                        true_cost_sum += 0
                    elif backup_strat == 'Strategy_2':
                        price_b = math.ceil(item['list_price'] * 0.7)
                        true_cost_sum += math.ceil(price_b * item['quantity'])
                    else:
                        true_cost_sum += 0
        tx_refunds[tx_id] = total_collected - true_cost_sum

    # Map output row-by-row
    mapped_rows = []
    for r in rows:
        group_status = '直接7折'
        if r['scheme_used'] == '跟團扣點':
            group_status = '已成團' if r['group_id'] is not None else '未成團'

        # Append overall columns
        r['最終成團狀態'] = group_status
        r['團購編號'] = r['group_id'] or '無'
        r['最終應退款金額'] = tx_refunds[r['transaction_id']]
        mapped_rows.append(r)

    excel_io = make_multi_tab_excel(mapped_rows, get_operator(), is_overall=True, include_summaries=False)
    excel_io.seek(0)
    timestamp = datetime.now().strftime('%Y%m%d%H%M')
    return send_file(
        excel_io,
        download_name=f"目前狀態總表_{timestamp}.xlsx",
        as_attachment=True,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


if __name__ == "__main__":
    app.run(debug=False, host="127.0.0.1", port=5000)
