"""Web dashboard for Smart Expense Tracker; reads/writes the bot's SQLite DB."""
import os
from datetime import date, timedelta
from flask import Flask, jsonify, render_template, request
import app as tracker

web = Flask(__name__)


def resolve_user_id():
    configured = os.getenv("DASHBOARD_USER_ID", "").strip()
    if configured:
        return configured
    with tracker.db() as conn:
        rows = conn.execute(
            "SELECT user_id FROM transactions UNION SELECT user_id FROM budgets"
        ).fetchall()
    users = [r[0] for r in rows]
    if len(users) == 1:
        return users[0]
    if not users:
        return None
    raise RuntimeError(
        "Ada beberapa pengguna di database. Atur DASHBOARD_USER_ID di file .env "
        "dengan Telegram user ID yang ingin ditampilkan."
    )


def selected_month():
    month = request.args.get("month", tracker.current_month())
    if not tracker.valid_month(month):
        raise ValueError("Format bulan harus YYYY-MM.")
    return month


def row_dict(row):
    return {key: row[key] for key in row.keys()}


@web.get("/")
def index():
    return render_template("index.html")


@web.get("/api/dashboard")
def dashboard_data():
    try:
        user_id = resolve_user_id()
        month = selected_month()
        start, end = tracker.month_range(month)
        if user_id is None:
            return jsonify({"configured": False, "message": "Belum ada transaksi. Kirim transaksi pertama melalui bot Telegram."})
        expenses = tracker.get_total(user_id, start, end, "expense")
        income = tracker.get_total(user_id, start, end, "income")
        categories = [row_dict(r) for r in tracker.get_category_summary(user_id, start, end)]
        transactions = [row_dict(r) for r in tracker.get_transactions(user_id, start, end, 8)]
        budget = tracker.get_budget(user_id, month)
        budget_amount = budget[0] if budget else 0
        daily = [row_dict(r) for r in tracker.get_daily_totals(user_id, start, end)]
        today = tracker.today_wib()
        week_start = today - timedelta(days=6)
        week_rows = tracker.get_daily_totals(user_id, week_start.isoformat(), today.isoformat())
        week_map = {r["day"]: r["total"] for r in week_rows}
        weekly = [{"date": (week_start + timedelta(days=i)).isoformat(), "total": week_map.get((week_start + timedelta(days=i)).isoformat(), 0)} for i in range(7)]
        total_for_percent = sum(x["total"] for x in categories) or 1
        for item in categories:
            item["percentage"] = round(item["total"] / total_for_percent * 100, 1)
        return jsonify({
            "configured": True, "month": month, "income": income, "expenses": expenses,
            "balance": income - expenses, "budget": budget_amount,
            "remaining": budget_amount - expenses if budget_amount else None,
            "budget_percentage": min(100, round(expenses / budget_amount * 100)) if budget_amount else 0,
            "categories": categories, "transactions": transactions,
            "weekly": weekly, "daily": daily,
        })
    except (ValueError, RuntimeError) as exc:
        return jsonify({"error": str(exc)}), 400


@web.get("/api/transactions")
def transactions_data():
    try:
        user_id, month = resolve_user_id(), selected_month()
        if user_id is None:
            return jsonify({"transactions": []})
        start, end = tracker.month_range(month)
        rows = tracker.get_transactions(user_id, start, end, 200)
        return jsonify({"transactions": [row_dict(r) for r in rows]})
    except (ValueError, RuntimeError) as exc:
        return jsonify({"error": str(exc)}), 400


@web.post("/api/transactions")
def create_transaction():
    try:
        user_id = resolve_user_id()
        if user_id is None:
            return jsonify({"error": "Catat satu transaksi melalui Telegram terlebih dahulu agar akun dapat dikenali."}), 400
        data = request.get_json(force=True)
        amount = int(data.get("amount", 0))
        category = data.get("category", "Others")
        tx_type = data.get("type", "expense")
        tx_date = data.get("date", tracker.today_wib().isoformat())
        description = str(data.get("description", "")).strip()
        if not description or amount <= 0 or amount > tracker.MAX_AMOUNT:
            return jsonify({"error": "Deskripsi dan nominal valid wajib diisi."}), 400
        if category not in tracker.CATEGORIES or tx_type not in ("expense", "income"):
            return jsonify({"error": "Kategori atau tipe transaksi tidak valid."}), 400
        date.fromisoformat(tx_date)
        tx = tracker.ParsedTransaction(description=description, amount_idr=amount, category=category,
            transaction_type=tx_type, transaction_date=tx_date)
        new_id = tracker.add_transaction(user_id, tx)
        return jsonify({"ok": True, "id": new_id}), 201
    except (ValueError, RuntimeError) as exc:
        return jsonify({"error": str(exc)}), 400


@web.put("/api/budget")
def update_budget():
    try:
        user_id = resolve_user_id()
        if user_id is None:
            return jsonify({"error": "Catat satu transaksi melalui Telegram terlebih dahulu."}), 400
        data = request.get_json(force=True)
        amount = int(data.get("amount", 0))
        month = data.get("month", tracker.current_month())
        if amount <= 0 or amount > tracker.MAX_AMOUNT or not tracker.valid_month(month):
            return jsonify({"error": "Nominal atau bulan budget tidak valid."}), 400
        tracker.set_budget_db(user_id, month, amount)
        return jsonify({"ok": True})
    except (ValueError, RuntimeError) as exc:
        return jsonify({"error": str(exc)}), 400


@web.delete("/api/transactions/<int:transaction_id>")
def remove_transaction(transaction_id):
    try:
        user_id = resolve_user_id()
        if user_id is None or not tracker.delete_transaction_db(user_id, transaction_id):
            return jsonify({"error": "Transaksi tidak ditemukan."}), 404
        return jsonify({"ok": True})
    except RuntimeError as exc:
        return jsonify({"error": str(exc)}), 400


if __name__ == "__main__":
    tracker.initialize_database()
    print("Dashboard tersedia di http://127.0.0.1:5000")
    web.run(host="127.0.0.1", port=int(os.getenv("WEB_PORT", "5000")), debug=False)
