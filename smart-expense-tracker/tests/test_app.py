import asyncio
import io
from datetime import date, timedelta
from types import SimpleNamespace
from unittest.mock import AsyncMock, MagicMock

import pytest
from openpyxl import load_workbook

import app

FIXED_TODAY = date(2026, 11, 29)
YESTERDAY = (FIXED_TODAY - timedelta(days=1)).isoformat()


@pytest.fixture(autouse=True)
def isolated(tmp_path, monkeypatch):
    monkeypatch.setattr(app, "DB_NAME", str(tmp_path / "test.db"))
    monkeypatch.setattr(app, "today_wib", lambda: FIXED_TODAY)
    monkeypatch.setattr(app, "OPENAI_API_KEY", "")
    monkeypatch.setattr(app, "_openai_client", None)
    monkeypatch.setattr(app, "CONFIRM_BEFORE_SAVE", True)
    app.initialize_database()


# ---------------------------------------------------------------- fakes
def make_update(text="", user_id=111):
    message = MagicMock()
    message.text = text
    message.reply_text = AsyncMock()
    message.reply_document = AsyncMock()
    message.reply_photo = AsyncMock()
    update = SimpleNamespace(
        effective_user=SimpleNamespace(id=user_id),
        effective_message=message,
        callback_query=None,
    )
    return update, message


def make_context(*args):
    return SimpleNamespace(args=list(args), user_data={})


def run(coro):
    return asyncio.run(coro)


def last_text(message):
    return message.reply_text.call_args.args[0]


def all_text(message):
    return "\n".join(c.args[0] for c in message.reply_text.call_args_list)


def parsed(desc="Kopi", amount=18000, cat="Food & Beverage", kind="expense", day=None):
    return app.ParsedTransaction(
        description=desc, amount_idr=amount, category=cat,
        transaction_type=kind, transaction_date=day or FIXED_TODAY.isoformat(),
    )


# ---------------------------------------------------------------- amount parsing
@pytest.mark.parametrize("text,expected", [
    ("18 ribu", 18000), ("25k", 25000), ("1,5 juta", 1500000), ("2 jt", 2000000),
    ("1jt", 1000000), ("500rb", 500000), ("1.000.000", 1000000), ("1500000", 1500000),
    ("Rp 20.000", 20000), ("abc", None), ("", None),
])
def test_parse_amount_text(text, expected):
    assert app.parse_amount_text(text) == expected


def test_rupiah_format():
    assert app.rupiah(18000) == "Rp18.000"
    assert app.rupiah(1500000) == "Rp1.500.000"


# ---------------------------------------------------------------- local parser
def test_parser_doc_example_three_transactions():
    r = app.local_parse("Tadi pagi gue beli kopi 18 ribu, terus makan siang 25k sama naik gojek 12 ribu.")
    got = [(t.description, t.amount_idr, t.category) for t in r.transactions]
    assert got == [
        ("Kopi", 18000, "Food & Beverage"),
        ("Makan siang", 25000, "Food & Beverage"),
        ("Gojek", 12000, "Transportation"),
    ]
    assert all(t.transaction_date == FIXED_TODAY.isoformat() for t in r.transactions)


def test_parser_relative_date_carries_over():
    r = app.local_parse("Kemarin gue makan nasi goreng 20 ribu sama beli bensin 30k.")
    assert [(t.amount_idr, t.category, t.transaction_date) for t in r.transactions] == [
        (20000, "Food & Beverage", YESTERDAY),
        (30000, "Transportation", YESTERDAY),
    ]


def test_parser_income_and_juta():
    r = app.local_parse("Dapat uang freelance 500 ribu")
    assert r.transactions[0].transaction_type == "income"
    assert r.transactions[0].amount_idr == 500000
    r = app.local_parse("gaji 1,5 juta")
    assert r.transactions[0].amount_idr == 1500000
    assert r.transactions[0].transaction_type == "income"


def test_parser_multiple_without_connectors():
    r = app.local_parse("Kopi 18k, makan 25 ribu, grab 12k")
    assert [t.amount_idr for t in r.transactions] == [18000, 25000, 12000]
    assert r.transactions[2].category == "Transportation"


def test_parser_two_amounts_in_one_segment():
    r = app.local_parse("kopi 18k roti 10k")
    assert [(t.description, t.amount_idr) for t in r.transactions] == [("Kopi", 18000), ("Roti", 10000)]


def test_parser_unclear_input_asks_clarification():
    r = app.local_parse("Tadi beli sesuatu")
    assert r.transactions == []
    assert r.clarification


def test_parser_skips_planned_purchase():
    r = app.local_parse("mau beli laptop 5 juta")
    assert r.transactions == []
    assert "rencana" in r.clarification


def test_parser_amount_without_description():
    r = app.local_parse("20 ribu")
    assert r.transactions == []
    assert "Untuk apa" in r.clarification


@pytest.mark.parametrize("text,cat", [
    ("beli buku 50 ribu", "Education"), ("token listrik 100k", "Bills"),
    ("obat batuk 15k", "Health"), ("nonton bioskop 50k", "Entertainment"),
    ("beli baju 150k", "Shopping"), ("potong rambut 30k", "Personal Care"),
    ("sesuatu aneh 10k", "Others"),
])
def test_category_guess(text, cat):
    assert app.local_parse(text).transactions[0].category == cat


# ---------------------------------------------------------------- AI path
def test_ai_path_used_when_available(monkeypatch):
    fake = ParsedFake = app.ExpenseExtraction(transactions=[parsed("Dari AI", 5000)], clarification="")
    client = MagicMock()
    client.responses.parse.return_value = SimpleNamespace(output_parsed=fake)
    monkeypatch.setattr(app, "OPENAI_API_KEY", "sk-test")
    monkeypatch.setattr(app, "_openai_client", client)
    result, source = app.parse_transaction("apa saja")
    assert source == "ai"
    assert result.transactions[0].description == "Dari AI"
    kwargs = client.responses.parse.call_args.kwargs
    assert kwargs["text_format"] is app.ExpenseExtraction


def test_ai_failure_falls_back_to_local(monkeypatch):
    client = MagicMock()
    client.responses.parse.side_effect = RuntimeError("API down")
    monkeypatch.setattr(app, "OPENAI_API_KEY", "sk-test")
    monkeypatch.setattr(app, "_openai_client", client)
    result, source = app.parse_transaction("kopi 18k")
    assert source == "local"
    assert result.transactions[0].amount_idr == 18000


# ---------------------------------------------------------------- validation
def test_validation_rules():
    assert app.validate_transaction(parsed())[0]
    assert not app.validate_transaction(parsed(amount=0))[0]
    assert not app.validate_transaction(parsed(amount=-5))[0]
    assert not app.validate_transaction(parsed(amount=2_000_000_000))[0]
    assert not app.validate_transaction(parsed(desc="  "))[0]
    assert not app.validate_transaction(parsed(day="2026-12-31"))[0]
    assert not app.validate_transaction(parsed(day="bukan-tanggal"))[0]
    bad_category = app.ParsedTransaction.model_construct(
        description="x", amount_idr=1000, category="Food Expense",
        transaction_type="expense", transaction_date=FIXED_TODAY.isoformat(),
    )
    assert not app.validate_transaction(bad_category)[0]


# ---------------------------------------------------------------- database
def test_database_crud_and_isolation():
    tid = app.add_transaction(1, parsed("Kopi", 18000))
    app.add_transaction(1, parsed("Gaji", 1000000, "Others", "income"))
    app.add_transaction(2, parsed("Punya orang lain", 99999))

    today = FIXED_TODAY.isoformat()
    assert app.get_total_expense(1, today, today) == 18000
    assert app.get_total(1, today, today, "income") == 1000000
    assert app.get_total_expense(2, today, today) == 99999

    assert app.update_transaction(1, tid, "amount", 20000)
    assert app.get_transaction(1, tid)["amount"] == 20000
    assert not app.update_transaction(2, tid, "amount", 1)      # bukan milik user 2
    assert not app.delete_transaction_db(2, tid)
    assert app.delete_transaction_db(1, tid)
    assert app.get_transaction(1, tid) is None


def test_sql_injection_is_treated_as_text():
    app.add_transaction(1, parsed("x'); DROP TABLE transactions;--", 1000))
    assert len(app.get_transactions(1, "2000-01-01", "2100-01-01")) == 1


def test_category_and_daily_summary():
    app.add_transaction(1, parsed("A", 10000, "Food & Beverage"))
    app.add_transaction(1, parsed("B", 30000, "Transportation"))
    app.add_transaction(1, parsed("C", 5000, "Food & Beverage", day="2026-11-10"))
    cats = app.get_category_summary(1, "2026-11-01", "2026-11-30")
    assert [(c["category"], c["total"]) for c in cats] == [("Transportation", 30000), ("Food & Beverage", 15000)]
    daily = app.get_daily_totals(1, "2026-11-01", "2026-11-30")
    assert [(d["day"], d["total"]) for d in daily] == [("2026-11-10", 5000), ("2026-11-29", 40000)]


def test_budget_carry_over_from_previous_month():
    app.set_budget_db(1, "2026-10", 500000)
    assert app.get_budget(1, "2026-11") == (500000, "2026-10")
    app.set_budget_db(1, "2026-11", 800000)
    assert app.get_budget(1, "2026-11") == (800000, "2026-11")
    assert app.get_budget(2, "2026-11") is None


def test_month_range():
    assert app.month_range("2026-02") == ("2026-02-01", "2026-02-28")
    assert app.month_range("2028-02") == ("2028-02-01", "2028-02-29")
    assert app.valid_month("2026-11") and not app.valid_month("2026-13")


# ---------------------------------------------------------------- excel & chart
def test_excel_content():
    app.add_transaction(1, parsed("Kopi", 18000))
    app.add_transaction(1, parsed("Bensin", 30000, "Transportation"))
    app.add_transaction(1, parsed("Gaji", 100000, "Others", "income"))
    rows = app.get_transactions(1, "2026-11-01", "2026-11-30")
    wb = load_workbook(app.build_excel(rows, "2026-11"))
    assert wb.sheetnames == ["Transaksi", "Ringkasan"]
    ws = wb["Transaksi"]
    assert [c.value for c in ws[1]] == ["ID", "Tanggal", "Deskripsi", "Kategori", "Tipe", "Jumlah (IDR)"]
    assert ws.max_row == 4
    summary = {r[0].value: r[1].value for r in wb["Ringkasan"].iter_rows(min_row=3, max_row=5)}
    assert summary == {"Total pengeluaran": 48000, "Total pemasukan": 100000, "Saldo bersih": 52000}


def test_chart_is_valid_png():
    app.add_transaction(1, parsed("Kopi", 18000))
    app.add_transaction(1, parsed("Bensin", 30000, "Transportation", day="2026-11-20"))
    cats = app.get_category_summary(1, "2026-11-01", "2026-11-30")
    daily = app.get_daily_totals(1, "2026-11-01", "2026-11-30")
    png = app.build_chart(cats, daily, "2026-11").read()
    assert png[:8] == b"\x89PNG\r\n\x1a\n" and len(png) > 5000


# ---------------------------------------------------------------- telegram handlers
def test_start_and_help():
    for fn in (app.start, app.help_command):
        update, msg = make_update()
        run(fn(update, make_context()))
        assert "/setbudget" in last_text(msg) and "/edit" in last_text(msg)


def send_text(text, ctx=None, user_id=111):
    update, msg = make_update(text, user_id)
    ctx = ctx or make_context()
    run(app.process_message(update, ctx))
    return update, msg, ctx


def press(ctx, msg_with_markup, action, user_id=111):
    """Simulasikan klik tombol Simpan/Batal."""
    markup = msg_with_markup.reply_text.call_args.kwargs["reply_markup"]
    buttons = markup.args[0][0]
    data = buttons[0 if action == "ok" else 1].kwargs.get("callback_data") or buttons[0 if action == "ok" else 1].args[1]
    query = MagicMock()
    query.data = data
    query.answer = AsyncMock()
    query.edit_message_text = AsyncMock()
    query.from_user = SimpleNamespace(id=user_id)
    update = SimpleNamespace(callback_query=query)
    run(app.confirm_callback(update, ctx))
    return query


def test_message_confirm_then_save():
    _, msg, ctx = send_text("Tadi pagi gue beli kopi 18 ribu, terus makan siang 25k sama naik gojek 12 ribu")
    assert "3 transaksi" in last_text(msg)
    assert app.get_transactions(111, "2000-01-01", "2100-01-01") == []   # belum disimpan
    query = press(ctx, msg, "ok")
    saved_text = query.edit_message_text.call_args.args[0]
    assert "3 transaksi dicatat" in saved_text and "Rp55.000" in saved_text
    assert len(app.get_transactions(111, "2000-01-01", "2100-01-01")) == 3


def test_message_cancel_saves_nothing():
    _, msg, ctx = send_text("kopi 18k")
    query = press(ctx, msg, "no")
    assert "Dibatalkan" in query.edit_message_text.call_args.args[0]
    assert app.get_transactions(111, "2000-01-01", "2100-01-01") == []


def test_expired_button_and_double_click():
    _, msg, ctx = send_text("kopi 18k")
    press(ctx, msg, "ok")
    query = press(ctx, msg, "ok")                 # klik kedua
    assert "kedaluwarsa" in query.edit_message_text.call_args.args[0]
    assert len(app.get_transactions(111, "2000-01-01", "2100-01-01")) == 1   # tidak dobel


def test_auto_save_mode(monkeypatch):
    monkeypatch.setattr(app, "CONFIRM_BEFORE_SAVE", False)
    _, msg, _ = send_text("Makan siang 16 ribu")
    assert "1 transaksi dicatat" in last_text(msg)
    assert len(app.get_transactions(111, "2000-01-01", "2100-01-01")) == 1


def test_unclear_message_asks_clarification():
    _, msg, _ = send_text("Tadi beli sesuatu")
    assert "belum menemukan" in last_text(msg) or "nominal" in last_text(msg)
    assert app.get_transactions(111, "2000-01-01", "2100-01-01") == []


def test_message_too_long_rejected():
    _, msg, _ = send_text("a" * 1500)
    assert "terlalu panjang" in last_text(msg)


def test_users_do_not_see_each_others_data(monkeypatch):
    monkeypatch.setattr(app, "CONFIRM_BEFORE_SAVE", False)
    send_text("kopi 18k", user_id=1)
    update, msg = make_update(user_id=2)
    run(app.history(update, make_context()))
    assert "Belum ada transaksi" in last_text(msg)


def seed(monkeypatch, *texts, user_id=111):
    monkeypatch.setattr(app, "CONFIRM_BEFORE_SAVE", False)
    for t in texts:
        send_text(t, user_id=user_id)


def test_summary_command(monkeypatch):
    seed(monkeypatch, "kopi 18k, makan siang 25k, gojek 12k")
    update, msg = make_update()
    run(app.summary(update, make_context()))
    text = last_text(msg)
    assert "Rp55.000" in text and "Food & Beverage: Rp43.000" in text and "Transportation: Rp12.000" in text


def test_summary_empty():
    update, msg = make_update()
    run(app.summary(update, make_context()))
    assert "Belum ada pengeluaran hari ini" in last_text(msg)


def test_monthly_command_with_income(monkeypatch):
    seed(monkeypatch, "kopi 18k", "gaji 1 juta", "kemarin beli buku 50 ribu")
    update, msg = make_update()
    run(app.monthly(update, make_context()))
    text = last_text(msg)
    assert "2026-11" in text and "Total pengeluaran: Rp68.000" in text
    assert "Total pemasukan: Rp1.000.000" in text and "Saldo bersih: Rp932.000" in text
    assert "Education: Rp50.000 (73.5%)" in text


def test_monthly_other_month_and_bad_arg(monkeypatch):
    seed(monkeypatch, "kopi 18k")
    update, msg = make_update()
    run(app.monthly(update, make_context("2026-10")))
    assert "Belum ada pengeluaran" in last_text(msg)
    update, msg = make_update()
    run(app.monthly(update, make_context("november")))
    assert "Format bulan salah" in last_text(msg)


def test_history_command(monkeypatch):
    seed(monkeypatch, *[f"item{i} {i + 1}000" for i in range(12)])
    update, msg = make_update()
    run(app.history(update, make_context()))
    assert msg.reply_text.call_args.args[0].count("#") == 10
    update, msg = make_update()
    run(app.history(update, make_context("3")))
    assert msg.reply_text.call_args.args[0].count("#") == 3
    update, msg = make_update()
    run(app.history(update, make_context("abc")))
    assert "Contoh" in last_text(msg)


def test_setbudget_budget_and_alerts(monkeypatch):
    update, msg = make_update()
    run(app.budget(update, make_context()))
    assert "belum mengatur budget" in last_text(msg)

    update, msg = make_update()
    run(app.set_budget(update, make_context("100k")))
    assert "Rp100.000" in last_text(msg)
    for bad in ([], ["abc"], ["-5"], ["0"]):
        update, msg = make_update()
        run(app.set_budget(update, make_context(*bad)))
        assert "Contoh" in last_text(msg) or "valid" in last_text(msg)

    monkeypatch.setattr(app, "CONFIRM_BEFORE_SAVE", False)
    _, msg, _ = send_text("makan 50 ribu")
    assert "Peringatan" not in last_text(msg) and "terlampaui" not in last_text(msg)
    _, msg, _ = send_text("makan 35 ribu")           # 85%
    assert "mendekati batas" in last_text(msg)
    _, msg, _ = send_text("makan 30 ribu")           # 115%
    assert "terlampaui" in last_text(msg)

    update, msg = make_update()
    run(app.budget(update, make_context()))
    text = last_text(msg)
    assert "Terpakai: Rp115.000" in text and "Melebihi budget: Rp15.000" in text and "115.0%" in text


def test_delete_command(monkeypatch):
    seed(monkeypatch, "kopi 18k")
    tid = app.get_transactions(111, "2000-01-01", "2100-01-01")[0]["id"]
    update, msg = make_update()
    run(app.delete_transaction(update, make_context("999")))
    assert "tidak ditemukan" in last_text(msg)
    update, msg = make_update()
    run(app.delete_transaction(update, make_context("abc")))
    assert "tidak valid" in last_text(msg)
    update, msg = make_update()
    run(app.delete_transaction(update, make_context()))
    assert "Contoh" in last_text(msg)
    update, msg = make_update(user_id=222)                       # user lain tidak boleh hapus
    run(app.delete_transaction(update, make_context(str(tid))))
    assert "tidak ditemukan" in last_text(msg)
    update, msg = make_update()
    run(app.delete_transaction(update, make_context(str(tid))))
    assert "dihapus" in last_text(msg)


def test_edit_command_all_fields(monkeypatch):
    seed(monkeypatch, "kopi 18k")
    tid = str(app.get_transactions(111, "2000-01-01", "2100-01-01")[0]["id"])

    def edit(*args, user_id=111):
        update, msg = make_update(user_id=user_id)
        run(app.edit_transaction(update, make_context(*args)))
        return last_text(msg)

    assert "Rp30.000" in edit(tid, "amount", "30000")
    assert "Rp1.500.000" in edit(tid, "jumlah", "1,5", "juta")
    assert "Transportation" in edit(tid, "category", "transport")
    assert YESTERDAY in edit(tid, "date", "kemarin")
    assert "2026-11-01" in edit(tid, "tanggal", "2026-11-01")
    assert "Kopi susu" in edit(tid, "description", "Kopi", "susu")
    assert "(income)" in edit(tid, "type", "pemasukan")

    assert "tidak valid" in edit(tid, "amount", "abc")
    assert "tidak dikenal" in edit(tid, "category", "xyz")
    assert "tidak valid" in edit(tid, "date", "2030-01-01")
    assert "Tipe harus" in edit(tid, "type", "lain")
    assert "Kolom tidak dikenal" in edit(tid, "warna", "biru")
    assert "tidak ditemukan" in edit("9999", "amount", "100")
    assert "tidak ditemukan" in edit(tid, "amount", "100", user_id=222)
    assert "Cara pakai" in edit(tid)
    assert "ID transaksi tidak valid" in edit("x", "amount", "100")
    row = app.get_transaction(111, int(tid))
    assert row["amount"] == 1500000 and row["transaction_type"] == "income"


def test_export_command(monkeypatch):
    update, msg = make_update()
    run(app.export_excel(update, make_context()))
    assert "Tidak ada transaksi" in last_text(msg)

    seed(monkeypatch, "kopi 18k", "gojek 12k")
    update, msg = make_update()
    run(app.export_excel(update, make_context()))
    kwargs = msg.reply_document.call_args.kwargs
    assert kwargs["filename"] == "expense_report_2026-11.xlsx"
    ws = load_workbook(io.BytesIO(kwargs["document"].read()))["Transaksi"]
    assert ws.max_row == 3


def test_chart_command(monkeypatch):
    update, msg = make_update()
    run(app.expense_chart(update, make_context()))
    assert "Belum ada data" in last_text(msg)

    seed(monkeypatch, "kopi 18k", "gojek 12k")
    update, msg = make_update()
    run(app.expense_chart(update, make_context()))
    assert msg.reply_photo.call_args.kwargs["photo"].read()[:4] == b"\x89PNG"


def test_insights_local_fallback(monkeypatch):
    update, msg = make_update()
    run(app.financial_insights(update, make_context()))
    assert "Belum cukup data" in last_text(msg)

    seed(monkeypatch, "makan siang 60k", "gojek 12k", "buku 20k")
    update, msg = make_update()
    run(app.financial_insights(update, make_context()))
    text = all_text(msg)
    assert "Kategori terbesar: Food & Beverage" in text and "Saran" in text


def test_insights_ai_path(monkeypatch):
    seed(monkeypatch, "makan siang 60k")
    client = MagicMock()
    client.responses.create.return_value = SimpleNamespace(output_text="Analisis dari AI")
    monkeypatch.setattr(app, "OPENAI_API_KEY", "sk-test")
    monkeypatch.setattr(app, "_openai_client", client)
    update, msg = make_update()
    run(app.financial_insights(update, make_context()))
    assert "Analisis dari AI" in all_text(msg)


def test_send_long_splits_messages():
    msg = MagicMock()
    msg.reply_text = AsyncMock()
    run(app.send_long(msg, "\n".join(["baris"] * 2000)))
    assert msg.reply_text.call_count >= 2
    assert all(len(c.args[0]) <= 4096 for c in msg.reply_text.call_args_list)


# ---------------------------------------------------------------- wiring
def test_all_commands_registered(monkeypatch):
    registered = []

    class FakeBuilder:
        def token(self, t): return self
        def post_init(self, f): return self
        def build(self):
            return SimpleNamespace(
                add_handler=registered.append,
                add_error_handler=lambda f: None,
            )

    monkeypatch.setattr(app, "Application", SimpleNamespace(builder=lambda: FakeBuilder()))
    app.build_application("123:abc")
    names = {h.args[0] for h in registered if isinstance(h, app.CommandHandler)}
    assert names == {c for c, _ in app.BOT_COMMANDS} | {"start"}
    assert len(registered) == len(names) + 2   # + callback + message handler
    # setiap command di HELP_TEXT harus terdaftar
    for name in names - {"start"}:
        assert f"/{name}" in app.HELP_TEXT
