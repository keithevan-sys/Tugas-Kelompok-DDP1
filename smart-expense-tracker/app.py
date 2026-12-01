"""
Smart Expense Tracker Bot (Advanced)
====================================
Telegram bot pencatat keuangan.

Prinsip utama:
    AI hanya MEMAHAMI teks transaksi. Semua perhitungan uang, penyimpanan,
    validasi, dan laporan dikerjakan oleh Python + SQLite.

Kalau OPENAI_API_KEY kosong (atau API sedang error), bot memakai parser
lokal berbasis aturan sehingga semua fitur tetap berjalan.
"""

import asyncio
import calendar
import io
import logging
import os
import re
import sqlite3
import uuid
from contextlib import contextmanager
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Literal
from zoneinfo import ZoneInfo

from dotenv import load_dotenv
from pydantic import BaseModel, Field

import matplotlib

matplotlib.use("Agg")  # backend tanpa jendela, aman untuk server
import matplotlib.pyplot as plt
from matplotlib.ticker import FuncFormatter
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

from telegram import BotCommand, InlineKeyboardButton, InlineKeyboardMarkup, Update
from telegram.ext import (
    Application,
    CallbackQueryHandler,
    CommandHandler,
    ContextTypes,
    MessageHandler,
    filters,
)

# =====================================================================
# 1. KONFIGURASI
# =====================================================================

load_dotenv()

BASE_DIR = Path(__file__).resolve().parent
BOT_TOKEN = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
OPENAI_API_KEY = os.getenv("OPENAI_API_KEY", "").strip()
OPENAI_MODEL = os.getenv("OPENAI_MODEL", "gpt-4o-mini")
DB_NAME = os.getenv("DB_PATH", str(BASE_DIR / "expenses.db"))
# true  -> bot minta konfirmasi (tombol Simpan/Batal) sebelum menyimpan
# false -> langsung simpan
CONFIRM_BEFORE_SAVE = os.getenv("CONFIRM_BEFORE_SAVE", "true").strip().lower() == "true"

TIMEZONE = ZoneInfo("Asia/Jakarta")
MAX_AMOUNT = 1_000_000_000
MAX_MESSAGE_LENGTH = 1000

logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    level=logging.INFO,
)
logger = logging.getLogger(__name__)


def today_wib() -> date:
    """Tanggal hari ini menurut WIB."""
    return datetime.now(TIMEZONE).date()


def current_month() -> str:
    return today_wib().strftime("%Y-%m")


def valid_month(text: str) -> bool:
    return bool(re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", text))


def month_range(month: str):
    """'2026-11' -> ('2026-11-01', '2026-11-30')"""
    year, mon = (int(x) for x in month.split("-"))
    last_day = calendar.monthrange(year, mon)[1]
    return f"{month}-01", f"{month}-{last_day:02d}"


def rupiah(amount) -> str:
    """18000 -> 'Rp18.000'"""
    return f"Rp{int(amount):,}".replace(",", ".")


# =====================================================================
# 2. STRUKTUR DATA (Pydantic)
# =====================================================================

CATEGORIES = [
    "Food & Beverage",
    "Transportation",
    "Education",
    "Shopping",
    "Entertainment",
    "Personal Care",
    "Health",
    "Bills",
    "Others",
]


class ParsedTransaction(BaseModel):
    description: str = Field(description="Short description of the transaction")
    amount_idr: int = Field(description="Transaction amount in Indonesian Rupiah")
    category: Literal[
        "Food & Beverage",
        "Transportation",
        "Education",
        "Shopping",
        "Entertainment",
        "Personal Care",
        "Health",
        "Bills",
        "Others",
    ]
    transaction_type: Literal["expense", "income"]
    transaction_date: str = Field(description="Transaction date in YYYY-MM-DD format")


class ExpenseExtraction(BaseModel):
    transactions: list[ParsedTransaction]
    clarification: str = Field(
        description="Question to ask when the transaction is unclear. Empty if clear."
    )


# =====================================================================
# 3. DATABASE (SQLite)
# =====================================================================


@contextmanager
def db():
    """Buka koneksi, commit otomatis, selalu ditutup."""
    conn = sqlite3.connect(DB_NAME)
    conn.row_factory = sqlite3.Row
    try:
        yield conn
        conn.commit()
    finally:
        conn.close()


def initialize_database():
    with db() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS transactions (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id TEXT NOT NULL,
                description TEXT NOT NULL,
                amount INTEGER NOT NULL,
                category TEXT NOT NULL,
                transaction_type TEXT NOT NULL,
                transaction_date TEXT NOT NULL,
                created_at TEXT NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_tx_user_date
            ON transactions (user_id, transaction_date)
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS budgets (
                user_id TEXT NOT NULL,
                month TEXT NOT NULL,
                amount INTEGER NOT NULL,
                PRIMARY KEY (user_id, month)
            )
            """
        )


def add_transaction(user_id, tx: ParsedTransaction) -> int:
    with db() as conn:
        cursor = conn.execute(
            """
            INSERT INTO transactions
                (user_id, description, amount, category,
                 transaction_type, transaction_date, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (
                str(user_id),
                tx.description.strip(),
                tx.amount_idr,
                tx.category,
                tx.transaction_type,
                tx.transaction_date,
                datetime.now(TIMEZONE).isoformat(),
            ),
        )
        return cursor.lastrowid


def get_transaction(user_id, transaction_id):
    with db() as conn:
        return conn.execute(
            "SELECT * FROM transactions WHERE id = ? AND user_id = ?",
            (transaction_id, str(user_id)),
        ).fetchone()


# field yang boleh diedit -> kolom database (whitelist, aman dari SQL injection)
EDITABLE_COLUMNS = {
    "amount": "amount",
    "description": "description",
    "category": "category",
    "type": "transaction_type",
    "date": "transaction_date",
}


def update_transaction(user_id, transaction_id, field, value) -> bool:
    column = EDITABLE_COLUMNS[field]
    with db() as conn:
        cursor = conn.execute(
            f"UPDATE transactions SET {column} = ? WHERE id = ? AND user_id = ?",
            (value, transaction_id, str(user_id)),
        )
        return cursor.rowcount > 0


def delete_transaction_db(user_id, transaction_id) -> bool:
    with db() as conn:
        cursor = conn.execute(
            "DELETE FROM transactions WHERE id = ? AND user_id = ?",
            (transaction_id, str(user_id)),
        )
        return cursor.rowcount > 0


def get_transactions(user_id, start_date, end_date, limit=None):
    sql = """
        SELECT * FROM transactions
        WHERE user_id = ? AND transaction_date BETWEEN ? AND ?
        ORDER BY transaction_date DESC, id DESC
    """
    params = [str(user_id), start_date, end_date]
    if limit:
        sql += " LIMIT ?"
        params.append(limit)
    with db() as conn:
        return conn.execute(sql, params).fetchall()


def get_total(user_id, start_date, end_date, transaction_type="expense") -> int:
    with db() as conn:
        row = conn.execute(
            """
            SELECT SUM(amount) FROM transactions
            WHERE user_id = ? AND transaction_type = ?
              AND transaction_date BETWEEN ? AND ?
            """,
            (str(user_id), transaction_type, start_date, end_date),
        ).fetchone()
    return row[0] or 0


def get_total_expense(user_id, start_date, end_date) -> int:
    return get_total(user_id, start_date, end_date, "expense")


def get_category_summary(user_id, start_date, end_date):
    with db() as conn:
        return conn.execute(
            """
            SELECT category, SUM(amount) AS total
            FROM transactions
            WHERE user_id = ? AND transaction_type = 'expense'
              AND transaction_date BETWEEN ? AND ?
            GROUP BY category
            ORDER BY total DESC
            """,
            (str(user_id), start_date, end_date),
        ).fetchall()


def get_daily_totals(user_id, start_date, end_date):
    with db() as conn:
        return conn.execute(
            """
            SELECT transaction_date AS day, SUM(amount) AS total
            FROM transactions
            WHERE user_id = ? AND transaction_type = 'expense'
              AND transaction_date BETWEEN ? AND ?
            GROUP BY transaction_date
            ORDER BY transaction_date
            """,
            (str(user_id), start_date, end_date),
        ).fetchall()


def set_budget_db(user_id, month, amount):
    with db() as conn:
        conn.execute(
            """
            INSERT INTO budgets (user_id, month, amount) VALUES (?, ?, ?)
            ON CONFLICT(user_id, month) DO UPDATE SET amount = excluded.amount
            """,
            (str(user_id), month, amount),
        )


def get_budget(user_id, month):
    """
    Budget untuk bulan tertentu. Kalau bulan itu belum diatur, pakai budget
    terakhir dari bulan sebelumnya (supaya tidak perlu set ulang tiap bulan).
    Return (amount, month_sumber) atau None.
    """
    with db() as conn:
        row = conn.execute(
            """
            SELECT amount, month FROM budgets
            WHERE user_id = ? AND month <= ?
            ORDER BY month DESC LIMIT 1
            """,
            (str(user_id), month),
        ).fetchone()
    return (row["amount"], row["month"]) if row else None


# =====================================================================
# 4. PARSER NOMINAL, TANGGAL, KATEGORI (dipakai parser lokal & /edit)
# =====================================================================

AMOUNT_RE = re.compile(
    r"(?P<num>\d+(?:[.,]\d+)?)\s*(?P<unit>juta|jt|ribu|rb|k)\b"
    r"|(?P<plain>\d{1,3}(?:[.,]\d{3})+|\d{4,})",
    re.IGNORECASE,
)
UNIT_MULTIPLIER = {"juta": 1_000_000, "jt": 1_000_000, "ribu": 1_000, "rb": 1_000, "k": 1_000}


def amount_from_match(match) -> int:
    if match.group("plain"):
        return int(re.sub(r"[.,]", "", match.group("plain")))
    number = float(match.group("num").replace(",", "."))
    return int(round(number * UNIT_MULTIPLIER[match.group("unit").lower()]))


def parse_amount_text(text: str):
    """'1jt' / '500k' / '1.000.000' / '25 ribu' / '25000' -> int, atau None."""
    text = text.strip().lower()
    text = re.sub(r"^rp\.?\s*", "", text)
    match = AMOUNT_RE.fullmatch(text)
    if match:
        return amount_from_match(match)
    if text.isdigit():
        return int(text)
    return None


def detect_date_offset(text: str):
    """Kembalikan selisih hari (0 = hari ini, -1 = kemarin) atau None."""
    t = text.lower()
    if re.search(r"kemarin lusa", t):
        return -2
    found = re.search(r"\b(\d+) hari (?:yang )?lalu\b", t)
    if found:
        return -int(found.group(1))
    if re.search(r"\b(kemarin|kemaren|semalam)\b", t):
        return -1
    if re.search(r"\b(hari ini|tadi|barusan|sekarang|pagi ini|siang ini|malam ini)\b", t):
        return 0
    return None


def parse_date_text(text: str):
    """'2026-11-20' / 'kemarin' / 'hari ini' -> date, atau None."""
    text = text.strip().lower()
    try:
        return datetime.strptime(text, "%Y-%m-%d").date()
    except ValueError:
        pass
    offset = detect_date_offset(text)
    if offset is not None:
        return today_wib() + timedelta(days=offset)
    return None


CATEGORY_ALIASES = {
    "Food & Beverage": ["food & beverage", "food", "makanan", "makan", "fnb", "f&b", "minuman"],
    "Transportation": ["transportation", "transport", "transportasi"],
    "Education": ["education", "edukasi", "pendidikan"],
    "Shopping": ["shopping", "belanja"],
    "Entertainment": ["entertainment", "hiburan"],
    "Personal Care": ["personal care", "perawatan"],
    "Health": ["health", "kesehatan"],
    "Bills": ["bills", "tagihan"],
    "Others": ["others", "other", "lainnya", "lain"],
}


def resolve_category(text: str):
    text = text.strip().lower()
    for name, aliases in CATEGORY_ALIASES.items():
        if text == name.lower() or text in aliases:
            return name
    return None


# Kata kunci untuk kategori otomatis (parser lokal)
CATEGORY_KEYWORDS = [
    ("Food & Beverage", [
        "makan", "minum", "kopi", "nasi", "ayam", "bakso", "mie", "mi", "sate", "snack",
        "jajan", "roti", "teh", "boba", "warteg", "resto", "restoran", "kantin", "sarapan",
        "gorengan", "es", "pizza", "burger", "cafe", "kafe", "geprek", "seblak", "martabak",
        "air mineral", "galon", "lauk", "sayur", "buah", "susu", "bubur", "soto", "kebab",
    ]),
    ("Health", ["obat", "dokter", "apotek", "vitamin", "rumah sakit", "klinik", "masker", "rs"]),
    ("Bills", [
        "listrik", "token", "wifi", "internet", "pulsa", "kos", "kost", "sewa", "air", "pdam",
        "cicilan", "paket data", "tagihan", "bpjs", "langganan",
    ]),
    ("Transportation", [
        "bensin", "gojek", "grab", "ojek", "ojol", "parkir", "tol", "bus", "kereta", "krl",
        "transjakarta", "mrt", "lrt", "angkot", "taksi", "pertamax", "pertalite", "maxim",
        "travel", "ongkos", "tiket kereta", "tiket pesawat",
    ]),
    ("Education", [
        "buku", "kuliah", "ukt", "spp", "kursus", "fotokopi", "fotocopy", "print", "alat tulis",
        "pulpen", "kelas", "seminar", "les", "modul", "skripsi",
    ]),
    ("Personal Care", [
        "potong rambut", "cukur", "barbershop", "salon", "skincare", "sabun", "shampo",
        "sampo", "parfum", "laundry", "lotion", "pasta gigi",
    ]),
    ("Entertainment", [
        "nonton", "bioskop", "game", "netflix", "spotify", "konser", "topup", "top up",
        "karaoke", "youtube", "steam", "mabar", "hiburan",
    ]),
    ("Shopping", [
        "baju", "sepatu", "kaos", "celana", "tas", "belanja", "shopee", "tokopedia", "lazada",
        "hoodie", "jaket", "kemeja", "topi",
    ]),
]

INCOME_RE = re.compile(
    r"\b(gaji|freelance|dapat|dapet|dapetin|terima|diterima|bonus|uang saku|dikasih|"
    r"dikirimin|dikirim|transfer masuk|pemasukan|thr|honor|insentif)\b",
    re.IGNORECASE,
)
PLANNED_RE = re.compile(
    r"\b(mau|ingin|pengen|rencana|rencananya|nanti|besok|akan|bakal)\b", re.IGNORECASE
)


def guess_category(text: str) -> str:
    t = text.lower()
    for category, keywords in CATEGORY_KEYWORDS:
        for keyword in keywords:
            if re.search(rf"\b{re.escape(keyword)}\b", t):
                return category
    return "Others"


# =====================================================================
# 5. PARSER TRANSAKSI: AI (OpenAI) + PARSER LOKAL (cadangan)
# =====================================================================

_openai_client = None


def get_openai_client():
    """Buat client OpenAI sekali saja. None kalau key/paket tidak tersedia."""
    global _openai_client
    if not OPENAI_API_KEY:
        return None
    if _openai_client is None:
        try:
            from openai import OpenAI

            _openai_client = OpenAI(api_key=OPENAI_API_KEY)
        except ImportError:
            logger.warning("Paket openai belum terpasang; memakai parser lokal.")
            return None
    return _openai_client


def parse_transaction_with_ai(user_message: str) -> ExpenseExtraction:
    client = get_openai_client()
    if client is None:
        raise RuntimeError("OpenAI client tidak tersedia")

    today = today_wib()
    system_prompt = f"""\
You are an AI financial transaction parser.
Extract financial transactions from Indonesian natural language.

Today's date is {today}. Timezone: Asia/Jakarta.

RULES:
1. Extract all explicitly mentioned transactions.
2. Understand Indonesian slang and informal language.
3. Convert Indonesian currency expressions into integer IDR.
   Examples: 16 ribu = 16000, 25k = 25000, 1,5 juta = 1500000, 2 jt = 2000000
4. Determine the correct category.
5. Determine whether the transaction is income or expense.
6. Resolve relative dates: kemarin = yesterday, hari ini = today,
   tadi pagi = today unless another date is specified.
7. If the user mentions multiple transactions, extract each one separately.
8. Do not invent an amount or transaction.
9. Only extract completed transactions. Do not record planned or hypothetical ones.
10. If the amount or transaction is unclear, return no transactions and ask
    for clarification (in Indonesian).
11. Use Others if the category does not fit.
12. Return transaction_date in YYYY-MM-DD format.
"""
    response = client.responses.parse(
        model=OPENAI_MODEL,
        input=[
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_message},
        ],
        text_format=ExpenseExtraction,
    )
    result = response.output_parsed
    if result is None:
        raise ValueError("AI tidak mengembalikan data terstruktur.")
    return result


SPLIT_RE = re.compile(
    r"\s*(?:[;\n]|,(?!\d)|(?<!\d),|\b(?:sama|terus|trus|lalu|kemudian|dan|plus|abis itu|habis itu)\b)\s*",
    re.IGNORECASE,
)
FILLER_PHRASES = re.compile(
    r"tadi (?:pagi|siang|sore|malam)|kemarin lusa|\b(?:kemarin|kemaren|semalam)\b|hari ini|"
    r"(?:pagi|siang|sore|malam) ini|\bbarusan\b|\btadi\b|\d+ hari (?:yang )?lalu|\brp\.?|\brupiah\b",
    re.IGNORECASE,
)
FILLER_WORDS = {
    "gue", "gua", "gw", "aku", "saya", "aja", "nih", "dong", "sih", "habis", "abis", "buat",
    "untuk", "di", "ke", "itu", "tuh", "lagi", "udah", "sudah", "telah", "beli", "naik",
    "dapat", "dapet", "dapetin", "terima", "diterima", "tadi",
}


def clean_description(text: str) -> str:
    text = FILLER_PHRASES.sub(" ", text)
    text = re.sub(r"[^\w\s&/-]", " ", text)
    words = [w for w in text.split() if w.lower() not in FILLER_WORDS]
    description = " ".join(words).strip()
    return (description[:1].upper() + description[1:])[:100]


def local_parse(message: str) -> ExpenseExtraction:
    """Parser berbasis aturan (tanpa AI). Dipakai kalau OpenAI tidak tersedia."""
    transactions = []
    notes = []
    current_offset = 0
    prefix = ""

    for raw in SPLIT_RE.split(message):
        segment = (raw or "").strip()
        if not segment:
            continue
        segment = f"{prefix} {segment}".strip()
        prefix = ""

        matches = list(AMOUNT_RE.finditer(segment))
        if not matches:
            prefix = segment  # mungkin deskripsi untuk segmen berikutnya
            continue

        # Satu segmen bisa memuat beberapa nominal: potong di akhir tiap nominal.
        pieces, start = [], 0
        for index, match in enumerate(matches):
            end = len(segment) if index == len(matches) - 1 else match.end()
            pieces.append((segment[start:end], match))
            start = match.end()

        for piece, match in pieces:
            offset = detect_date_offset(piece)
            if offset is not None:
                current_offset = offset

            if PLANNED_RE.search(piece):
                notes.append(f'"{piece.strip()}" terdengar seperti rencana, jadi tidak dicatat.')
                continue

            amount = amount_from_match(match)
            local_match = AMOUNT_RE.search(piece)
            before = piece[: local_match.start()] if local_match else piece
            after = piece[local_match.end():] if local_match else ""
            description = clean_description(f"{before} {after}")
            if not description:
                notes.append(f"Untuk apa nominal {rupiah(amount)}? Tulis keterangannya ya.")
                continue

            is_income = bool(INCOME_RE.search(piece))
            transactions.append(
                ParsedTransaction(
                    description=description,
                    amount_idr=amount,
                    category="Others" if is_income else guess_category(piece),
                    transaction_type="income" if is_income else "expense",
                    transaction_date=(today_wib() + timedelta(days=current_offset)).isoformat(),
                )
            )

    if prefix and transactions:
        notes.append(f'Bagian "{prefix}" tidak punya nominal, jadi tidak dicatat.')

    if not transactions and not notes:
        notes.append(
            "Aku belum menemukan transaksi yang jelas. Tulis keterangan dan nominalnya, "
            'contoh: "makan siang 25 ribu".'
        )
    return ExpenseExtraction(transactions=transactions, clarification=" ".join(notes))


def parse_transaction(user_message: str):
    """Coba AI dulu; kalau tidak ada/gagal pakai parser lokal. Return (hasil, sumber)."""
    if get_openai_client() is not None:
        try:
            return parse_transaction_with_ai(user_message), "ai"
        except Exception:
            logger.exception("AI parser gagal, beralih ke parser lokal")
    return local_parse(user_message), "local"


# =====================================================================
# 6. VALIDASI (Python menjaga AI tetap jujur)
# =====================================================================


def validate_transaction(tx: ParsedTransaction):
    """Return (True, '') bila valid, atau (False, alasan)."""
    if tx.amount_idr <= 0:
        return False, "nominal harus lebih dari 0"
    if tx.amount_idr > MAX_AMOUNT:
        return False, f"nominal melebihi batas {rupiah(MAX_AMOUNT)}"
    if tx.category not in CATEGORIES:
        return False, "kategori tidak dikenal"
    if tx.transaction_type not in ("expense", "income"):
        return False, "tipe transaksi tidak dikenal"
    if not tx.description.strip():
        return False, "deskripsi kosong"
    try:
        tx_date = datetime.strptime(tx.transaction_date, "%Y-%m-%d").date()
    except ValueError:
        return False, "format tanggal salah"
    if tx_date > today_wib():
        return False, "tanggal di masa depan"
    return True, ""


# =====================================================================
# 7. LAPORAN, BUDGET, INSIGHT
# =====================================================================


def budget_status(user_id):
    month = current_month()
    budget = get_budget(user_id, month)
    if budget is None:
        return None
    amount, source_month = budget
    start, end = month_range(month)
    spent = get_total_expense(user_id, start, end)
    return {
        "budget": amount,
        "spent": spent,
        "remaining": amount - spent,
        "percentage": spent / amount * 100,
        "carried_over": source_month != month,
    }


def budget_alert_text(status) -> str:
    if status is None:
        return ""
    if status["percentage"] >= 100:
        return "🚨 Budget bulan ini sudah terlampaui!"
    if status["percentage"] >= 80:
        return "⚠️ Peringatan: pengeluaran sudah mendekati batas budget bulan ini."
    return ""


def local_insights(total, categories, status) -> str:
    """Insight sederhana tanpa AI (cadangan)."""
    if not categories or total <= 0:
        return "Belum cukup data untuk dianalisis."
    top = categories[0]
    share = top["total"] / total * 100
    lines = [
        f"Kategori terbesar: {top['category']} ({rupiah(top['total'])}, {share:.1f}% dari total).",
        "",
        "Distribusi pengeluaran:",
    ]
    for item in categories[:5]:
        lines.append(f"- {item['category']}: {item['total'] / total * 100:.1f}%")
    lines.append("")
    if share >= 50:
        lines.append(f"Pola: lebih dari separuh pengeluaranmu terkonsentrasi di {top['category']}.")
    elif len(categories) >= 3:
        lines.append("Pola: pengeluaranmu cukup tersebar di beberapa kategori.")
    if status:
        lines.append(f"Budget terpakai {status['percentage']:.1f}% ({rupiah(status['remaining'])} tersisa).")
    lines += [
        "",
        "Saran:",
        f"1. Tetapkan batas khusus untuk kategori {top['category']}.",
        "2. Catat semua transaksi kecil; jumlahnya sering lebih besar dari perkiraan.",
        "3. Gunakan /setbudget agar ada peringatan sebelum pengeluaran melewati batas.",
        "",
        "(Catatan: analisis ini hanya berdasarkan data bulan berjalan.)",
    ]
    return "\n".join(lines)


def ai_insights(total, categories) -> str:
    client = get_openai_client()
    if client is None:
        raise RuntimeError("OpenAI client tidak tersedia")
    category_data = [
        {
            "category": c["category"],
            "amount": c["total"],
            "percentage": round(c["total"] / total * 100, 2) if total else 0,
        }
        for c in categories
    ]
    prompt = f"""\
You are a personal finance analysis assistant.
Analyze the following monthly expense data.

Total expense: {rupiah(total)}
Category breakdown: {category_data}

Instructions:
1. Identify the largest spending category.
2. Explain the spending distribution.
3. Identify notable spending patterns only if supported by data.
4. Give three practical budgeting suggestions.
5. Do not invent missing financial information.
6. Do not claim to know trends across multiple months; only one month is given.
7. Use Indonesian language.
8. Keep the response concise and easy to understand.
"""
    response = client.responses.create(model=OPENAI_MODEL, input=prompt)
    return response.output_text


# =====================================================================
# 8. EXPORT EXCEL & GRAFIK
# =====================================================================


def build_excel(transactions, month: str) -> io.BytesIO:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Transaksi"

    headers = ["ID", "Tanggal", "Deskripsi", "Kategori", "Tipe", "Jumlah (IDR)"]
    sheet.append(headers)
    header_fill = PatternFill("solid", fgColor="1F4E78")
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")

    expense_total = income_total = 0
    category_totals = {}
    for item in transactions:
        sheet.append([
            item["id"], item["transaction_date"], item["description"],
            item["category"], item["transaction_type"], item["amount"],
        ])
        if item["transaction_type"] == "expense":
            expense_total += item["amount"]
            category_totals[item["category"]] = category_totals.get(item["category"], 0) + item["amount"]
        else:
            income_total += item["amount"]

    for row in sheet.iter_rows(min_row=2, min_col=6, max_col=6):
        row[0].number_format = "#,##0"
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions

    summary = workbook.create_sheet("Ringkasan")
    summary.append([f"Ringkasan {month}"])
    summary["A1"].font = Font(bold=True, size=14)
    summary.append([])
    summary.append(["Total pengeluaran", expense_total])
    summary.append(["Total pemasukan", income_total])
    summary.append(["Saldo bersih", income_total - expense_total])
    summary.append([])
    summary.append(["Kategori", "Total", "Persentase"])
    for cell in summary[7]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
    for category, total in sorted(category_totals.items(), key=lambda kv: -kv[1]):
        summary.append([category, total, round(total / expense_total * 100, 1) if expense_total else 0])
    for row in summary.iter_rows(min_row=3, max_row=summary.max_row, min_col=2, max_col=2):
        row[0].number_format = "#,##0"

    for ws in (sheet, summary):
        for column in ws.columns:
            longest = max(len(str(c.value or "")) for c in column)
            ws.column_dimensions[column[0].column_letter].width = min(longest + 3, 45)

    output = io.BytesIO()
    workbook.save(output)
    output.seek(0)
    return output


def build_chart(categories, daily, month: str) -> io.BytesIO:
    fig, (ax_pie, ax_bar) = plt.subplots(
        1, 2, figsize=(13, 6), gridspec_kw={"width_ratios": [1, 1.3]}
    )

    ax_pie.pie(
        [c["total"] for c in categories],
        labels=[c["category"] for c in categories],
        autopct="%1.1f%%",
        startangle=90,
    )
    ax_pie.set_title("Pengeluaran per kategori")

    ax_bar.bar([d["day"][-2:] for d in daily], [d["total"] for d in daily], color="#2E75B6")
    ax_bar.set_title("Pengeluaran per hari")
    ax_bar.set_xlabel("Tanggal")
    ax_bar.yaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{int(v):,}".replace(",", ".")))

    fig.suptitle(f"Laporan pengeluaran {month}", fontsize=14)
    fig.tight_layout()

    buffer = io.BytesIO()
    fig.savefig(buffer, format="png", dpi=130)
    plt.close(fig)
    buffer.seek(0)
    return buffer


# =====================================================================
# 9. HELPER TELEGRAM
# =====================================================================


async def send_long(message, text: str, **kwargs):
    """Telegram membatasi 4096 karakter per pesan; pecah di batas baris."""
    limit = 4000
    while len(text) > limit:
        cut = text.rfind("\n", 0, limit)
        cut = cut if cut > 0 else limit
        await message.reply_text(text[:cut])
        text = text[cut:].lstrip("\n")
    await message.reply_text(text, **kwargs)


def format_transaction_line(tx, with_id=None) -> str:
    kind = "pengeluaran" if tx["type"] == "expense" else "pemasukan"
    prefix = f"#{with_id} " if with_id else ""
    date_note = "" if tx["date"] == today_wib().isoformat() else f" [{tx['date']}]"
    return f"{prefix}{tx['description']} | {tx['category']} | {rupiah(tx['amount'])} ({kind}){date_note}"


def tx_to_dict(tx: ParsedTransaction) -> dict:
    return {
        "description": tx.description.strip(),
        "amount": tx.amount_idr,
        "category": tx.category,
        "type": tx.transaction_type,
        "date": tx.transaction_date,
    }


def save_transactions(user_id, transactions):
    saved = []
    for tx in transactions:
        item = tx_to_dict(tx)
        item["id"] = add_transaction(user_id, tx)
        saved.append(item)
    return saved


def build_saved_message(user_id, saved) -> str:
    lines = [f"✅ {len(saved)} transaksi dicatat:", ""]
    for item in saved:
        lines.append(format_transaction_line(item, with_id=item["id"]))
    expense = sum(i["amount"] for i in saved if i["type"] == "expense")
    income = sum(i["amount"] for i in saved if i["type"] == "income")
    lines.append("")
    if expense:
        lines.append(f"Total pengeluaran: {rupiah(expense)}")
    if income:
        lines.append(f"Total pemasukan: {rupiah(income)}")

    this_month = current_month()
    if any(i["type"] == "expense" and i["date"].startswith(this_month) for i in saved):
        alert = budget_alert_text(budget_status(user_id))
        if alert:
            lines += ["", alert]
    lines += ["", "Salah catat? Pakai /edit ID atau /delete ID."]
    return "\n".join(lines)


HELP_TEXT = """\
Selamat datang di Smart Expense Tracker! 💸
Catat pengeluaran cukup dengan chat biasa.

Contoh:
- Makan siang 16 ribu
- Tadi pagi beli kopi 18k, terus naik gojek 12 ribu
- Kemarin beli bensin 30k
- Dapat uang freelance 500 ribu

Perintah:
/summary - pengeluaran hari ini
/monthly [YYYY-MM] - laporan bulanan
/history [jumlah] - riwayat transaksi terbaru
/setbudget 1000000 - atur budget bulan ini (bisa 1jt / 500k)
/budget - cek pemakaian budget
/edit ID kolom nilai - ubah transaksi
   kolom: amount, category, description, date, type
   contoh: /edit 5 amount 30000
/delete ID - hapus transaksi
/export [YYYY-MM] - laporan Excel
/chart [YYYY-MM] - grafik pengeluaran
/insights - analisis keuangan
/help - tampilkan bantuan\
"""


# =====================================================================
# 10. COMMAND HANDLERS
# =====================================================================


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.effective_message.reply_text(HELP_TEXT)


async def help_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.effective_message.reply_text(HELP_TEXT)


async def summary(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    today = today_wib().isoformat()
    total = get_total_expense(user_id, today, today)
    income = get_total(user_id, today, today, "income")
    categories = get_category_summary(user_id, today, today)

    lines = ["RINGKASAN HARI INI", f"Tanggal: {today}", "", f"Total pengeluaran: {rupiah(total)}"]
    if income:
        lines.append(f"Total pemasukan: {rupiah(income)}")
    lines.append("")
    if not categories:
        lines.append("Belum ada pengeluaran hari ini.")
    else:
        lines.append("Per kategori:")
        for item in categories:
            lines.append(f"- {item['category']}: {rupiah(item['total'])}")
    await update.effective_message.reply_text("\n".join(lines))


def month_from_args(context):
    """Ambil argumen bulan opsional. Return (month, error)."""
    if not context.args:
        return current_month(), None
    if valid_month(context.args[0]):
        return context.args[0], None
    return None, "Format bulan salah. Gunakan YYYY-MM, contoh: 2026-11"


async def monthly(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    month, error = month_from_args(context)
    if error:
        await update.effective_message.reply_text(error)
        return
    start_date, end_date = month_range(month)
    total = get_total_expense(user_id, start_date, end_date)
    income = get_total(user_id, start_date, end_date, "income")
    categories = get_category_summary(user_id, start_date, end_date)

    lines = [
        "LAPORAN BULANAN",
        f"Bulan: {month}",
        "",
        f"Total pengeluaran: {rupiah(total)}",
        f"Total pemasukan: {rupiah(income)}",
        f"Saldo bersih: {rupiah(income - total) if income >= total else '-' + rupiah(total - income)}",
        "",
    ]
    if not categories:
        lines.append("Belum ada pengeluaran bulan ini.")
    else:
        lines.append("Per kategori:")
        for item in categories:
            pct = item["total"] / total * 100 if total else 0
            lines.append(f"- {item['category']}: {rupiah(item['total'])} ({pct:.1f}%)")
    await update.effective_message.reply_text("\n".join(lines))


async def history(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    limit = 10
    if context.args:
        try:
            limit = max(1, min(int(context.args[0]), 30))
        except ValueError:
            await update.effective_message.reply_text("Contoh: /history 15 (maksimal 30)")
            return
    rows = get_transactions(user_id, "2000-01-01", today_wib().isoformat(), limit=limit)
    if not rows:
        await update.effective_message.reply_text("Belum ada transaksi.")
        return

    lines = [f"{len(rows)} TRANSAKSI TERBARU", ""]
    for row in rows:
        kind = "pengeluaran" if row["transaction_type"] == "expense" else "pemasukan"
        lines.append(
            f"#{row['id']} | {row['transaction_date']} | {row['description']} | "
            f"{row['category']} | {rupiah(row['amount'])} ({kind})"
        )
    await send_long(update.effective_message, "\n".join(lines))


async def set_budget(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    if not context.args:
        await update.effective_message.reply_text("Contoh: /setbudget 1000000 (atau 1jt, 500k)")
        return
    amount = parse_amount_text(" ".join(context.args))
    if amount is None or amount <= 0 or amount > MAX_AMOUNT:
        await update.effective_message.reply_text("Masukkan nominal yang valid, contoh: /setbudget 1500000")
        return
    set_budget_db(user_id, current_month(), amount)
    await update.effective_message.reply_text(
        f"Budget bulan {current_month()} diatur ke {rupiah(amount)}."
    )


async def budget(update: Update, context: ContextTypes.DEFAULT_TYPE):
    status = budget_status(update.effective_user.id)
    if status is None:
        await update.effective_message.reply_text(
            "Kamu belum mengatur budget.\nGunakan /setbudget 1000000"
        )
        return
    lines = [
        "BUDGET BULAN INI",
        "",
        f"Budget: {rupiah(status['budget'])}",
        f"Terpakai: {rupiah(status['spent'])}",
    ]
    if status["remaining"] >= 0:
        lines.append(f"Sisa: {rupiah(status['remaining'])}")
    else:
        lines.append(f"Melebihi budget: {rupiah(-status['remaining'])}")
    lines.append(f"Pemakaian: {status['percentage']:.1f}%")
    if status["carried_over"]:
        lines.append("(Memakai budget bulan sebelumnya. Ubah dengan /setbudget.)")
    alert = budget_alert_text(status)
    if alert:
        lines += ["", alert]
    await update.effective_message.reply_text("\n".join(lines))


async def delete_transaction(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    if not context.args:
        await update.effective_message.reply_text("Contoh: /delete 5")
        return
    try:
        transaction_id = int(context.args[0].lstrip("#"))
    except ValueError:
        await update.effective_message.reply_text("ID transaksi tidak valid.")
        return
    if delete_transaction_db(user_id, transaction_id):
        await update.effective_message.reply_text(f"Transaksi #{transaction_id} dihapus.")
    else:
        await update.effective_message.reply_text("Transaksi tidak ditemukan.")


FIELD_ALIASES = {
    "amount": "amount", "jumlah": "amount", "nominal": "amount",
    "category": "category", "kategori": "category",
    "description": "description", "deskripsi": "description", "ket": "description",
    "date": "date", "tanggal": "date",
    "type": "type", "tipe": "type",
}


async def edit_transaction(update: Update, context: ContextTypes.DEFAULT_TYPE):
    message = update.effective_message
    user_id = update.effective_user.id
    usage = (
        "Cara pakai: /edit ID kolom nilai\n"
        "Kolom: amount, category, description, date, type\n"
        "Contoh:\n/edit 5 amount 30000\n/edit 5 category transport\n"
        "/edit 5 date kemarin\n/edit 5 description Kopi susu"
    )
    if len(context.args) < 3:
        await message.reply_text(usage)
        return
    try:
        transaction_id = int(context.args[0].lstrip("#"))
    except ValueError:
        await message.reply_text("ID transaksi tidak valid.\n\n" + usage)
        return
    field = FIELD_ALIASES.get(context.args[1].lower())
    if field is None:
        await message.reply_text("Kolom tidak dikenal.\n\n" + usage)
        return
    raw_value = " ".join(context.args[2:]).strip()

    if get_transaction(user_id, transaction_id) is None:
        await message.reply_text("Transaksi tidak ditemukan.")
        return

    if field == "amount":
        value = parse_amount_text(raw_value)
        if value is None or value <= 0 or value > MAX_AMOUNT:
            await message.reply_text("Nominal tidak valid. Contoh: /edit 5 amount 30000")
            return
    elif field == "category":
        value = resolve_category(raw_value)
        if value is None:
            await message.reply_text("Kategori tidak dikenal. Pilihan:\n" + "\n".join(f"- {c}" for c in CATEGORIES))
            return
    elif field == "type":
        mapping = {"expense": "expense", "pengeluaran": "expense", "income": "income", "pemasukan": "income"}
        value = mapping.get(raw_value.lower())
        if value is None:
            await message.reply_text("Tipe harus expense/pengeluaran atau income/pemasukan.")
            return
    elif field == "date":
        parsed = parse_date_text(raw_value)
        if parsed is None or parsed > today_wib():
            await message.reply_text("Tanggal tidak valid (format YYYY-MM-DD, atau 'kemarin'), dan tidak boleh di masa depan.")
            return
        value = parsed.isoformat()
    else:  # description
        value = raw_value[:100]
        if not value:
            await message.reply_text("Deskripsi tidak boleh kosong.")
            return

    update_transaction(user_id, transaction_id, field, value)
    row = get_transaction(user_id, transaction_id)
    await message.reply_text(
        "Transaksi diperbarui ✏️\n"
        f"#{row['id']} | {row['transaction_date']} | {row['description']} | {row['category']} | "
        f"{rupiah(row['amount'])} ({row['transaction_type']})"
    )


async def export_excel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    message = update.effective_message
    month, error = month_from_args(context)
    if error:
        await message.reply_text(error)
        return
    start_date, end_date = month_range(month)
    rows = get_transactions(update.effective_user.id, start_date, end_date)
    if not rows:
        await message.reply_text(f"Tidak ada transaksi pada {month} untuk diexport.")
        return
    file = build_excel(rows, month)
    await message.reply_document(
        document=file,
        filename=f"expense_report_{month}.xlsx",
        caption=f"Laporan keuangan {month} siap!",
    )


async def expense_chart(update: Update, context: ContextTypes.DEFAULT_TYPE):
    message = update.effective_message
    user_id = update.effective_user.id
    month, error = month_from_args(context)
    if error:
        await message.reply_text(error)
        return
    start_date, end_date = month_range(month)
    categories = get_category_summary(user_id, start_date, end_date)
    if not categories:
        await message.reply_text(f"Belum ada data pengeluaran pada {month}.")
        return
    daily = get_daily_totals(user_id, start_date, end_date)
    image = build_chart(categories, daily, month)
    await message.reply_photo(photo=image, caption=f"Grafik pengeluaran {month}")


async def financial_insights(update: Update, context: ContextTypes.DEFAULT_TYPE):
    message = update.effective_message
    user_id = update.effective_user.id
    start_date, end_date = month_range(current_month())
    total = get_total_expense(user_id, start_date, end_date)
    categories = get_category_summary(user_id, start_date, end_date)
    if not categories:
        await message.reply_text("Belum cukup data bulan ini untuk dianalisis.")
        return

    try:
        text = await asyncio.to_thread(ai_insights, total, categories)
    except Exception:
        logger.info("Insight AI tidak tersedia, memakai analisis lokal")
        text = local_insights(total, categories, budget_status(user_id))
    await send_long(message, "ANALISIS KEUANGAN\n\n" + text)


# =====================================================================
# 11. PESAN BIASA -> TRANSAKSI
# =====================================================================

PENDING_LIMIT = 5


async def process_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    message = update.effective_message
    user_id = update.effective_user.id
    text = (message.text or "").strip()
    if not text:
        return
    if len(text) > MAX_MESSAGE_LENGTH:
        await message.reply_text("Pesan terlalu panjang. Kirim lebih singkat ya.")
        return

    await message.reply_text("⏳ Memproses...")

    try:
        result, source = await asyncio.to_thread(parse_transaction, text)
    except Exception:
        logger.exception("Gagal memproses pesan")
        await message.reply_text("Terjadi kesalahan saat memproses. Coba lagi ya.")
        return

    if not result.transactions:
        await message.reply_text(
            result.clarification
            or 'Aku belum menemukan transaksi. Contoh: "makan siang 25 ribu".'
        )
        return

    valid, notes = [], []
    for tx in result.transactions:
        ok, reason = validate_transaction(tx)
        if ok:
            valid.append(tx)
        else:
            notes.append(f'"{tx.description}" dilewati: {reason}.')
    if result.clarification:
        notes.append(result.clarification)

    if not valid:
        await message.reply_text("Tidak ada transaksi yang bisa disimpan.\n" + "\n".join(notes))
        return

    if not CONFIRM_BEFORE_SAVE:
        saved = save_transactions(user_id, valid)
        reply = build_saved_message(user_id, saved)
        if notes:
            reply += "\n\nCatatan:\n" + "\n".join(notes)
        await send_long(message, reply)
        return

    # Mode konfirmasi: simpan sementara, tunggu tombol
    token = uuid.uuid4().hex[:8]
    pending = context.user_data.setdefault("pending", {})
    pending[token] = [tx.model_dump() for tx in valid]
    while len(pending) > PENDING_LIMIT:
        pending.pop(next(iter(pending)))

    lines = [f"Aku menemukan {len(valid)} transaksi:", ""]
    for index, tx in enumerate(valid, start=1):
        lines.append(f"{index}. {format_transaction_line(tx_to_dict(tx))}")
    if notes:
        lines += ["", "Catatan:"] + notes
    lines += ["", "Simpan transaksi ini?"]
    keyboard = InlineKeyboardMarkup([[
        InlineKeyboardButton("✅ Simpan", callback_data=f"ok:{token}"),
        InlineKeyboardButton("❌ Batal", callback_data=f"no:{token}"),
    ]])
    await message.reply_text("\n".join(lines), reply_markup=keyboard)


async def confirm_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    action, _, token = (query.data or "").partition(":")
    pending = context.user_data.get("pending", {})
    items = pending.pop(token, None)

    if items is None:
        await query.edit_message_text("Data ini sudah kedaluwarsa. Kirim ulang transaksinya ya.")
        return
    if action != "ok":
        await query.edit_message_text("Dibatalkan. Tidak ada yang disimpan.")
        return

    user_id = query.from_user.id
    saved = save_transactions(user_id, [ParsedTransaction(**item) for item in items])
    await query.edit_message_text(build_saved_message(user_id, saved))


# =====================================================================
# 12. APLIKASI UTAMA
# =====================================================================

BOT_COMMANDS = [
    ("summary", "Pengeluaran hari ini"),
    ("monthly", "Laporan bulanan"),
    ("history", "Riwayat transaksi"),
    ("setbudget", "Atur budget bulanan"),
    ("budget", "Cek budget"),
    ("edit", "Ubah transaksi"),
    ("delete", "Hapus transaksi"),
    ("export", "Export Excel"),
    ("chart", "Grafik pengeluaran"),
    ("insights", "Analisis keuangan"),
    ("help", "Bantuan"),
]


async def error_handler(update: object, context: ContextTypes.DEFAULT_TYPE):
    logger.error("Terjadi error:", exc_info=context.error)


async def post_init(application):
    await application.bot.set_my_commands([BotCommand(c, d) for c, d in BOT_COMMANDS])


def build_application(token: str):
    application = Application.builder().token(token).post_init(post_init).build()
    private = filters.ChatType.PRIVATE

    handlers = {
        "start": start,
        "help": help_command,
        "summary": summary,
        "monthly": monthly,
        "history": history,
        "setbudget": set_budget,
        "budget": budget,
        "edit": edit_transaction,
        "delete": delete_transaction,
        "export": export_excel,
        "chart": expense_chart,
        "insights": financial_insights,
    }
    for name, callback in handlers.items():
        application.add_handler(CommandHandler(name, callback, filters=private))

    application.add_handler(CallbackQueryHandler(confirm_callback, pattern=r"^(ok|no):"))
    application.add_handler(MessageHandler(private & filters.TEXT & ~filters.COMMAND, process_message))
    application.add_error_handler(error_handler)
    return application


def main():
    if not BOT_TOKEN:
        raise SystemExit("TELEGRAM_BOT_TOKEN belum diatur di file .env")
    initialize_database()
    mode = "AI (OpenAI)" if OPENAI_API_KEY else "parser lokal (tanpa AI)"
    print(f"Smart Expense Tracker Bot is running! Mode parsing: {mode}")
    build_application(BOT_TOKEN).run_polling()


if __name__ == "__main__":
    main()
