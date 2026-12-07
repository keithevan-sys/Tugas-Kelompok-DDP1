# Smart Expense Tracker Bot

Bot Telegram pencatat keuangan. Ketik transaksi dengan bahasa sehari-hari, bot mencatat,
mengategorikan, dan membuat laporan (ringkasan, Excel, grafik, insight).

**Prinsip arsitektur:** AI hanya *memahami* teks transaksi. Perhitungan uang, penyimpanan
(SQLite), validasi, dan laporan dikerjakan Python. Kalau `OPENAI_API_KEY` kosong atau API
error, bot otomatis memakai parser lokal berbasis aturan, jadi semua fitur tetap jalan.

## Menjalankan (Windows + VS Code)

```powershell
python -m venv venv
.\venv\Scripts\Activate.ps1
pip install -r requirements.txt
copy .env.example .env      # lalu isi TELEGRAM_BOT_TOKEN di .env
python app.py
```

Token didapat dari [@BotFather](https://t.me/BotFather) lewat `/newbot`.
`OPENAI_API_KEY` bersifat opsional.

Kalau `Activate.ps1` ditolak PowerShell, jalankan sekali:
`Set-ExecutionPolicy -Scope CurrentUser RemoteSigned`

## Fitur & perintah

| Fitur | Cara pakai |
|---|---|
| Catat transaksi (bahasa natural, banyak sekaligus) | `Tadi pagi beli kopi 18 ribu, makan siang 25k sama naik gojek 12 ribu` |
| Konfirmasi sebelum simpan | tombol **Simpan / Batal** (matikan: `CONFIRM_BEFORE_SAVE=false`) |
| Pemasukan | `Dapat uang freelance 500 ribu`, `gaji 1,5 juta` |
| Tanggal relatif | `kemarin`, `2 hari lalu`, `hari ini` |
| Ringkasan hari ini | `/summary` |
| Laporan bulanan | `/monthly` atau `/monthly 2026-10` |
| Riwayat | `/history` atau `/history 20` |
| Atur budget | `/setbudget 1000000` (juga `1jt`, `500k`) |
| Cek budget | `/budget` |
| Peringatan budget | otomatis setelah mencatat: peringatan di 80%, alarm di 100% |
| Edit transaksi | `/edit 5 amount 30000`, `/edit 5 category transport`, `/edit 5 date kemarin` |
| Hapus transaksi | `/delete 5` |
| Export Excel | `/export` atau `/export 2026-10` |
| Grafik (pie + per hari) | `/chart` |
| Insight keuangan | `/insights` |

Kolom `/edit`: `amount`, `category`, `description`, `date`, `type`.

Budget bulan baru otomatis memakai budget bulan sebelumnya sampai kamu mengubahnya.

## Struktur

```
smart-expense-tracker/
  app.py               seluruh program (dibagi per bagian bernomor)
  requirements.txt
  requirements-dev.txt
  .env.example         salin menjadi .env
  tests/               59 tes otomatis
  expenses.db          dibuat otomatis
```

## Menjalankan tes

```powershell
pip install -r requirements-dev.txt
pytest -q
```

## Catatan privasi

- Database SQLite tersimpan lokal dan tidak dienkripsi.
- Kalau memakai OpenAI, teks transaksi dikirim ke layanan tersebut.
- Jangan kirim nomor rekening, PIN, atau password lewat bot. Jangan upload `.env` ke GitHub.

## Pemetaan materi DDP

| Materi | Di mana |
|---|---|
| Variables & data types | konfigurasi, nominal (int), deskripsi (str) |
| Conditional | `validate_transaction`, `budget_alert_text` |
| Loops | memproses banyak transaksi, menyusun laporan |
| Functions | seluruh bagian program dipisah per fungsi |
| Lists & dictionaries | `CATEGORIES`, `CATEGORY_KEYWORDS`, `UNIT_MULTIPLIER` |
| OOP | model Pydantic `ParsedTransaction`, `ExpenseExtraction` |
| File handling | `.env`, export Excel |
| Database | SQLite (`transactions`, `budgets`) |
| Exception handling | fallback AI ke parser lokal, error handler |
| API integration | Telegram Bot API, OpenAI |
| Algorithms | parser nominal/tanggal, kategorisasi, analisis |


## Website Dashboard
Lihat `README-WEBSITE.md` untuk menjalankan website yang terhubung ke database Telegram Bot.
