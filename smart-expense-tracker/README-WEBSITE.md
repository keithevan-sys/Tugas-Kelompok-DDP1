# Smart Expense Tracker — Website Dashboard

Website dashboard ini terhubung langsung ke database SQLite yang sama dengan Telegram Bot (`expenses.db`). Transaksi dari Telegram akan tampil di dashboard setelah halaman dimuat ulang. Transaksi dan budget yang dibuat dari website juga tersimpan di database bot.

## Menjalankan di Windows / VS Code

1. Ekstrak project ZIP, lalu buka folder `smart-expense-tracker` di VS Code.
2. Aktifkan virtual environment yang biasa dipakai.
3. Install dependensi (sekali saja):

   ```powershell
   pip install -r requirements.txt
   ```

4. Pastikan file `.env` berisi `TELEGRAM_BOT_TOKEN` dan konfigurasi bot yang sebelumnya digunakan. Jangan membagikan `.env` atau token bot.
5. Jalankan Telegram Bot di terminal pertama:

   ```powershell
   python app.py
   ```

6. Jalankan website di terminal kedua, dengan virtual environment yang sama:

   ```powershell
   python web_dashboard.py
   ```

7. Buka **http://127.0.0.1:5000** di browser.

## Menghubungkan akun Telegram

Dashboard akan otomatis memakai satu-satunya `user_id` yang ditemukan di database. Jika database berisi beberapa akun, isi `DASHBOARD_USER_ID` pada `.env` dengan Telegram user ID pemilik data yang ingin ditampilkan. Dashboard tidak menggabungkan transaksi semua akun.

Jika database masih kosong, kirim setidaknya satu transaksi melalui bot terlebih dahulu agar dashboard dapat mengenali akun Telegram.

## Fitur website

- Ringkasan pemasukan, pengeluaran, budget, dan sisa budget per bulan.
- Grafik donat kategori dan tren pengeluaran 7 hari terakhir.
- Riwayat transaksi terbaru.
- Tambah transaksi manual melalui website.
- Atur budget bulanan melalui website.
- Hapus data transaksi melalui Telegram tetap tercermin karena database yang digunakan sama.

Website berjalan pada `127.0.0.1` (komputer sendiri), bukan dipublikasikan ke internet. Untuk deployment publik perlu ditambahkan autentikasi dan konfigurasi keamanan.
