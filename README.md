# ⚡ FERNOVA SYSTEM — POS & Financial Automation Engine

Sistem otomasi keuangan dan rekonsiliasi data kasir POS terintegrasi berbasis Python (Flask), Google Apps Script, dan Cloud Deployment (Vercel).

FERNOVA dirancang khusus untuk memproses export kasir POS mentah menjadi format Master Google Spreadsheet lengkap dengan rumus formula presisi (`SUM`, diskon outlet, pajak PB1, alokasi rekening multi-bank) serta **Sistem Pencocokan Otomatis Transaksi Frozen Kelapa Gading ke Cabang NAV**.

---

## 🚀 Live Demo & Akses Web
- **Vercel Production:** [automationferdi1.vercel.app](https://automationferdi1.vercel.app)
- **Local Dev Server:** `http://127.0.0.1:5000` (Jalankan via `python app.py` atau `start_web.bat`)

---

## ❄️ Modul Unggulan FERNOVA
1. **FERNOVA Frozen & Branch Intelligence Engine:**
   - Otomatis memindai item berawalan `Frozen` dan outlet `Kelapa Gading`.
   - Menghitung total bruto faktur dan mencocokkannya ke database *Report Penjualan Frozen* (Nov & Okt) untuk memetakan nama cabang NAV asli (`NAV Blok M`, `NAV Citraland`, `NAV Artha Gading`, dll).
   - Menempatkan transaksi Kelapa Gading di bagian bawah setelah 3 baris pemisah kosong secara rapi dan kronologis.
2. **Kalkulasi Rumus Excel Presisi:**
   - Subtotal per struk (`=SUM(I...:I...)`)
   - Diskon NAV 20% (`=J...*20%`), Semanggi 25% (`=J...*25%`)
   - Pajak PB1 10% (`=J...*10%`) untuk Non-NAV/Cash/Transfer
   - Net Sales (`=J...-K...+L...`)
   - Alokasi otomatis: Dana Tunai (O), Rek BCA (P), Rek PT (Q), Admin Semanggi (S & R)
   - Baris Total Bulanan di Baris 5 (`=SUM(...)`)
3. **Pencegahan Error & Multi-File Upload:**
   - Mendukung pemilihan beberapa file sekaligus (misal file POS Depok + Kelapa Gading).
   - Validasi webhook pintar: auto-routing pencegah *HTTP 405 Method Not Allowed*.

---

## 🔗 Panduan Sinkronisasi Google Sheets (1 Menit Setup)
1. Buka Google Spreadsheet Master Anda.
2. Klik menu **Extensions** (Ekstensi) > **Apps Script**.
3. Tempelkan seluruh isi file `google_apps_script.js`.
4. Klik **Deploy** > **New deployment** > Pilih **Web app**:
   - *Execute as:* **Me**
   - *Who has access:* **Anyone**
5. Klik **Deploy**, salin **Web App URL**-nya, lalu gunakan di web FERNOVA.
