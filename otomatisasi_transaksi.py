"""
Script Otomatisasi Rekap Transaksi Kasir POS ke Format Master Laporan Bulanan (WDF)
===================================================================================
Fungsi:
1. Membaca file mentah export POS kasir (contoh: Riwayat Transaksi-*.xlsx).
2. Mengelompokkan item per nomor transaksi (No. Struk).
3. Mengisi data transaksi ke format master bulanan lengkap dengan rumus Excel:
   - Kolom I: Harga (Qty * Harga Satuan)
   - Kolom J: Gross Sales (=SUM(I...:I...)) hanya pada baris pertama faktur
   - Kolom K: Diskon (misal =J...*20% untuk NAV)
   - Kolom L: Pajak (misal =J...*10% untuk Non-NAV)
   - Kolom M: Net Sales (=J...-K...+L...)
   - Kolom O/P/Q/R: Alokasi dana masuk rekening (Tunai, BCA, Rek PT, Mandiri/BRI)
   - Kolom S: Potongan admin online (jika ada)
4. Membuat baris TOTAL bulanan di baris ke-5 dengan rumus =SUM(...)
"""

import os
import re
import datetime
import glob
from collections import defaultdict
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

def extract_sort_key(struk, orders):
    items = orders.get(struk, [])
    if not items:
        return (9999, 12, 31, 23, 59, 59, '')
    first_item = items[0]
    tgl_val = first_item.get("tanggal", "")
    jam_val = first_item.get("jam", "")

    year, month, day = 9999, 12, 31
    if isinstance(tgl_val, (datetime.date, datetime.datetime)):
        year, month, day = tgl_val.year, tgl_val.month, tgl_val.day
    elif isinstance(tgl_val, str):
        tgl_str = tgl_val.strip()
        m_dmy = re.match(r"^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$", tgl_str)
        if m_dmy:
            day = int(m_dmy.group(1))
            month = int(m_dmy.group(2))
            year = int(m_dmy.group(3))
        else:
            m_ymd = re.match(r"^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$", tgl_str)
            if m_ymd:
                year = int(m_ymd.group(1))
                month = int(m_ymd.group(2))
                day = int(m_ymd.group(3))

    hour, minute, second = 0, 0, 0
    if isinstance(jam_val, (datetime.time, datetime.datetime)):
        hour, minute, second = jam_val.hour, jam_val.minute, jam_val.second
    elif isinstance(jam_val, str):
        jam_str = jam_val.strip()
        m_time = re.match(r"^(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?$", jam_str)
        if m_time:
            hour = int(m_time.group(1))
            minute = int(m_time.group(2))
            second = int(m_time.group(3) or 0)

    return (year, month, day, hour, minute, second, struk)

def proses_transaksi(file_mentah, file_output="Hasil_Rekap_Nov.xlsx"):
    print(f"[*] Membaca file mentah: {file_mentah}")
    wb_raw = openpyxl.load_workbook(file_mentah, data_only=True)
    ws_raw = wb_raw.active

    # 1. Baca Header dari baris pertama file mentah
    headers = {}
    for col in range(1, ws_raw.max_column + 1):
        val = ws_raw.cell(row=1, column=col).value
        if val:
            headers[str(val).strip()] = col

    # Pemetaan kolom penting
    col_struk   = headers.get("No. Struk", 1)
    col_tanggal = headers.get("Tanggal", 2)
    col_jam     = headers.get("Jam", 3)
    col_outlet  = headers.get("Nama Outlet", 4)
    col_produk  = headers.get("Produk", 7)
    col_qty     = headers.get("Jumlah Produk", 9)
    col_harga   = headers.get("Harga Per Produk", 11)
    col_kode_byr= headers.get("Kode Pembayaran", 23)
    col_metode  = headers.get("Metode Pembayaran", 24)

    # 2. Kelompokkan data per No. Struk (mempertahankan urutan kemunculan)
    orders = defaultdict(list)
    order_order = []

    for r in range(2, ws_raw.max_row + 1):
        struk = ws_raw.cell(row=r, column=col_struk).value
        if not struk:
            continue
        struk = str(struk).strip()
        if struk not in orders:
            order_order.append(struk)
        
        row_data = {
            "struk": struk,
            "tanggal": ws_raw.cell(row=r, column=col_tanggal).value,
            "jam": ws_raw.cell(row=r, column=col_jam).value,
            "outlet": ws_raw.cell(row=r, column=col_outlet).value,
            "produk": ws_raw.cell(row=r, column=col_produk).value,
            "qty": ws_raw.cell(row=r, column=col_qty).value or 1,
            "harga_satuan": ws_raw.cell(row=r, column=col_harga).value or 0,
            "kode_bayar": str(ws_raw.cell(row=r, column=col_kode_byr).value or "").strip(),
            "metode_bayar": str(ws_raw.cell(row=r, column=col_metode).value or "").strip()
        }
        orders[struk].append(row_data)

    # Urutkan seluruh struk berdasarkan Tanggal & Jam (Kronologis: Dari tanggal 1 sampai akhir bulan)
    order_order = sorted(order_order, key=lambda s: extract_sort_key(s, orders))

    print(f"[*] Ditemukan {len(order_order)} transaksi unik, total {sum(len(v) for v in orders.values())} baris item.")

    # 3. Buat Workbook Baru dengan format Master Bulanan
    wb_out = openpyxl.Workbook()
    ws_out = wb_out.active
    ws_out.title = "Nov"

    # Styling
    font_bold = Font(name="Calibri", size=11, bold=True)
    font_title = Font(name="Calibri", size=13, bold=True)
    fill_header = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    fill_total = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    border_thin = Side(border_style="thin", color="000000")
    border_box = Border(left=border_thin, right=border_thin, top=border_thin, bottom=border_thin)

    # Baris 1-3: Judul
    ws_out["A1"] = "Transaction History Report"
    ws_out["A1"].font = font_title
    ws_out["A2"] = "WDF PUSAT"
    ws_out["A2"].font = font_bold
    ws_out["N3"] = "Pembayaran"
    ws_out["N3"].font = font_bold

    # Baris 4: Header Kolom
    header_cols = [
        ("A", "Faktur Number"),
        ("B", "Date"),
        ("C", "Outlet"),
        ("D", "Jam"),
        ("E", "Customer Name"),
        ("F", "Product"),
        ("G", "Qty"),
        ("H", "Harga Satuan"),
        ("I", "Harga"),
        ("J", "Gross sales"),
        ("K", "Disc"),
        ("L", "Tax"),
        ("M", "Net Sales"),
        ("N", "Tanggal"),
        ("O", "Dana Tunai"),
        ("P", "Dana Masuk Rek BCA"),
        ("Q", "Dana Masuk Rek PT"),
        ("R", "Dana Masuk Rek BRI"),
        ("S", "Nilai Admin Online"),
        ("T", "Nilai di Report Merchant")
    ]

    for col_letter, title in header_cols:
        cell = ws_out[f"{col_letter}4"]
        cell.value = title
        cell.font = font_bold
        cell.fill = fill_header
        cell.border = border_box
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # 4. Tulis Data Transaksi mulai Baris 6
    curr_row = 6
    start_data_row = curr_row

    for struk in order_order:
        items = orders[struk]
        first_row_inv = curr_row
        last_row_inv = curr_row + len(items) - 1

        # Tentukan tipe Customer / Metode Pembayaran
        first_item = items[0]
        kode_byr = first_item["kode_bayar"].lower()
        metode_byr = first_item["metode_bayar"].upper()

        is_nav = ("nav" in kode_byr) or ("nav" in str(first_item["produk"]).lower())
        is_cash = (metode_byr == "CASH") or ("cash" in kode_byr)
        is_transfer = (metode_byr == "TRANSFER") or ("tf" in kode_byr)

        if is_nav:
            customer_name = "NAV Depok"
        elif is_cash:
            customer_name = "CASH"
        elif is_transfer:
            customer_name = "TRANSFER"
        else:
            customer_name = first_item["kode_bayar"] or first_item["metode_bayar"] or "OTHER"

        for idx, item in enumerate(items):
            r = curr_row
            ws_out[f"A{r}"] = item["struk"]
            ws_out[f"B{r}"] = item["tanggal"]
            ws_out[f"C{r}"] = item["outlet"]
            ws_out[f"D{r}"] = item["jam"]
            ws_out[f"E{r}"] = customer_name
            ws_out[f"F{r}"] = item["produk"]
            ws_out[f"G{r}"] = float(item["qty"])
            ws_out[f"H{r}"] = float(item["harga_satuan"])
            ws_out[f"I{r}"] = f"=G{r}*H{r}"  # Rumus Harga

            # Kalkulasi Faktur (Hanya pada baris pertama struk)
            if idx == 0:
                if first_row_inv == last_row_inv:
                    ws_out[f"J{r}"] = f"=SUM(I{r})"
                else:
                    ws_out[f"J{r}"] = f"=SUM(I{first_row_inv}:I{last_row_inv})"

                # Diskon & Pajak sesuai tipe transaksi
                if is_nav:
                    ws_out[f"K{r}"] = f"=J{r}*20%"  # Diskon 20% NAV
                    ws_out[f"L{r}"] = 0.0          # Non Pajak
                else:
                    ws_out[f"K{r}"] = 0.0
                    ws_out[f"L{r}"] = f"=J{r}*10%"  # Pajak 10%

                ws_out[f"M{r}"] = f"=J{r}-K{r}+L{r}"  # Net Sales
                ws_out[f"N{r}"] = item["tanggal"]

                # Alokasi Rekening Pembayaran
                if is_cash:
                    ws_out[f"O{r}"] = f"=M{r}"  # Tunai
                elif is_transfer:
                    ws_out[f"P{r}"] = f"=M{r}"  # BCA
                elif is_nav:
                    ws_out[f"Q{r}"] = f"=M{r}"  # Rek PT
                else:
                    ws_out[f"Q{r}"] = f"=M{r}"

            curr_row += 1

    last_data_row = curr_row - 1

    # 5. Baris 5: TOTAL (dengan rumus SUM)
    ws_out["A5"] = "TOTAL"
    ws_out["A5"].font = font_bold
    ws_out["A5"].fill = fill_total

    sum_cols = ["I", "J", "K", "L", "M", "O", "P", "Q", "R", "S"]
    for c in sum_cols:
        cell = ws_out[f"{c}5"]
        cell.value = f"=SUM({c}{start_data_row}:{c}{last_data_row})"
        cell.font = font_bold
        cell.fill = fill_total
        cell.number_format = "#,##0"

    # Format angka ribuan untuk kolom nominal
    for r in range(start_data_row, last_data_row + 1):
        for col_name in ["G", "H", "I", "J", "K", "L", "M", "O", "P", "Q", "R", "S"]:
            ws_out[f"{col_name}{r}"].number_format = "#,##0"

    # Auto-adjust column width
    for col in ws_out.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = max(len(str(cell.value or "")) for cell in col[:20])
        ws_out.column_dimensions[col_letter].width = max(max_len + 4, 12)

    wb_out.save(file_output)
    print(f"[V] Berhasil! Laporan otomatis disimpan ke: {file_output}")

if __name__ == "__main__":
    file_input = r"f:\Downloads\Riwayat Transaksi-2026-11-01 00_00_00 sampai 2026-11-30 23_59_59.xlsx"
    file_output = r"f:\Save VS Code\OTOMATISASI EXCEL\Hasil_Rekap_Nov.xlsx"
    if os.path.exists(file_input):
        proses_transaksi(file_input, file_output)
    else:
        print(f"File tidak ditemukan: {file_input}")
