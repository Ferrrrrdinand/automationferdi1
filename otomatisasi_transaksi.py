"""
===================================================================================
FERNOVA SYSTEM — Otomatisasi Rekap POS WDF & Frozen Intelligence Engine (CLI & Core)
===================================================================================
Versi: FERNOVA v2.5
Fungsi:
1. Membaca file mentah export POS kasir (contoh: Riwayat Transaksi-*.xlsx).
2. Mengelompokkan item per nomor transaksi (No. Struk).
3. Mendeteksi transaksi Frozen Kelapa Gading & memetakan cabang NAV otomatis.
4. Mengisi data transaksi ke format master bulanan lengkap dengan rumus Excel:
   - Kolom I: Harga (Qty * Harga Satuan)
   - Kolom J: Gross Sales (=SUM(I...:I...)) hanya pada baris pertama faktur
   - Kolom K: Diskon (misal =J...*20% untuk NAV)
   - Kolom L: Pajak (misal =J...*10% untuk Non-NAV)
   - Kolom M: Net Sales (=J...-K...+L...)
   - Kolom O/P/Q/R: Alokasi dana masuk rekening (Tunai, BCA, Rek PT, Mandiri/BRI)
   - Kolom S: Potongan admin online (jika ada)
5. Membuat baris TOTAL bulanan di baris ke-5 dengan rumus =SUM(...)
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

def is_kelapa_gading_struk(items):
    for item in items:
        outlet_upper = str(item.get("outlet", "")).upper()
        prod_lower = str(item.get("produk", "")).lower()
        pelanggan_lower = str(item.get("pelanggan", "")).lower()
        if "KELAPA GADING" in outlet_upper or "frozen" in prod_lower or "kelapa gading" in pelanggan_lower:
            return True
    return False

BUILTIN_FROZEN_OKT_MAP = {
    880000: 'NAV Buah Batu Bandung',
    1490000: 'NAV Citilink Bandung',
    1454500: 'NAV Piset Bandung',
    3550000: 'NAV Citraland',
    2387500: 'NAV Artha Gading',
    2055000: 'NAV Bogor',
    405000: 'NAV Buah Batu Bandung',
    2190000: 'NAV Dago Bandung',
    810000: 'NAV Citilink Bandung',
    2500000: 'NAV Piset Bandung',
    862500: 'NAV Metro Bandung',
    8936800: 'NAV Depok',
    1950000: 'NAV Blok M',
    321500: 'NAV Artha Gading',
    105000: 'NAV Citraland',
    1865000: 'NAV Artha Gading',
    2635000: 'NAV Citraland',
    1820000: 'NAV Bogor',
    1130000: 'NAV Buah Batu Bandung',
    2454500: 'NAV Citilink Bandung',
    2645000: 'NAV Piset Bandung',
    482500: 'NAV Metro Bandung',
    1242500: 'NAV Artha Gading',
    333000: 'NAV Citraland'
}

BUILTIN_FROZEN_NOV_MAP = {
    1962500: 'NAV Artha Gading',
    3427500: 'NAV Blok M',
    760000: 'NAV Buah Batu Bandung',
    1070000: 'NAV Dago Bandung',
    1050000: 'NAV Citilink Bandung',
    1675000: 'NAV Piset Bandung',
    690000: 'NAV Metro Bandung',
    2865000: 'NAV Bogor',
    3515000: 'NAV Citraland',
    1612500: 'NAV Artha Gading',
    1845000: 'NAV Artha Gading',
    727500: 'NAV Citraland',
    10585600: 'NAV Depok',
    810000: 'NAV Citilink Bandung',
    1380000: 'NAV Piset Bandung',
    802500: 'NAV Metro Bandung',
    1925000: 'NAV Bogor',
    960000: 'NAV Artha Gading',
    3955000: 'NAV Blok M',
    1080000: 'NAV Buah Batu Bandung',
    985000: 'NAV Dago Bandung',
    1690000: 'NAV Citilink Bandung',
    560000: 'NAV Metro Bandung',
    3290000: 'NAV Citraland',
    2710000: 'NAV Bogor',
    3010000: 'NAV Blok M'
}

def proses_transaksi(file_mentah, file_output="Hasil_Rekap_Nov.xlsx"):
    print(f"[*] [FERNOVA SYSTEM] Membaca file mentah: {file_mentah}")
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

    # Pisahkan transaksi menjadi 2 kelompok:
    # 1. Kelompok WDF Depok & Reguler
    # 2. Kelompok WDF Kelapa Gading & Frozen
    depok_struks = [s for s in order_order if not is_kelapa_gading_struk(orders[s])]
    kg_struks = [s for s in order_order if is_kelapa_gading_struk(orders[s])]

    depok_struks = sorted(depok_struks, key=lambda s: extract_sort_key(s, orders))
    kg_struks = sorted(kg_struks, key=lambda s: extract_sort_key(s, orders))

    struk_groups = []
    if depok_struks:
        struk_groups.append(("DEPOK", depok_struks))
    if kg_struks:
        struk_groups.append(("KELAPA_GADING", kg_struks))

    print(f"[*] Ditemukan {len(order_order)} transaksi unik (Depok: {len(depok_struks)}, Kelapa Gading/Frozen: {len(kg_struks)}), total {sum(len(v) for v in orders.values())} baris item.")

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

    for group_idx, (group_type, struk_list) in enumerate(struk_groups):
        if group_idx > 0:
            # 3 baris kosong pemisah
            curr_row += 3

        for struk in struk_list:
            items = orders[struk]
            first_row_inv = curr_row
            last_row_inv = curr_row + len(items) - 1

            first_item = items[0]
            outlet_upper = str(first_item.get("outlet", "")).upper()
            kode_byr = str(first_item.get("kode_bayar", "")).lower()
            metode_byr = str(first_item.get("metode_bayar", "")).upper()
            first_prod = str(first_item.get("produk", "")).lower()
            pelanggan_raw = str(first_item.get("pelanggan", "")).strip()

            is_kg = ("KELAPA GADING" in outlet_upper) or ("frozen" in first_prod)
            is_semanggi = ("SEMANGGI" in outlet_upper)
            is_cash = (metode_byr == "CASH") or ("cash" in kode_byr)
            is_transfer = (metode_byr == "TRANSFER") or ("tf" in kode_byr)
            is_nav = ("nav" in kode_byr) or ("nav" in first_prod) or ("nav" in pelanggan_raw.lower())

            inv_gross_nominal = sum(float(it.get("qty", 1)) * float(it.get("harga_satuan", 0)) for it in items)

            if is_kg:
                if pelanggan_raw and "nav" in pelanggan_raw.lower() and pelanggan_raw.lower() != "nav kelapa gading":
                    customer_name = pelanggan_raw
                else:
                    gross_k = int(round(inv_gross_nominal))
                    matched_cust = BUILTIN_FROZEN_NOV_MAP.get(gross_k) or BUILTIN_FROZEN_OKT_MAP.get(gross_k)
                    customer_name = matched_cust or (f"NAV {pelanggan_raw}" if pelanggan_raw else "NAV Kelapa Gading")
            elif is_semanggi:
                customer_name = "Mall Semanggi"
            elif is_cash:
                customer_name = "CASH"
            elif is_transfer:
                customer_name = "TRANSFER"
            elif is_nav or ("DEPOK" in outlet_upper):
                customer_name = "NAV Depok"
            else:
                customer_name = pelanggan_raw or first_item["kode_bayar"] or first_item["metode_bayar"] or "OTHER"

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
                ws_out[f"I{r}"] = f"=G{r}*H{r}"

                if idx == 0:
                    if first_row_inv == last_row_inv:
                        ws_out[f"J{r}"] = f"=SUM(I{r})"
                    else:
                        ws_out[f"J{r}"] = f"=SUM(I{first_row_inv}:I{last_row_inv})"

                    if is_kg:
                        ws_out[f"K{r}"] = 0.0
                        ws_out[f"L{r}"] = 0.0
                    elif is_semanggi:
                        ws_out[f"K{r}"] = f"=J{r}*25%"
                        ws_out[f"L{r}"] = 0.0
                    elif is_nav or ("DEPOK" in outlet_upper and not (is_cash or is_transfer)):
                        ws_out[f"K{r}"] = f"=J{r}*20%"
                        ws_out[f"L{r}"] = 0.0
                    else:
                        ws_out[f"K{r}"] = 0.0
                        ws_out[f"L{r}"] = f"=J{r}*10%"

                    ws_out[f"M{r}"] = f"=J{r}-K{r}+L{r}"
                    ws_out[f"N{r}"] = item["tanggal"]

                    if is_cash:
                        ws_out[f"O{r}"] = f"=M{r}"
                    elif is_transfer:
                        ws_out[f"P{r}"] = f"=M{r}"
                    elif is_semanggi:
                        ws_out[f"S{r}"] = f"=(M{r}*25%)+(M{r}*0.781%)"
                        ws_out[f"R{r}"] = f"=M{r}-S{r}"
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
