import os
import uuid
import json
import tempfile
import urllib.request
from collections import defaultdict
from flask import Flask, render_template, request, jsonify, send_file, send_from_directory
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

CURRENT_DIR = os.path.dirname(os.path.abspath(__file__))
# Cek lokasi folder templates
if os.path.exists(os.path.join(CURRENT_DIR, "templates")):
    TEMPLATE_DIR = os.path.join(CURRENT_DIR, "templates")
else:
    TEMPLATE_DIR = os.path.join(os.path.dirname(CURRENT_DIR), "templates")

app = Flask(__name__, template_folder=TEMPLATE_DIR)

# Di lingkungan serverless (Vercel), folder root bersifat read-only.
# Gunakan tempfile.gettempdir() (/tmp) jika di Vercel atau jika tidak ada akses tulis.
if os.environ.get("VERCEL") or not os.access(CURRENT_DIR, os.W_OK):
    TEMP_BASE = tempfile.gettempdir()
else:
    TEMP_BASE = CURRENT_DIR

UPLOAD_DIR = os.path.join(TEMP_BASE, "uploads")
EXPORT_DIR = os.path.join(TEMP_BASE, "exports")
os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(EXPORT_DIR, exist_ok=True)

BATCH_CACHE = {}

@app.route("/")
def index():
    try:
        return render_template("index.html")
    except Exception:
        # Fallback jika template loader serverless membutuhkan path absolut langsung
        possible_paths = [
            os.path.join(CURRENT_DIR, "templates", "index.html"),
            os.path.join(os.path.dirname(CURRENT_DIR), "templates", "index.html"),
            os.path.join(os.getcwd(), "templates", "index.html")
        ]
        for p in possible_paths:
            if os.path.exists(p):
                with open(p, "r", encoding="utf-8") as f:
                    return f.read()
        return "<h3>Aplikasi berjalan. Template index.html sedang dimuat...</h3>"

@app.route("/api/process", methods=["POST"])
def process_file():
    if "file" not in request.files:
        return jsonify({"error": "File tidak ditemukan dalam request"}), 400
    
    file = request.files["file"]
    if file.filename == "":
        return jsonify({"error": "Nama file kosong"}), 400

    target_sheet = request.form.get("sheet_name", "Nov").strip()
    try:
        nav_discount_rate = float(request.form.get("nav_discount", 0.20))
    except ValueError:
        nav_discount_rate = 0.20

    batch_id = str(uuid.uuid4())[:8]
    raw_path = os.path.join(UPLOAD_DIR, f"{batch_id}_{file.filename}")
    file.save(raw_path)

    try:
        wb_raw = openpyxl.load_workbook(raw_path, data_only=True)
        ws_raw = wb_raw.active

        headers = {}
        for col in range(1, ws_raw.max_column + 1):
            val = ws_raw.cell(row=1, column=col).value
            if val:
                headers[str(val).strip()] = col

        col_struk    = headers.get("No. Struk", 1)
        col_tanggal  = headers.get("Tanggal", 2)
        col_jam      = headers.get("Jam", 3)
        col_outlet   = headers.get("Nama Outlet", 4)
        col_produk   = headers.get("Produk", 7)
        col_qty      = headers.get("Jumlah Produk", 9)
        col_harga    = headers.get("Harga Per Produk", 11)
        col_kode_byr = headers.get("Kode Pembayaran", 23)
        col_metode   = headers.get("Metode Pembayaran", 24)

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
                "tanggal": str(ws_raw.cell(row=r, column=col_tanggal).value or ""),
                "jam": str(ws_raw.cell(row=r, column=col_jam).value or ""),
                "outlet": str(ws_raw.cell(row=r, column=col_outlet).value or "WDF DEPOK"),
                "produk": str(ws_raw.cell(row=r, column=col_produk).value or ""),
                "qty": float(ws_raw.cell(row=r, column=col_qty).value or 1),
                "harga_satuan": float(ws_raw.cell(row=r, column=col_harga).value or 0),
                "kode_bayar": str(ws_raw.cell(row=r, column=col_kode_byr).value or "").strip(),
                "metode_bayar": str(ws_raw.cell(row=r, column=col_metode).value or "").strip()
            }
            orders[struk].append(row_data)

        wb_out = openpyxl.Workbook()
        ws_out = wb_out.active
        ws_out.title = target_sheet

        font_bold = Font(name="Calibri", size=11, bold=True)
        font_title = Font(name="Calibri", size=13, bold=True)
        fill_header = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        fill_total = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
        border_thin = Side(border_style="thin", color="000000")
        border_box = Border(left=border_thin, right=border_thin, top=border_thin, bottom=border_thin)

        ws_out["A1"] = "Transaction History Report"
        ws_out["A1"].font = font_title
        ws_out["A2"] = "WDF PUSAT"
        ws_out["A2"].font = font_bold
        ws_out["N3"] = "Pembayaran"
        ws_out["N3"].font = font_bold

        header_cols = [
            ("A", "Faktur Number"), ("B", "Date"), ("C", "Outlet"), ("D", "Jam"),
            ("E", "Customer Name"), ("F", "Product"), ("G", "Qty"), ("H", "Harga Satuan"),
            ("I", "Harga"), ("J", "Gross sales"), ("K", "Disc"), ("L", "Tax"),
            ("M", "Net Sales"), ("N", "Tanggal"), ("O", "Dana Tunai"),
            ("P", "Dana Masuk Rek BCA"), ("Q", "Dana Masuk Rek PT"),
            ("R", "Dana Masuk Rek BRI"), ("S", "Nilai Admin Online"),
            ("T", "Nilai di Report Merchant")
        ]

        for col_letter, title in header_cols:
            cell = ws_out[f"{col_letter}4"]
            cell.value = title
            cell.font = font_bold
            cell.fill = fill_header
            cell.border = border_box
            cell.alignment = Alignment(horizontal="center", vertical="center")

        curr_row = 6
        start_data_row = curr_row

        preview_rows = []
        raw_rows_for_sync = []
        total_gross_nominal = 0
        total_net_nominal = 0

        for struk in order_order:
            items = orders[struk]
            first_row_inv = curr_row
            last_row_inv = curr_row + len(items) - 1

            first_item = items[0]
            kode_byr = first_item["kode_bayar"].lower()
            metode_byr = first_item["metode_bayar"].upper()

            is_nav = ("nav" in kode_byr) or ("nav" in str(first_item["produk"]).lower())
            is_cash = (metode_byr == "CASH") or ("cash" in kode_byr)
            is_transfer = (metode_byr == "TRANSFER") or ("tf" in kode_byr)

            if is_nav:
                customer_name = "NAV Depok"
                rekening_label = "Rek PT"
            elif is_cash:
                customer_name = "CASH"
                rekening_label = "Dana Tunai"
            elif is_transfer:
                customer_name = "TRANSFER"
                rekening_label = "Rek BCA"
            else:
                customer_name = first_item["kode_bayar"] or first_item["metode_bayar"] or "OTHER"
                rekening_label = "Rek PT"

            inv_gross_nominal = sum(it["qty"] * it["harga_satuan"] for it in items)
            if is_nav:
                inv_disc_nominal = inv_gross_nominal * nav_discount_rate
                inv_tax_nominal = 0
            else:
                inv_disc_nominal = 0
                inv_tax_nominal = inv_gross_nominal * 0.10
            inv_net_nominal = inv_gross_nominal - inv_disc_nominal + inv_tax_nominal

            total_gross_nominal += inv_gross_nominal
            total_net_nominal += inv_net_nominal

            for idx, item in enumerate(items):
                r = curr_row
                ws_out[f"A{r}"] = item["struk"]
                ws_out[f"B{r}"] = item["tanggal"]
                ws_out[f"C{r}"] = item["outlet"]
                ws_out[f"D{r}"] = item["jam"]
                ws_out[f"E{r}"] = customer_name
                ws_out[f"F{r}"] = item["produk"]
                ws_out[f"G{r}"] = item["qty"]
                ws_out[f"H{r}"] = item["harga_satuan"]
                ws_out[f"I{r}"] = f"=G{r}*H{r}"

                formula_gross = ""
                formula_disc = ""
                formula_tax = ""
                formula_net = ""

                if idx == 0:
                    formula_gross = f"=SUM(I{r})" if first_row_inv == last_row_inv else f"=SUM(I{first_row_inv}:I{last_row_inv})"
                    ws_out[f"J{r}"] = formula_gross

                    if is_nav:
                        pct_str = f"{int(nav_discount_rate * 100)}%"
                        formula_disc = f"=J{r}*{pct_str}"
                        formula_tax = "0"
                        ws_out[f"K{r}"] = formula_disc
                        ws_out[f"L{r}"] = 0.0
                    else:
                        formula_disc = "0"
                        formula_tax = f"=J{r}*10%"
                        ws_out[f"K{r}"] = 0.0
                        ws_out[f"L{r}"] = formula_tax

                    formula_net = f"=J{r}-K{r}+L{r}"
                    ws_out[f"M{r}"] = formula_net
                    ws_out[f"N{r}"] = item["tanggal"]

                    if is_cash:
                        ws_out[f"O{r}"] = f"=M{r}"
                    elif is_transfer:
                        ws_out[f"P{r}"] = f"=M{r}"
                    else:
                        ws_out[f"Q{r}"] = f"=M{r}"

                row_sync = [
                    item["struk"], item["tanggal"], item["outlet"], item["jam"],
                    customer_name, item["produk"], item["qty"], item["harga_satuan"],
                    f"=G{r}*H{r}",
                    formula_gross if idx == 0 else "",
                    formula_disc if idx == 0 else "",
                    formula_tax if idx == 0 else "",
                    formula_net if idx == 0 else "",
                    item["tanggal"] if idx == 0 else "",
                    f"=M{r}" if (idx == 0 and is_cash) else "",
                    f"=M{r}" if (idx == 0 and is_transfer) else "",
                    f"=M{r}" if (idx == 0 and not is_cash and not is_transfer) else "",
                    "", "", ""
                ]
                raw_rows_for_sync.append(row_sync)

                if len(preview_rows) < 15:
                    preview_rows.append({
                        "is_first_in_struk": (idx == 0),
                        "struk": item["struk"],
                        "tanggal": item["tanggal"],
                        "outlet": item["outlet"],
                        "customer": customer_name,
                        "produk": item["produk"],
                        "qty": item["qty"],
                        "harga_satuan": item["harga_satuan"],
                        "formula_harga": f"=G{r}*H{r}",
                        "formula_gross": formula_gross,
                        "formula_disc": formula_disc,
                        "formula_tax": formula_tax,
                        "formula_net": formula_net,
                        "rekening": rekening_label if idx == 0 else ""
                    })

                curr_row += 1

        last_data_row = curr_row - 1

        ws_out["A5"] = "TOTAL"
        ws_out["A5"].font = font_bold
        ws_out["A5"].fill = fill_total

        for c in ["I", "J", "K", "L", "M", "O", "P", "Q", "R", "S"]:
            cell = ws_out[f"{c}5"]
            cell.value = f"=SUM({c}{start_data_row}:{c}{last_data_row})"
            cell.font = font_bold
            cell.fill = fill_total
            cell.number_format = "#,##0"

        for r in range(start_data_row, last_data_row + 1):
            for col_name in ["G", "H", "I", "J", "K", "L", "M", "O", "P", "Q", "R", "S"]:
                ws_out[f"{col_name}{r}"].number_format = "#,##0"

        for col in ws_out.columns:
            col_letter = get_column_letter(col[0].column)
            max_len = max(len(str(cell.value or "")) for cell in col[:15])
            ws_out.column_dimensions[col_letter].width = max(max_len + 4, 12)

        output_filename = f"Rekap_{target_sheet}_{batch_id}.xlsx"
        output_filepath = os.path.join(EXPORT_DIR, output_filename)
        wb_out.save(output_filepath)

        BATCH_CACHE[batch_id] = {
            "sheet_name": target_sheet,
            "rows": raw_rows_for_sync
        }

        return jsonify({
            "status": "success",
            "batch_id": batch_id,
            "sheet_name": target_sheet,
            "download_url": f"/api/download/{output_filename}",
            "summary": {
                "total_struk": len(order_order),
                "total_items": sum(len(v) for v in orders.values()),
                "total_gross": int(total_gross_nominal),
                "total_net": int(total_net_nominal)
            },
            "preview_rows": preview_rows
        })

    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/api/download/<filename>")
def download_file(filename):
    file_path = os.path.join(EXPORT_DIR, filename)
    if os.path.exists(file_path):
        return send_file(file_path, as_attachment=True, download_name=filename)
    return jsonify({"error": "File tidak ditemukan"}), 404

@app.route("/api/sync-google-sheets", methods=["POST"])
def sync_google_sheets():
    data = request.json or {}
    webhook_url = data.get("webhook_url")
    batch_id = data.get("batch_id")
    sheet_name = data.get("sheet_name", "Nov")

    if not webhook_url:
        return jsonify({"error": "Webhook URL diperlukan"}), 400

    batch_data = BATCH_CACHE.get(batch_id)
    if not batch_data:
        return jsonify({"error": "Data batch tidak ditemukan atau sudah kadaluarsa"}), 404

    payload = json.dumps({
        "sheet_name": sheet_name,
        "rows": batch_data["rows"]
    }).encode("utf-8")

    req = urllib.request.Request(
        webhook_url,
        data=payload,
        headers={"Content-Type": "application/json"}
    )

    try:
        with urllib.request.urlopen(req, timeout=30) as resp:
            resp_body = resp.read().decode("utf-8")
            return jsonify({"status": "success", "message": "Data berhasil dikirim ke Google Spreadsheet", "google_response": resp_body})
    except Exception as e:
        return jsonify({"error": f"Gagal menghubungi Google Apps Script: {str(e)}"}), 500

if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=True)
