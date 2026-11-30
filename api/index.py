import os
import re
import datetime
import uuid
import json
import tempfile
import urllib.request
from collections import defaultdict
from flask import Flask, render_template_string, request, jsonify, send_file
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

app = Flask(__name__)

TEMP_BASE = tempfile.gettempdir()
UPLOAD_DIR = os.path.join(TEMP_BASE, "wdf_uploads")
EXPORT_DIR = os.path.join(TEMP_BASE, "wdf_exports")
os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(EXPORT_DIR, exist_ok=True)

BATCH_CACHE = {}

# Webhook Apps Script resmi dari pengguna
DEFAULT_WEBHOOK_URL = "https://script.google.com/macros/s/AKfycbznS-ya3TvKPVfYJsXKNEp8FtdR9MpxbjO7K-DqXoPTv9modtgxeeutgwd_PTFke5puFA/exec"

HTML_TEMPLATE = """<!DOCTYPE html>
<html lang="id">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>FERNOVA SYSTEM — Otomatisasi POS, Frozen & Rekap Bulanan</title>
  <script src="https://cdn.tailwindcss.com"></script>
  <link href="https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap" rel="stylesheet">
  <style>
    body { font-family: 'Plus Jakarta Sans', sans-serif; }
  </style>
</head>
<body class="bg-slate-50 text-slate-800 min-h-screen">

  <header class="bg-white border-b border-slate-200 sticky top-0 z-30 shadow-sm">
    <div class="max-w-6xl mx-auto px-4 py-4 flex items-center justify-between">
      <div class="flex items-center space-x-3">
        <div class="w-10 h-10 bg-gradient-to-tr from-indigo-600 via-indigo-700 to-violet-600 rounded-xl flex items-center justify-center text-white font-black text-xl shadow-md shadow-indigo-200 tracking-wider">
          F
        </div>
        <div>
          <div class="flex items-center space-x-2">
            <h1 class="font-black text-lg text-slate-900 leading-tight tracking-tight">FERNOVA SYSTEM</h1>
            <span class="px-1.5 py-0.5 text-[10px] font-extrabold bg-indigo-100 text-indigo-700 rounded uppercase tracking-wider">v2.5</span>
          </div>
          <p class="text-xs text-slate-500">Sistem Otomatisasi POS Kasir, Rekap Bulanan & Frozen Intelligence</p>
        </div>
      </div>
      <div class="flex items-center space-x-2">
        <span class="inline-flex items-center px-3 py-1 rounded-full text-xs font-semibold bg-sky-100 text-sky-800 border border-sky-200">
          <span class="mr-1">❄️</span> Sistem Frozen Otomatis Aktif
        </span>
        <span class="inline-flex items-center px-3 py-1 rounded-full text-xs font-semibold bg-emerald-100 text-emerald-800 border border-emerald-200">
          <span class="w-2 h-2 mr-1.5 bg-emerald-500 rounded-full animate-pulse"></span>
          Terhubung ke Google Sheets
        </span>
      </div>
    </div>
  </header>

  <main class="max-w-6xl mx-auto px-4 py-8 space-y-8">
    
    <div class="bg-white rounded-2xl border border-slate-200 p-6 md:p-8 shadow-sm">
      <div class="max-w-xl mx-auto text-center space-y-2 mb-6">
        <h2 class="text-2xl font-bold text-slate-900">Upload File Riwayat Transaksi Kasir</h2>
        <p class="text-sm text-slate-500">Bisa upload 1 file outlet atau pilih beberapa file sekaligus (Depok + Kelapa Gading / Frozen) untuk digabungkan otomatis.</p>
      </div>

      <!-- Banner Sistem Frozen Kelapa Gading FERNOVA -->
      <div class="max-w-xl mx-auto mb-6 p-4 rounded-xl bg-gradient-to-r from-sky-50 via-indigo-50/50 to-purple-50/30 border border-sky-200 flex items-start space-x-3 text-left">
        <div class="text-2xl">❄️</div>
        <div class="text-xs text-slate-700 leading-relaxed">
          <span class="font-bold text-indigo-950 block text-sm mb-1">FERNOVA Frozen & Branch Intelligence Engine</span>
          Sistem secara cerdas memeriksa seluruh produk berawalan <strong>Frozen</strong> atau transaksi <strong>Kelapa Gading</strong>, mencocokkan total bruto per faktur ke ledger <em>Report Penjualan Frozen</em> (Nov & Okt) untuk memetakan nama cabang NAV asli (seperti <em>NAV Blok M, NAV Citraland, NAV Artha Gading, NAV Buah Batu Bandung</em>, dll). Transaksi Kelapa Gading ditaruh rapi di bawah dengan 3 baris pemisah kosong.
        </div>
      </div>

      <form id="uploadForm" class="max-w-xl mx-auto space-y-5">
        <div id="dropZone" class="border-2 border-dashed border-indigo-200 hover:border-indigo-400 bg-indigo-50/30 hover:bg-indigo-50/60 rounded-2xl p-8 text-center transition cursor-pointer">
          <input type="file" id="fileInput" name="file" accept=".xlsx" multiple class="hidden">
          <div class="w-14 h-14 bg-indigo-100 text-indigo-600 rounded-full flex items-center justify-center mx-auto mb-3 shadow-inner">
            <svg class="w-7 h-7" fill="none" stroke="currentColor" viewBox="0 0 24 24">
              <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M7 16a4 4 0 01-.88-7.903A5 5 0 1115.9 6L16 6a5 5 0 011 9.9M15 13l-3-3m0 0l-3 3m3-3v12" />
            </svg>
          </div>
          <p id="fileNameDisplay" class="font-semibold text-slate-700 text-base">Klik untuk memilih file Excel atau tarik ke sini</p>
          <p class="text-xs text-slate-400 mt-1">Bisa pilih file POS Depok + Kelapa Gading sekaligus (.xlsx)</p>
        </div>

        <div>
          <label class="block text-xs font-semibold text-slate-700 mb-1">Target Nama Sheet di Master Spreadsheet</label>
          <select id="sheetName" name="sheet_name" class="w-full bg-slate-50 border border-slate-200 rounded-xl px-3 py-2.5 text-sm font-medium focus:outline-none focus:ring-2 focus:ring-indigo-500">
            <option value="Nov" selected>Nov (November)</option>
            <option value="Okt">Okt (Oktober)</option>
            <option value="Des">Des (Desember)</option>
            <option value="Jan">Jan (Januari)</option>
            <option value="Feb">Feb (Februari)</option>
            <option value="Mar">Mar (Maret)</option>
            <option value="April">April</option>
            <option value="Mei">Mei</option>
            <option value="Juni">Juni</option>
            <option value="Juli">Juli</option>
            <option value="Agust">Agust (Agustus)</option>
            <option value="Sept">Sept (September)</option>
          </select>
          <p class="text-[11px] text-slate-400 mt-1">Diskon, pajak, dan rekening bank dihitung otomatis berdasarkan jenis transaksi dan outlet.</p>
        </div>

        <button type="submit" id="btnProses" class="w-full bg-indigo-600 hover:bg-indigo-700 text-white font-semibold py-3.5 px-6 rounded-xl shadow-md shadow-indigo-200 transition flex items-center justify-center space-x-2">
          <span>Olah Data & Buat Rumus Otomatis</span>
        </button>
      </form>
    </div>

    <div id="loadingState" class="hidden text-center py-10">
      <div class="inline-block animate-spin rounded-full h-10 w-10 border-4 border-indigo-500 border-t-transparent"></div>
      <p class="mt-3 text-sm font-semibold text-slate-600">Sedang mencocokkan transaksi Frozen & menyusun formula...</p>
    </div>

    <div id="resultSection" class="hidden space-y-6">
      
      <div class="grid grid-cols-2 lg:grid-cols-5 gap-4">
        <div class="bg-white p-5 rounded-2xl border border-slate-200 shadow-sm">
          <p class="text-xs font-medium text-slate-500">Total Transaksi</p>
          <p id="statStruk" class="text-2xl font-bold text-slate-900 mt-1">0</p>
          <span class="text-[11px] text-slate-400">Total struk gabungan</span>
        </div>
        <div class="bg-white p-5 rounded-2xl border border-slate-200 shadow-sm">
          <p class="text-xs font-medium text-slate-500">Transaksi Depok</p>
          <p id="statDepok" class="text-2xl font-bold text-indigo-600 mt-1">0</p>
          <span class="text-[11px] text-slate-400">Reguler / Atas</span>
        </div>
        <div class="bg-white p-5 rounded-2xl border border-sky-200 bg-sky-50/30 shadow-sm">
          <p class="text-xs font-medium text-sky-700 flex items-center"><span class="mr-1">❄️</span> Frozen KG</p>
          <p id="statFrozen" class="text-2xl font-bold text-sky-800 mt-1">0</p>
          <span id="statFrozenGross" class="text-[11px] text-sky-600 font-semibold">Rp 0</span>
        </div>
        <div class="bg-white p-5 rounded-2xl border border-slate-200 shadow-sm">
          <p class="text-xs font-medium text-slate-500">Gross Sales (Kotor)</p>
          <p id="statGross" class="text-2xl font-bold text-indigo-600 mt-1">Rp 0</p>
          <span class="text-[11px] text-slate-400">Baris 5 Rumus =SUM</span>
        </div>
        <div class="bg-white p-5 rounded-2xl border border-slate-200 shadow-sm">
          <p class="text-xs font-medium text-slate-500">Net Sales (Bersih)</p>
          <p id="statNet" class="text-2xl font-bold text-emerald-600 mt-1">Rp 0</p>
          <span class="text-[11px] text-slate-400">Setelah diskon & pajak</span>
        </div>
      </div>

      <div class="bg-gradient-to-r from-slate-900 to-indigo-950 text-white rounded-2xl p-6 md:p-8 shadow-lg">
        <div class="flex flex-col md:flex-row items-center justify-between gap-6">
          <div class="space-y-1 text-center md:text-left">
            <h3 class="text-xl font-bold">Hasil Rekap Siap dengan Formula Presisi!</h3>
            <p class="text-sm text-slate-300">Setiap tipe transaksi telah dipetakan rumus diskon, pajak, dan rekening banknya secara otomatis.</p>
          </div>
          <div class="flex flex-col sm:flex-row items-center gap-3 w-full md:w-auto">
            <a id="btnDownload" href="#" class="w-full sm:w-auto text-center bg-white hover:bg-slate-100 text-slate-900 font-bold px-6 py-3 rounded-xl shadow transition flex items-center justify-center space-x-2">
              <svg class="w-5 h-5 text-indigo-600" fill="none" stroke="currentColor" viewBox="0 0 24 24">
                <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-4l-4 4m0 0l-4-4m4 4V4"/>
              </svg>
              <span>Download Excel (.xlsx)</span>
            </a>
            <button id="btnOpenSyncModal" class="w-full sm:w-auto text-center bg-emerald-500 hover:bg-emerald-600 text-white font-bold px-6 py-3 rounded-xl shadow transition flex items-center justify-center space-x-2">
              <svg class="w-5 h-5" fill="none" stroke="currentColor" viewBox="0 0 24 24">
                <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M7 16a4 4 0 01-.88-7.903A5 5 0 1115.9 6L16 6a5 5 0 011 9.9M9 19l3 3m0 0l3-3m-3 3V10"/>
              </svg>
              <span>Kirim Langsung ke Google Sheets</span>
            </button>
          </div>
        </div>
      </div>

      <div class="bg-white rounded-2xl border border-slate-200 overflow-hidden shadow-sm">
        <div class="px-6 py-4 border-b border-slate-200 flex items-center justify-between">
          <div>
            <h4 class="font-bold text-slate-800">Preview Data Hasil Rekap</h4>
            <p class="text-xs text-slate-400">Menampilkan sampel baris dari Depok dan Kelapa Gading (Frozen)</p>
          </div>
          <span class="text-xs px-2.5 py-1 bg-slate-100 font-semibold rounded-lg text-slate-600">Urut Kronologis Ascending</span>
        </div>
        <div class="overflow-x-auto">
          <table class="w-full text-left text-xs border-collapse">
            <thead class="bg-slate-50 text-slate-600 font-semibold border-b border-slate-200">
              <tr>
                <th class="p-3">Faktur</th>
                <th class="p-3">Tanggal</th>
                <th class="p-3">Outlet</th>
                <th class="p-3">Customer</th>
                <th class="p-3">Produk</th>
                <th class="p-3 text-right">Qty</th>
                <th class="p-3 text-right">Harga Satuan</th>
                <th class="p-3 text-right">Formula Harga</th>
                <th class="p-3 text-right">Gross Sales</th>
                <th class="p-3 text-right">Disc</th>
                <th class="p-3 text-right">Tax</th>
                <th class="p-3 text-right">Net Sales</th>
                <th class="p-3 text-center">Rekening</th>
              </tr>
            </thead>
            <tbody id="previewTableBody" class="divide-y divide-slate-100 text-slate-700">
            </tbody>
          </table>
        </div>
      </div>

    </div>

    <div id="syncModal" class="hidden fixed inset-0 bg-slate-900/60 backdrop-blur-sm z-50 flex items-center justify-center p-4">
      <div class="bg-white rounded-2xl max-w-lg w-full p-6 shadow-2xl space-y-4">
        <div class="flex items-center justify-between border-b pb-3">
          <h3 class="font-bold text-lg text-slate-900">Kirim Otomatis ke Google Sheets</h3>
          <button id="btnCloseModal" class="text-slate-400 hover:text-slate-600">&times;</button>
        </div>
        
        <p class="text-xs text-slate-500 leading-relaxed">
          Data dan seluruh rumus akan otomatis ditulis langsung ke Google Spreadsheet online Anda melalui Webhook Apps Script resmi.
        </p>

        <div class="space-y-3">
          <div>
            <label class="block text-xs font-semibold text-slate-700 mb-1">Webhook URL Google Apps Script:</label>
            <input type="text" id="webhookUrl" value="https://script.google.com/macros/s/AKfycbznS-ya3TvKPVfYJsXKNEp8FtdR9MpxbjO7K-DqXoPTv9modtgxeeutgwd_PTFke5puFA/exec" class="w-full text-xs p-2.5 bg-slate-50 border border-slate-300 rounded-xl focus:ring-2 focus:ring-indigo-500 font-mono text-slate-600">
            <span class="inline-flex items-center mt-1 text-[11px] text-emerald-600 font-medium">
              <svg class="w-3.5 h-3.5 mr-1" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M5 13l4 4L19 7"/></svg>
              URL Resmi Apps Script Terpasang (Siap Kirim)
            </span>
          </div>
        </div>

        <div class="flex justify-end space-x-2 pt-2">
          <button id="btnCancelModal" class="px-4 py-2 text-xs font-semibold text-slate-600 hover:bg-slate-100 rounded-xl">Batal</button>
          <button id="btnExecuteSync" class="px-5 py-2 text-xs font-semibold bg-emerald-600 hover:bg-emerald-700 text-white rounded-xl shadow flex items-center space-x-1.5">
            <span id="btnSyncText">Kirim Sekarang</span>
          </button>
        </div>
      </div>
    </div>

    <footer class="pt-8 pb-12 text-center text-xs text-slate-400 border-t border-slate-200 mt-12 space-y-2">
      <div class="flex items-center justify-center space-x-2">
        <span class="w-2 h-2 rounded-full bg-indigo-500 animate-pulse"></span>
        <span class="font-black text-slate-800 tracking-wider">FERNOVA SYSTEM</span>
        <span>•</span>
        <span class="text-slate-500 font-medium">Financial & POS Intelligence Ecosystem</span>
      </div>
      <p class="text-[11px] text-slate-400">© 2026 FERNOVA System. Developed for WDF Financial & POS Automation.</p>
    </footer>

  </main>

  <script>
    const dropZone = document.getElementById('dropZone');
    const fileInput = document.getElementById('fileInput');
    const fileNameDisplay = document.getElementById('fileNameDisplay');
    const uploadForm = document.getElementById('uploadForm');
    const loadingState = document.getElementById('loadingState');
    const resultSection = document.getElementById('resultSection');

    function updateFileNames(files) {
      if (files.length === 1) {
        fileNameDisplay.textContent = files[0].name;
      } else if (files.length > 1) {
        fileNameDisplay.textContent = `${files.length} file dipilih: ` + Array.from(files).map(f => f.name).join(', ');
      }
    }

    dropZone.addEventListener('click', () => fileInput.click());
    dropZone.addEventListener('dragover', (e) => { e.preventDefault(); dropZone.classList.add('bg-indigo-100/60'); });
    dropZone.addEventListener('dragleave', () => dropZone.classList.remove('bg-indigo-100/60'));
    dropZone.addEventListener('drop', (e) => {
      e.preventDefault();
      dropZone.classList.remove('bg-indigo-100/60');
      if (e.dataTransfer.files.length > 0) {
        fileInput.files = e.dataTransfer.files;
        updateFileNames(e.dataTransfer.files);
      }
    });

    fileInput.addEventListener('change', () => {
      if (fileInput.files.length > 0) {
        updateFileNames(fileInput.files);
      }
    });

    uploadForm.addEventListener('submit', async (e) => {
      e.preventDefault();
      if (!fileInput.files.length) {
        alert('Silakan pilih minimal satu file Excel!');
        return;
      }

      const formData = new FormData();
      for (let i = 0; i < fileInput.files.length; i++) {
        formData.append('file', fileInput.files[i]);
      }
      formData.append('sheet_name', document.getElementById('sheetName').value);

      loadingState.classList.remove('hidden');
      resultSection.classList.add('hidden');

      try {
        const resp = await fetch('/api/process', {
          method: 'POST',
          body: formData
        });
        
        const text = await resp.text();
        let data;
        try {
          data = JSON.parse(text);
        } catch (jsonErr) {
          throw new Error('Server mengembalikan respon tidak valid (Status ' + resp.status + ')');
        }

        loadingState.classList.add('hidden');

        if (!resp.ok) {
          alert('Error: ' + (data.error || 'Gagal memproses file'));
          return;
        }

        document.getElementById('statStruk').textContent = data.summary.total_struk.toLocaleString();
        if (document.getElementById('statDepok')) {
          document.getElementById('statDepok').textContent = (data.summary.total_depok || 0).toLocaleString();
        }
        if (document.getElementById('statFrozen')) {
          document.getElementById('statFrozen').textContent = (data.summary.total_frozen || 0).toLocaleString();
        }
        if (document.getElementById('statFrozenGross')) {
          document.getElementById('statFrozenGross').textContent = 'Rp ' + (data.summary.total_frozen_gross || 0).toLocaleString();
        }
        document.getElementById('statGross').textContent = 'Rp ' + data.summary.total_gross.toLocaleString();
        document.getElementById('statNet').textContent = 'Rp ' + data.summary.total_net.toLocaleString();
        document.getElementById('btnDownload').href = data.download_param || data.download_url;

        const tbody = document.getElementById('previewTableBody');
        tbody.innerHTML = '';
        data.preview_rows.forEach(row => {
          const tr = document.createElement('tr');
          if (row.is_divider) {
            tr.className = 'bg-sky-900 text-white font-bold text-center';
            tr.innerHTML = `<td colspan="13" class="py-2.5 text-xs tracking-wider uppercase">${row.title}</td>`;
          } else {
            tr.className = row.is_first_in_struk ? (row.is_frozen ? 'bg-sky-50/40 font-medium' : 'bg-indigo-50/20 font-medium') : '';
            let custBadge = '';
            if (row.is_frozen || row.customer.startsWith('NAV') && row.customer !== 'NAV Depok') {
              custBadge = `<span class="inline-flex items-center px-2 py-0.5 rounded text-[11px] font-bold bg-sky-100 text-sky-800 border border-sky-300">❄️ ${row.customer}</span>`;
            } else if (row.customer === 'NAV Depok') {
              custBadge = `<span class="px-2 py-0.5 rounded text-[11px] font-semibold bg-indigo-100 text-indigo-800">${row.customer}</span>`;
            } else if (row.customer === 'CASH') {
              custBadge = `<span class="px-2 py-0.5 rounded text-[11px] font-semibold bg-emerald-100 text-emerald-800">${row.customer}</span>`;
            } else {
              custBadge = `<span class="px-2 py-0.5 rounded text-[11px] font-semibold bg-blue-100 text-blue-800">${row.customer}</span>`;
            }

            tr.innerHTML = `
              <td class="p-3 font-mono text-xs">${row.struk}</td>
              <td class="p-3 whitespace-nowrap">${row.tanggal}</td>
              <td class="p-3 whitespace-nowrap">${row.outlet}</td>
              <td class="p-3 whitespace-nowrap">${custBadge}</td>
              <td class="p-3">${row.produk}</td>
              <td class="p-3 text-right">${row.qty}</td>
              <td class="p-3 text-right">${row.harga_satuan.toLocaleString()}</td>
              <td class="p-3 text-right font-mono text-slate-500">${row.formula_harga}</td>
              <td class="p-3 text-right font-mono">${row.formula_gross || '-'}</td>
              <td class="p-3 text-right font-mono">${row.formula_disc || '-'}</td>
              <td class="p-3 text-right font-mono">${row.formula_tax || '-'}</td>
              <td class="p-3 text-right font-mono font-semibold">${row.formula_net || '-'}</td>
              <td class="p-3 text-center text-xs font-semibold text-slate-600">${row.rekening || '-'}</td>
            `;
          }
          tbody.appendChild(tr);
        });

        resultSection.classList.remove('hidden');
        window.currentProcessedData = data;

      } catch (err) {
        loadingState.classList.add('hidden');
        alert('Terjadi kesalahan saat mengolah file: ' + err.message);
      }
    });

    const syncModal = document.getElementById('syncModal');
    document.getElementById('btnOpenSyncModal').addEventListener('click', () => syncModal.classList.remove('hidden'));
    document.getElementById('btnCloseModal').addEventListener('click', () => syncModal.classList.add('hidden'));
    document.getElementById('btnCancelModal').addEventListener('click', () => syncModal.classList.add('hidden'));

    document.getElementById('btnExecuteSync').addEventListener('click', async () => {
      let url = document.getElementById('webhookUrl').value.trim();
      const defaultWebhook = 'https://script.google.com/macros/s/AKfycbznS-ya3TvKPVfYJsXKNEp8FtdR9MpxbjO7K-DqXoPTv9modtgxeeutgwd_PTFke5puFA/exec';
      
      // Deteksi jika pengguna memasukkan link docs.google.com/spreadsheets
      if (!url || url.includes('docs.google.com/spreadsheets')) {
        url = defaultWebhook;
        document.getElementById('webhookUrl').value = url;
      }

      if (!window.currentProcessedData) {
        alert('Belum ada data yang diproses.');
        return;
      }

      const btn = document.getElementById('btnExecuteSync');
      const btnText = document.getElementById('btnSyncText');
      btn.disabled = true;
      btnText.textContent = 'Sedang Mengirim ke Google Spreadsheet...';

      try {
        const resp = await fetch('/api/sync-google-sheets', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            webhook_url: url,
            batch_id: window.currentProcessedData.batch_id,
            sheet_name: window.currentProcessedData.sheet_name,
            rows: window.currentProcessedData.rows
          })
        });
        const res = await resp.json();
        btn.disabled = false;
        btnText.textContent = 'Kirim Sekarang';

        if (resp.ok && res.status === 'success') {
          alert('FERNOVA SYSTEM: Berhasil! Seluruh data transaksi dan rumusnya sudah otomatis masuk ke Google Spreadsheet Anda!');
          syncModal.classList.add('hidden');
        } else {
          alert('Gagal mengirim ke Google Sheets: ' + (res.message || res.error || 'Unknown error'));
        }
      } catch (e) {
        btn.disabled = false;
        btnText.textContent = 'Kirim Sekarang';
        alert('Error sinkronisasi: ' + e.message);
      }
    });
  </script>
</body>
</html>
"""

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
        outlet_upper = item.get("outlet", "").upper()
        prod_lower = item.get("produk", "").lower()
        pelanggan_lower = item.get("pelanggan", "").lower()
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

def parse_frozen_report_file(wb):
    f_map = {}
    summary_ws = None
    for name in wb.sheetnames:
        if "summary" in name.lower():
            summary_ws = wb[name]
            break
    if not summary_ws:
        summary_ws = wb.active

    for r in range(1, summary_ws.max_row + 1):
        val_b = summary_ws.cell(r, 2).value
        val_c = summary_ws.cell(r, 3).value
        if val_b and val_c:
            cust_str = str(val_b).strip()
            if cust_str.lower().startswith("nav"):
                gross_clean = 0
                if isinstance(val_c, (int, float)):
                    gross_clean = float(val_c)
                else:
                    digits = re.sub(r"[^\d]", "", str(val_c))
                    if digits:
                        gross_clean = float(digits)
                if gross_clean > 0:
                    f_map[int(gross_clean)] = cust_str
    return f_map

def execute_process_file():
    uploaded_files = request.files.getlist("file")
    if not uploaded_files or uploaded_files[0].filename == "":
        return jsonify({"error": "File tidak ditemukan dalam request"}), 400

    target_sheet = request.form.get("sheet_name", "Nov").strip()
    batch_id = str(uuid.uuid4())[:8]

    orders = defaultdict(list)
    order_order = []
    dynamic_frozen_map = {}

    try:
        for file in uploaded_files:
            if not file.filename:
                continue
            raw_path = os.path.join(UPLOAD_DIR, f"{batch_id}_{file.filename}")
            file.save(raw_path)

            wb_raw = openpyxl.load_workbook(raw_path, data_only=True)
            ws_raw = wb_raw.active

            # Cek apakah ini file Report Penjualan Frozen (punya sheet summary atau tanpa kolom No. Struk)
            is_frozen_report = any("summary" in name.lower() for name in wb_raw.sheetnames)
            first_row_vals = [str(ws_raw.cell(1, col).value or "") for col in range(1, 10)]

            if is_frozen_report or ("No. Struk" not in first_row_vals and "Tanggal" not in first_row_vals):
                parsed_f = parse_frozen_report_file(wb_raw)
                if parsed_f:
                    dynamic_frozen_map.update(parsed_f)
                continue

            headers = {}
            for col in range(1, ws_raw.max_column + 1):
                val = ws_raw.cell(row=1, column=col).value
                if val:
                    headers[str(val).strip()] = col

            col_struk    = headers.get("No. Struk", 1)
            col_tanggal  = headers.get("Tanggal", 2)
            col_jam      = headers.get("Jam", 3)
            col_outlet   = headers.get("Nama Outlet", 4)
            col_pelanggan= headers.get("Nama Pelanggan", 6)
            col_produk   = headers.get("Produk", 7)
            col_qty      = headers.get("Jumlah Produk", 9)
            col_harga    = headers.get("Harga Per Produk", 11)
            col_disc_p   = headers.get("Diskon Produk", 14)
            col_disc_t   = headers.get("Diskon Transaksi", 16)
            col_tax      = headers.get("Pajak", 20)
            col_kode_byr = headers.get("Kode Pembayaran", 23)
            col_metode   = headers.get("Metode Pembayaran", 24)

            for r in range(2, ws_raw.max_row + 1):
                struk = ws_raw.cell(row=r, column=col_struk).value
                if not struk:
                    continue
                struk = str(struk).strip()
                if struk not in orders:
                    order_order.append(struk)

                outlet_val = str(ws_raw.cell(row=r, column=col_outlet).value or "WDF DEPOK").strip()
                row_data = {
                    "struk": struk,
                    "tanggal": str(ws_raw.cell(row=r, column=col_tanggal).value or ""),
                    "jam": str(ws_raw.cell(row=r, column=col_jam).value or ""),
                    "outlet": outlet_val,
                    "pelanggan": str(ws_raw.cell(row=r, column=col_pelanggan).value or "").strip(),
                    "produk": str(ws_raw.cell(row=r, column=col_produk).value or "").strip(),
                    "qty": float(ws_raw.cell(row=r, column=col_qty).value or 1),
                    "harga_satuan": float(ws_raw.cell(row=r, column=col_harga).value or 0),
                    "disc_produk": float(ws_raw.cell(row=r, column=col_disc_p).value or 0),
                    "disc_transaksi": float(ws_raw.cell(row=r, column=col_disc_t).value or 0),
                    "raw_pajak": float(ws_raw.cell(row=r, column=col_tax).value or 0),
                    "kode_bayar": str(ws_raw.cell(row=r, column=col_kode_byr).value or "").strip(),
                    "metode_bayar": str(ws_raw.cell(row=r, column=col_metode).value or "").strip()
                }
                orders[struk].append(row_data)

        # Pisahkan transaksi menjadi 2 kelompok:
        # 1. Kelompok WDF Depok & Reguler (dine-in, takeaway, cash, transfer, semanggi, bali)
        # 2. Kelompok WDF Kelapa Gading & Frozen (berada di bawah WDF Depok dengan 3 baris pemisah)
        depok_struks = [s for s in order_order if not is_kelapa_gading_struk(orders[s])]
        kg_struks = [s for s in order_order if is_kelapa_gading_struk(orders[s])]

        # Urutkan masing-masing kelompok secara kronologis (tanggal & jam ascending)
        depok_struks = sorted(depok_struks, key=lambda s: extract_sort_key(s, orders))
        kg_struks = sorted(kg_struks, key=lambda s: extract_sort_key(s, orders))

        struk_groups = []
        if depok_struks:
            struk_groups.append(("DEPOK", depok_struks))
        if kg_struks:
            struk_groups.append(("KELAPA_GADING", kg_struks))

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

        for group_idx, (group_type, struk_list) in enumerate(struk_groups):
            if group_idx > 0:
                # 3 baris kosong pemisah antara WDF Depok dan WDF Kelapa Gading
                curr_row += 3
                raw_rows_for_sync.extend([[""] * 20, [""] * 20, [""] * 20])
                preview_rows.append({
                    "is_divider": True,
                    "title": "--- Pemisah 3 Baris Kosong: Kelompok Transaksi Frozen Kelapa Gading ---"
                })

            group_preview_count = 0
            for struk in struk_list:
                items = orders[struk]
                first_row_inv = curr_row
                last_row_inv = curr_row + len(items) - 1

                first_item = items[0]
                outlet_str = first_item["outlet"]
                outlet_upper = outlet_str.upper()
                kode_byr_lower = first_item["kode_bayar"].lower()
                metode_byr_upper = first_item["metode_bayar"].upper()
                pelanggan_str = first_item["pelanggan"]
                first_prod_lower = first_item["produk"].lower()

                is_kelapa_gading = ("KELAPA GADING" in outlet_upper) or ("frozen" in first_prod_lower) or any("frozen" in str(it.get("produk", "")).lower() for it in items)
                is_semanggi = ("SEMANGGI" in outlet_upper) or ("mall semanggi" in pelanggan_str.lower())
                is_bali = ("BALI" in outlet_upper)
                is_cash = (metode_byr_upper == "CASH") or ("cash" in kode_byr_lower)
                is_transfer = (metode_byr_upper == "TRANSFER") or ("tf" in kode_byr_lower) or ("wdf" in kode_byr_lower)
                is_nav_general = ("nav" in kode_byr_lower) or ("nav" in first_prod_lower) or ("nav" in pelanggan_str.lower())

                inv_gross_nominal = sum(it["qty"] * it["harga_satuan"] for it in items)
                raw_explicit_disc = sum(it["disc_produk"] + it["disc_transaksi"] for it in items)

                if is_kelapa_gading:
                    if pelanggan_str and "nav" in pelanggan_str.lower() and pelanggan_str.lower() != "nav kelapa gading":
                        customer_name = pelanggan_str
                    else:
                        # Cocokkan nama cabang dari Report Penjualan Frozen (berdasarkan nominal bruto faktur)
                        gross_key = int(round(inv_gross_nominal))
                        is_nov = target_sheet.lower().startswith("nov")
                        if is_nov:
                            matched_cust = dynamic_frozen_map.get(gross_key) or BUILTIN_FROZEN_NOV_MAP.get(gross_key) or BUILTIN_FROZEN_OKT_MAP.get(gross_key)
                        else:
                            matched_cust = dynamic_frozen_map.get(gross_key) or BUILTIN_FROZEN_OKT_MAP.get(gross_key) or BUILTIN_FROZEN_NOV_MAP.get(gross_key)

                        if matched_cust:
                            customer_name = matched_cust
                        elif pelanggan_str:
                            customer_name = f"NAV {pelanggan_str}"
                        else:
                            customer_name = "NAV Kelapa Gading"
                    transaction_type = "KELAPA_GADING"
                    rekening_label = "Rek PT"

                elif is_semanggi:
                    customer_name = "Mall Semanggi"
                    transaction_type = "MALL_SEMANGGI"
                    rekening_label = "Rek BRI/Mandiri"

                elif is_bali:
                    customer_name = "Bu Vivi Sovia"
                    transaction_type = "BALI"
                    rekening_label = "Rek BCA"

                elif is_cash:
                    customer_name = "CASH"
                    transaction_type = "CASH"
                    rekening_label = "Dana Tunai"

                elif is_transfer:
                    customer_name = "TRANSFER"
                    transaction_type = "TRANSFER"
                    rekening_label = "Rek BCA"

                elif is_nav_general or ("DEPOK" in outlet_upper):
                    customer_name = "NAV Depok"
                    transaction_type = "NAV_DEPOK"
                    rekening_label = "Rek PT"

                else:
                    customer_name = pelanggan_str or first_item["kode_bayar"] or first_item["metode_bayar"] or "OTHER"
                    transaction_type = "GENERAL"
                    rekening_label = "Rek PT"

                if transaction_type == "NAV_DEPOK":
                    disc_formula_str = f"=J{curr_row}*20%"
                    inv_disc_nominal = inv_gross_nominal * 0.20
                    tax_formula_str = "0"
                    inv_tax_nominal = 0.0

                elif transaction_type == "MALL_SEMANGGI":
                    disc_formula_str = f"=J{curr_row}*25%"
                    inv_disc_nominal = inv_gross_nominal * 0.25
                    tax_formula_str = "0"
                    inv_tax_nominal = 0.0

                elif transaction_type == "KELAPA_GADING":
                    disc_formula_str = "0"
                    inv_disc_nominal = 0.0
                    tax_formula_str = "0"
                    inv_tax_nominal = 0.0

                elif transaction_type in ["CASH", "TRANSFER"]:
                    if raw_explicit_disc > 0:
                        disc_formula_str = str(int(raw_explicit_disc))
                        inv_disc_nominal = raw_explicit_disc
                    else:
                        disc_formula_str = "0"
                        inv_disc_nominal = 0.0
                    tax_formula_str = f"=J{curr_row}*10%"
                    inv_tax_nominal = (inv_gross_nominal - inv_disc_nominal) * 0.10

                else:
                    disc_formula_str = "0"
                    inv_disc_nominal = 0.0
                    tax_formula_str = "0"
                    inv_tax_nominal = 0.0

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
                    admin_formula_str = ""

                    if idx == 0:
                        formula_gross = f"=SUM(I{r})" if first_row_inv == last_row_inv else f"=SUM(I{first_row_inv}:I{last_row_inv})"
                        ws_out[f"J{r}"] = formula_gross

                        formula_disc = disc_formula_str
                        if formula_disc == "0":
                            ws_out[f"K{r}"] = 0.0
                        else:
                            ws_out[f"K{r}"] = formula_disc

                        formula_tax = tax_formula_str
                        if formula_tax == "0":
                            ws_out[f"L{r}"] = 0.0
                        else:
                            ws_out[f"L{r}"] = formula_tax

                        formula_net = f"=J{r}-K{r}+L{r}"
                        ws_out[f"M{r}"] = formula_net
                        ws_out[f"N{r}"] = item["tanggal"]

                        if transaction_type == "CASH":
                            ws_out[f"O{r}"] = f"=M{r}"
                        elif transaction_type in ["TRANSFER", "BALI"]:
                            ws_out[f"P{r}"] = f"=M{r}"
                        elif transaction_type == "MALL_SEMANGGI":
                            admin_formula_str = f"=(M{r}*25%)+(M{r}*0.781%)"
                            ws_out[f"S{r}"] = admin_formula_str
                            ws_out[f"R{r}"] = f"=M{r}-S{r}"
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
                        f"=M{r}" if (idx == 0 and transaction_type == "CASH") else "",
                        f"=M{r}" if (idx == 0 and transaction_type in ["TRANSFER", "BALI"]) else "",
                        f"=M{r}" if (idx == 0 and transaction_type not in ["CASH", "TRANSFER", "BALI", "MALL_SEMANGGI"]) else "",
                        f"=M{r}-S{r}" if (idx == 0 and transaction_type == "MALL_SEMANGGI") else "",
                        admin_formula_str if idx == 0 else "",
                        ""
                    ]
                    raw_rows_for_sync.append(row_sync)

                    if group_preview_count < 12:
                        preview_rows.append({
                            "is_divider": False,
                            "is_first_in_struk": (idx == 0),
                            "struk": item["struk"],
                            "tanggal": item["tanggal"],
                            "outlet": item["outlet"],
                            "customer": customer_name,
                            "is_frozen": is_kelapa_gading,
                            "produk": item["produk"],
                            "qty": item["qty"],
                            "harga_satuan": item["harga_satuan"],
                            "formula_harga": f"=G{r}*H{r}",
                            "formula_gross": formula_gross,
                            "formula_disc": formula_disc if formula_disc != "0" else "0",
                            "formula_tax": formula_tax if formula_tax != "0" else "0",
                            "formula_net": formula_net,
                            "rekening": rekening_label if idx == 0 else ""
                        })
                        group_preview_count += 1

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

        output_filename = f"FERNOVA_Rekap_{target_sheet}_{batch_id}.xlsx"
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
            "download_param": f"/?download={output_filename}",
            "summary": {
                "total_struk": len(order_order),
                "total_items": sum(len(v) for v in orders.values()),
                "total_gross": int(total_gross_nominal),
                "total_net": int(total_net_nominal),
                "total_depok": len(depok_struks),
                "total_frozen": len(kg_struks),
                "total_frozen_gross": int(sum(sum(it["qty"] * it["harga_satuan"] for it in orders[s]) for s in kg_struks))
            },
            "preview_rows": preview_rows,
            "rows": raw_rows_for_sync
        })

    except Exception as e:
        return jsonify({"error": str(e)}), 500

def execute_sync():
    data = request.json or {}
    webhook_url = data.get("webhook_url") or DEFAULT_WEBHOOK_URL
    batch_id = data.get("batch_id")
    sheet_name = data.get("sheet_name", "Nov")
    rows = data.get("rows")

    # Validasi URL: jika user memasukkan link docs.google.com biasa atau kosong, gunakan DEFAULT_WEBHOOK_URL
    if not webhook_url or "docs.google.com/spreadsheets" in webhook_url:
        webhook_url = DEFAULT_WEBHOOK_URL

    if not rows and batch_id:
        batch_data = BATCH_CACHE.get(batch_id)
        if batch_data:
            rows = batch_data.get("rows")

    if not rows:
        return jsonify({"error": "Data batch tidak ditemukan atau sudah kadaluarsa. Silakan proses ulang file."}), 400

    payload = json.dumps({
        "sheet_name": sheet_name,
        "rows": rows
    }).encode("utf-8")

    req = urllib.request.Request(
        webhook_url,
        data=payload,
        headers={"Content-Type": "application/json"}
    )

    try:
        with urllib.request.urlopen(req, timeout=45) as resp:
            resp_body = resp.read().decode("utf-8")
            return jsonify({"status": "success", "message": "Data berhasil dikirim ke Google Spreadsheet", "google_response": resp_body})
    except Exception as e:
        return jsonify({"error": f"Gagal menghubungi Google Apps Script: {str(e)}"}), 500

def execute_download(filename):
    file_path = os.path.join(EXPORT_DIR, filename)
    if os.path.exists(file_path):
        return send_file(file_path, as_attachment=True, download_name=filename)
    return jsonify({"error": "File tidak ditemukan"}), 404

@app.route("/", methods=["GET", "POST"])
@app.route("/api", methods=["GET", "POST"])
@app.route("/api/index", methods=["GET", "POST"])
@app.route("/api/index.py", methods=["GET", "POST"])
@app.route("/api/process", methods=["GET", "POST"])
@app.route("/process", methods=["GET", "POST"])
@app.route("/api/sync-google-sheets", methods=["GET", "POST"])
@app.route("/sync-google-sheets", methods=["GET", "POST"])
def universal_handler():
    if request.method == "POST":
        if "file" in request.files or len(request.files) > 0:
            return execute_process_file()
        elif request.is_json:
            return execute_sync()

    dl_name = request.args.get("download")
    if not dl_name:
        orig_uri = request.headers.get("x-matched-path") or request.headers.get("x-vercel-matched-path") or request.path
        if "/download/" in orig_uri:
            dl_name = orig_uri.split("/download/")[-1]
    if dl_name:
        return execute_download(dl_name)

    return render_template_string(HTML_TEMPLATE)

@app.route("/api/download/<filename>")
@app.route("/download/<filename>")
def download_route(filename):
    return execute_download(filename)

@app.route("/api/sync-google-sheets", methods=["POST"])
@app.route("/sync-google-sheets", methods=["POST"])
def sync_route():
    return execute_sync()
    return execute_sync()

@app.errorhandler(404)
def handle_404(e):
    if request.method == "POST":
        if "file" in request.files or len(request.files) > 0:
            return execute_process_file()
        elif request.is_json and "webhook_url" in (request.json or {}):
            return execute_sync()
    if request.method == "GET" and not request.path.startswith("/api/download"):
        return render_template_string(HTML_TEMPLATE)
    return jsonify({"error": "Not found"}), 404

handler = app

if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=True)
