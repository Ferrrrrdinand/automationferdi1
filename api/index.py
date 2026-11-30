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

FERNOVA_LOGO_DATA_URI = "data:image/png;base64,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"

HTML_TEMPLATE = """<!DOCTYPE html>
<html lang="id">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>FERNOVA SYSTEM — Otomatisasi POS, Frozen & Rekap Bulanan</title>
  <script src="https://cdn.tailwindcss.com"></script>
  <link href="https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800;900&display=swap" rel="stylesheet">
  <style>
    body { font-family: 'Plus Jakarta Sans', sans-serif; }
    .bg-fern-gradient {
      background: linear-gradient(135deg, #0052D4 0%, #4364F7 50%, #00D2FF 100%);
    }
    .bg-fern-orange {
      background: linear-gradient(135deg, #FF7A00 0%, #FF5E36 50%, #EA580C 100%);
    }
    .text-glow-blue {
      text-shadow: 0 0 20px rgba(0, 210, 255, 0.4);
    }
    .border-fern-glow {
      box-shadow: 0 0 25px -5px rgba(0, 82, 212, 0.15), 0 0 15px -5px rgba(255, 94, 54, 0.1);
    }
  </style>
</head>
<body class="bg-[#F8FAFC] text-slate-800 min-h-screen">

  <!-- Top Accent Bar: Electric Blue via Cyan to Fiery Orange -->
  <div class="h-1.5 w-full bg-gradient-to-r from-[#0052D4] via-[#00D2FF] via-[#FFB703] to-[#FF5E36]"></div>

  <header class="bg-white/90 backdrop-blur-md border-b border-slate-200 sticky top-0 z-30 shadow-sm">
    <div class="max-w-6xl mx-auto px-4 py-3 flex items-center justify-between">
      <div class="flex items-center space-x-3.5">
        <div class="h-12 flex items-center">
          <img src="{{ logo_uri }}" alt="FERNOVA Logo" class="h-11 w-auto object-contain hover:scale-105 transition-transform">
        </div>
        <div>
          <div class="flex items-center space-x-2">
            <span class="font-black text-xl text-[#0B132B] tracking-wider leading-none">FERNOVA</span>
            <span class="px-2 py-0.5 text-[9px] font-black bg-gradient-to-r from-[#0052D4] to-[#00D2FF] text-white rounded uppercase tracking-widest shadow-sm">SYSTEM v2.5</span>
          </div>
          <p class="text-[10px] font-extrabold tracking-widest text-[#FF7A00] mt-0.5 uppercase">IDEAS • CRAFT • EVOLVE</p>
        </div>
      </div>
      <div class="flex items-center space-x-2">
        <span class="inline-flex items-center px-3 py-1 rounded-full text-xs font-bold bg-sky-50 text-[#0077B6] border border-sky-200 shadow-sm">
          <span class="mr-1.5 text-sm">❄️</span> Sistem Frozen Aktif
        </span>
        <span class="inline-flex items-center px-3 py-1 rounded-full text-xs font-bold bg-emerald-50 text-emerald-700 border border-emerald-200 shadow-sm">
          <span class="w-2 h-2 mr-1.5 bg-emerald-500 rounded-full animate-pulse"></span>
          Google Sheets Ready
        </span>
      </div>
    </div>
  </header>

  <main class="max-w-6xl mx-auto px-4 py-8 space-y-8">
    
    <div class="bg-white rounded-3xl border border-slate-200/90 p-6 md:p-9 shadow-sm border-fern-glow relative overflow-hidden">
      <!-- Ambient Glow Orbs -->
      <div class="absolute -top-16 -right-16 w-56 h-56 bg-gradient-to-bl from-blue-400/10 via-cyan-300/10 to-transparent rounded-full blur-2xl pointer-events-none"></div>
      <div class="absolute -bottom-16 -left-16 w-56 h-56 bg-gradient-to-tr from-orange-400/10 via-amber-300/10 to-transparent rounded-full blur-2xl pointer-events-none"></div>

      <div class="max-w-xl mx-auto text-center space-y-2 mb-7 relative z-10">
        <div class="inline-flex items-center space-x-1.5 px-3 py-1 rounded-full bg-slate-100 text-[11px] font-bold text-[#0B132B] mb-1">
          <span class="text-[#FF5E36]">✦</span>
          <span>ENTERPRISE POS RECONCILIATION</span>
        </div>
        <h2 class="text-3xl font-black text-[#0B132B] tracking-tight">Olah & Rekap Transaksi POS</h2>
        <p class="text-sm text-slate-500 leading-relaxed">Upload file riwayat transaksi POS (.xlsx) Depok & Kelapa Gading untuk dikonversi otomatis ke format master laporan lengkap dengan rumus.</p>
      </div>

      <!-- Banner Sistem Frozen Kelapa Gading FERNOVA -->
      <div class="max-w-xl mx-auto mb-6 p-4 rounded-2xl bg-gradient-to-r from-sky-50/90 via-blue-50/50 to-orange-50/40 border border-sky-200/80 shadow-sm flex items-start space-x-3.5 text-left relative z-10">
        <div class="w-10 h-10 rounded-xl bg-gradient-to-br from-[#0052D4] to-[#00D2FF] text-white flex items-center justify-center text-xl shadow-md shadow-blue-500/20 shrink-0">
          ❄️
        </div>
        <div class="text-xs text-slate-700 leading-relaxed">
          <span class="font-black text-[#0B132B] block text-sm mb-0.5 flex items-center">
            <span>FERNOVA Frozen & Branch Intelligence Engine</span>
            <span class="ml-2 text-[10px] px-1.5 py-0.2 bg-orange-100 text-[#FF5E36] font-bold rounded">Auto-Match</span>
          </span>
          Sistem secara cerdas memeriksa seluruh produk berawalan <strong>Frozen</strong> atau transaksi <strong>Kelapa Gading</strong>, mencocokkan total bruto per faktur ke buku besar <em>Report Penjualan Frozen</em> (Nov & Okt) untuk memetakan nama cabang NAV asli (seperti <em>NAV Blok M, NAV Citraland, NAV Artha Gading, NAV Buah Batu Bandung</em>, dll). Transaksi Kelapa Gading ditaruh rapi di bawah dengan 3 baris pemisah kosong.
        </div>
      </div>

      <form id="uploadForm" class="max-w-xl mx-auto space-y-5 relative z-10">
        <div id="dropZone" class="border-2 border-dashed border-sky-300 hover:border-[#FF7A00] bg-gradient-to-b from-sky-50/30 via-white to-orange-50/20 hover:from-sky-50/60 hover:to-orange-50/50 rounded-2xl p-8 text-center transition-all cursor-pointer group shadow-sm">
          <input type="file" id="fileInput" name="file" accept=".xlsx" multiple class="hidden">
          <div class="w-16 h-16 bg-gradient-to-tr from-[#0052D4] via-[#4364F7] to-[#00D2FF] text-white rounded-2xl flex items-center justify-center mx-auto mb-3.5 shadow-lg shadow-blue-500/25 group-hover:scale-105 transition-transform">
            <svg class="w-8 h-8" fill="none" stroke="currentColor" viewBox="0 0 24 24">
              <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2.3" d="M7 16a4 4 0 01-.88-7.903A5 5 0 1115.9 6L16 6a5 5 0 011 9.9M15 13l-3-3m0 0l-3 3m3-3v12" />
            </svg>
          </div>
          <p id="fileNameDisplay" class="font-extrabold text-[#0B132B] text-base group-hover:text-[#0052D4] transition-colors">Klik untuk memilih file Excel atau tarik ke sini</p>
          <p class="text-xs text-slate-400 mt-1">Bisa pilih file POS Depok + Kelapa Gading sekaligus (.xlsx)</p>
        </div>

        <div>
          <label class="block text-xs font-bold text-[#0B132B] mb-1.5">Target Nama Sheet di Master Spreadsheet</label>
          <select id="sheetName" name="sheet_name" class="w-full bg-slate-50 border border-slate-200 rounded-xl px-3.5 py-3 text-sm font-semibold text-[#0B132B] focus:outline-none focus:ring-2 focus:ring-[#0052D4]">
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

        <button type="submit" id="btnProses" class="w-full bg-gradient-to-r from-[#0052D4] via-[#2563EB] to-[#00D2FF] hover:from-[#0041A8] hover:to-[#00B4D8] text-white font-extrabold py-3.5 px-6 rounded-xl shadow-lg shadow-blue-500/25 transition-all transform hover:-translate-y-0.5 flex items-center justify-center space-x-2">
          <span>Olah Data & Buat Rumus Otomatis</span>
          <span class="text-orange-200">✦</span>
        </button>
      </form>
    </div>

    <div id="loadingState" class="hidden text-center py-12">
      <div class="inline-block animate-spin rounded-full h-12 w-12 border-4 border-[#0052D4] border-t-transparent shadow-lg"></div>
      <p class="mt-4 text-sm font-bold text-[#0B132B]">Sedang memproses formula & mencocokkan data Frozen...</p>
    </div>

    <div id="resultSection" class="hidden space-y-6">
      
      <!-- 5 Metric Cards dengan palet resmi logo FERNOVA -->
      <div class="grid grid-cols-2 lg:grid-cols-5 gap-4">
        <div class="bg-white p-5 rounded-2xl border border-slate-200/90 shadow-sm hover:shadow transition">
          <p class="text-xs font-bold text-slate-500">Total Transaksi</p>
          <p id="statStruk" class="text-2xl font-black text-[#0B132B] mt-1">0</p>
          <span class="text-[11px] text-slate-400">Total struk gabungan</span>
        </div>
        <div class="bg-white p-5 rounded-2xl border border-blue-200 bg-blue-50/30 shadow-sm hover:shadow transition">
          <p class="text-xs font-bold text-[#0052D4]">Transaksi Depok</p>
          <p id="statDepok" class="text-2xl font-black text-[#0052D4] mt-1">0</p>
          <span class="text-[11px] text-slate-400">Reguler / Atas</span>
        </div>
        <div class="bg-white p-5 rounded-2xl border border-cyan-300 bg-gradient-to-br from-cyan-50/70 to-orange-50/30 shadow-sm hover:shadow transition">
          <p class="text-xs font-bold text-[#0077B6] flex items-center"><span class="mr-1">❄️</span> Frozen KG</p>
          <p id="statFrozen" class="text-2xl font-black text-[#0077B6] mt-1">0</p>
          <span id="statFrozenGross" class="text-[11px] text-[#FF7A00] font-black">Rp 0</span>
        </div>
        <div class="bg-white p-5 rounded-2xl border border-orange-200 bg-orange-50/30 shadow-sm hover:shadow transition">
          <p class="text-xs font-bold text-[#FF5E36]">Gross Sales</p>
          <p id="statGross" class="text-2xl font-black text-[#FF5E36] mt-1">Rp 0</p>
          <span class="text-[11px] text-slate-400">Baris 5 Rumus =SUM</span>
        </div>
        <div class="bg-white p-5 rounded-2xl border border-emerald-200 bg-emerald-50/30 shadow-sm hover:shadow transition">
          <p class="text-xs font-bold text-emerald-700">Net Sales</p>
          <p id="statNet" class="text-2xl font-black text-emerald-600 mt-1">Rp 0</p>
          <span class="text-[11px] text-slate-400">Setelah diskon & pajak</span>
        </div>
      </div>

      <!-- Action Hero Card (Deep Navy Midnight dengan sentuhan Cyan & Orange) -->
      <div class="bg-gradient-to-r from-[#070E20] via-[#0B1736] to-[#121C3D] text-white rounded-3xl p-6 md:p-8 shadow-2xl border border-blue-900/60 relative overflow-hidden">
        <!-- Glow Orbs -->
        <div class="absolute -right-10 -top-10 w-48 h-48 bg-[#00D2FF]/20 rounded-full blur-3xl pointer-events-none"></div>
        <div class="absolute right-40 -bottom-10 w-48 h-48 bg-[#FF5E36]/20 rounded-full blur-3xl pointer-events-none"></div>

        <div class="flex flex-col md:flex-row items-center justify-between gap-6 relative z-10">
          <div class="space-y-1.5 text-center md:text-left">
            <div class="inline-flex items-center space-x-1.5 px-2.5 py-0.5 rounded-full bg-blue-500/20 text-[#00D2FF] text-[11px] font-bold border border-blue-400/30">
              <span>✦</span>
              <span>FERNOVA FORMULA ENGINE</span>
            </div>
            <h3 class="text-2xl font-black tracking-tight text-white">Hasil Rekap Siap dengan Formula Presisi!</h3>
            <p class="text-xs text-slate-300 max-w-xl leading-relaxed">Seluruh formula Gross Sales (=SUM), Diskon outlet, Pajak PB1, Penjualan Bersih, dan alokasi rekening multi-bank telah dihitung otomatis.</p>
          </div>
          <div class="flex flex-col sm:flex-row items-center gap-3 w-full md:w-auto shrink-0">
            <a id="btnDownload" href="#" class="w-full sm:w-auto text-center bg-white hover:bg-slate-100 text-[#0B132B] font-extrabold px-6 py-3.5 rounded-xl shadow transition flex items-center justify-center space-x-2 border border-slate-200">
              <svg class="w-5 h-5 text-[#0052D4]" fill="none" stroke="currentColor" viewBox="0 0 24 24">
                <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2.3" d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-4l-4 4m0 0l-4-4m4 4V4"/>
              </svg>
              <span>Download Excel (.xlsx)</span>
            </a>
            <button id="btnOpenSyncModal" class="w-full sm:w-auto text-center bg-gradient-to-r from-[#FF7A00] via-[#FF5E36] to-[#EA580C] hover:from-[#E66900] hover:to-[#C2410C] text-white font-extrabold px-6 py-3.5 rounded-xl shadow-lg shadow-orange-500/30 transition flex items-center justify-center space-x-2 transform hover:-translate-y-0.5">
              <svg class="w-5 h-5" fill="none" stroke="currentColor" viewBox="0 0 24 24">
                <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2.3" d="M7 16a4 4 0 01-.88-7.903A5 5 0 1115.9 6L16 6a5 5 0 011 9.9M9 19l3 3m0 0l3-3m-3 3V10"/>
              </svg>
              <span>Kirim ke Google Sheets</span>
            </button>
          </div>
        </div>
      </div>

      <!-- Preview Data Table -->
      <div class="bg-white rounded-3xl border border-slate-200/90 overflow-hidden shadow-sm">
        <div class="px-6 py-4.5 border-b border-slate-200 flex items-center justify-between bg-slate-50/50">
          <div>
            <h4 class="font-extrabold text-[#0B132B] text-base">Preview Data Hasil Rekap</h4>
            <p class="text-xs text-slate-400">Menampilkan sampel baris dari Depok dan Kelapa Gading (Frozen)</p>
          </div>
          <span class="text-xs px-3 py-1 bg-white font-bold rounded-full text-[#0052D4] border border-blue-100 shadow-sm">Urut Kronologis Ascending</span>
        </div>
        <div class="overflow-x-auto">
          <table class="w-full text-left text-xs border-collapse">
            <thead class="bg-gradient-to-r from-[#0B132B] via-[#101D42] to-[#0B132B] text-slate-100 font-bold border-b border-blue-900">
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

    <!-- Modal Sinkronisasi Google Sheets -->
    <div id="syncModal" class="hidden fixed inset-0 bg-slate-900/60 backdrop-blur-sm z-50 flex items-center justify-center p-4">
      <div class="bg-white rounded-3xl max-w-lg w-full p-6 md:p-7 shadow-2xl space-y-4 border border-slate-100">
        <div class="flex items-center justify-between border-b pb-3">
          <div class="flex items-center space-x-2">
            <span class="text-[#FF5E36] font-bold text-lg">✦</span>
            <h3 class="font-black text-lg text-[#0B132B]">Kirim Otomatis ke Google Sheets</h3>
          </div>
          <button id="btnCloseModal" class="text-slate-400 hover:text-slate-600 text-xl font-bold">&times;</button>
        </div>
        
        <p class="text-xs text-slate-500 leading-relaxed">
          Seluruh data transaksi dan formula akan langsung diisikan ke tab Google Spreadsheet yang dipilih via Webhook resmi FERNOVA.
        </p>

        <div class="space-y-3">
          <div>
            <label class="block text-xs font-bold text-[#0B132B] mb-1.5">Webhook URL Google Apps Script:</label>
            <input type="text" id="webhookUrl" value="https://script.google.com/macros/s/AKfycbznS-ya3TvKPVfYJsXKNEp8FtdR9MpxbjO7K-DqXoPTv9modtgxeeutgwd_PTFke5puFA/exec" class="w-full text-xs p-3 bg-slate-50 border border-slate-300 rounded-xl focus:ring-2 focus:ring-[#0052D4] font-mono text-slate-600 font-medium">
            <span class="inline-flex items-center mt-1.5 text-[11px] text-emerald-600 font-bold">
              <svg class="w-3.5 h-3.5 mr-1" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2.5" d="M5 13l4 4L19 7"/></svg>
              URL Resmi Apps Script Terpasang (Siap Kirim)
            </span>
          </div>
        </div>

        <div class="flex justify-end space-x-2 pt-2">
          <button id="btnCancelModal" class="px-4 py-2 text-xs font-bold text-slate-600 hover:bg-slate-100 rounded-xl">Batal</button>
          <button id="btnExecuteSync" class="px-5 py-2.5 text-xs font-extrabold bg-gradient-to-r from-[#FF7A00] to-[#EA580C] hover:from-[#E66900] hover:to-[#C2410C] text-white rounded-xl shadow-lg shadow-orange-500/25 flex items-center space-x-1.5 transform hover:-translate-y-0.5">
            <span id="btnSyncText">Kirim Sekarang</span>
            <span>✦</span>
          </button>
        </div>
      </div>
    </div>

    <!-- Footer FERNOVA -->
    <footer class="pt-10 pb-14 text-center text-xs text-slate-400 border-t border-slate-200 mt-14 space-y-2">
      <div class="flex items-center justify-center space-x-2">
        <span class="w-2 h-2 rounded-full bg-cyan-400 animate-pulse"></span>
        <span class="font-black text-[#0B132B] tracking-wider text-sm">FERNOVA</span>
        <span class="text-[#FF5E36] font-bold">✦</span>
        <span class="text-slate-500 font-medium tracking-wide">POS & Financial Automation System</span>
      </div>
      <p class="text-[11px] font-extrabold text-slate-400 tracking-widest uppercase">IDEAS • CRAFT • EVOLVE</p>
      <p class="text-[10px] text-slate-400">© 2026 FERNOVA System. Developed for WDF Financial & POS Automation.</p>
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
    dropZone.addEventListener('dragover', (e) => { e.preventDefault(); dropZone.classList.add('bg-sky-100/60'); });
    dropZone.addEventListener('dragleave', () => dropZone.classList.remove('bg-sky-100/60'));
    dropZone.addEventListener('drop', (e) => {
      e.preventDefault();
      dropZone.classList.remove('bg-sky-100/60');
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
            tr.className = 'bg-gradient-to-r from-[#070E20] via-[#0F214D] to-[#070E20] text-cyan-300 font-bold text-center border-y-2 border-[#FF5E36]';
            tr.innerHTML = `<td colspan="13" class="py-2.5 text-xs tracking-wider uppercase"><span class="text-orange-400 mr-2">✦</span>${row.title}<span class="text-orange-400 ml-2">✦</span></td>`;
          } else {
            tr.className = row.is_first_in_struk ? (row.is_frozen ? 'bg-sky-50/50 font-medium' : 'bg-blue-50/25 font-medium') : '';
            let custBadge = '';
            if (row.is_frozen || row.customer.startsWith('NAV') && row.customer !== 'NAV Depok') {
              custBadge = `<span class="inline-flex items-center px-2 py-0.5 rounded text-[11px] font-extrabold bg-gradient-to-r from-cyan-50 to-blue-50 text-[#0077B6] border border-cyan-300 shadow-sm"><span class="mr-1">❄️</span>${row.customer}</span>`;
            } else if (row.customer === 'NAV Depok') {
              custBadge = `<span class="px-2 py-0.5 rounded text-[11px] font-bold bg-blue-100 text-[#0052D4]">${row.customer}</span>`;
            } else if (row.customer === 'CASH') {
              custBadge = `<span class="px-2 py-0.5 rounded text-[11px] font-bold bg-emerald-100 text-emerald-800">${row.customer}</span>`;
            } else {
              custBadge = `<span class="px-2 py-0.5 rounded text-[11px] font-bold bg-slate-100 text-slate-700">${row.customer}</span>`;
            }

            tr.innerHTML = `
              <td class="p-3 font-mono text-xs">${row.struk}</td>
              <td class="p-3 whitespace-nowrap">${row.tanggal}</td>
              <td class="p-3 whitespace-nowrap">${row.outlet}</td>
              <td class="p-3 whitespace-nowrap">${custBadge}</td>
              <td class="p-3">${row.produk}</td>
              <td class="p-3 text-right font-medium">${row.qty}</td>
              <td class="p-3 text-right font-medium">${row.harga_satuan.toLocaleString()}</td>
              <td class="p-3 text-right font-mono text-slate-500">${row.formula_harga}</td>
              <td class="p-3 text-right font-mono font-semibold">${row.formula_gross || '-'}</td>
              <td class="p-3 text-right font-mono">${row.formula_disc || '-'}</td>
              <td class="p-3 text-right font-mono">${row.formula_tax || '-'}</td>
              <td class="p-3 text-right font-mono font-bold text-[#0B132B]">${row.formula_net || '-'}</td>
              <td class="p-3 text-center text-xs font-bold text-slate-600">${row.rekening || '-'}</td>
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
</html>"""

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

    return render_template_string(HTML_TEMPLATE, logo_uri=FERNOVA_LOGO_DATA_URI)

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
        return render_template_string(HTML_TEMPLATE, logo_uri=FERNOVA_LOGO_DATA_URI)
    return jsonify({"error": "Not found"}), 404

handler = app

if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=True)
