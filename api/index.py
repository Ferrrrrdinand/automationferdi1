import os
import re
import io
import csv
import base64
import datetime
import uuid
import json
import tempfile
import urllib.request
import urllib.error
from html.parser import HTMLParser
from collections import defaultdict
from flask import Flask, render_template_string, request, jsonify, send_file, make_response
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

try:
    import xlrd
except ImportError:
    xlrd = None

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

HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="id" class="dark">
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
    .border-glow-dark {
      box-shadow: 0 0 35px -5px rgba(0, 82, 212, 0.2), 0 0 20px -5px rgba(255, 94, 54, 0.15);
    }
    /* Custom Scrollbar for Dark Theme */
    ::-webkit-scrollbar { width: 8px; height: 8px; }
    ::-webkit-scrollbar-track { background: #060A14; }
    ::-webkit-scrollbar-thumb { background: #1E293B; border-radius: 4px; }
    ::-webkit-scrollbar-thumb:hover { background: #334155; }
  </style>
</head>
<body class="bg-[#060A14] text-slate-100 min-h-screen relative overflow-x-hidden">

  <!-- Ambient Glow Effects (Electric Blue & Sunset Orange) -->
  <div class="fixed top-0 right-0 w-[500px] h-[500px] bg-gradient-to-b from-[#0052D4]/15 to-transparent rounded-full blur-3xl pointer-events-none -z-10"></div>
  <div class="fixed bottom-0 left-0 w-[500px] h-[500px] bg-gradient-to-t from-[#FF5E36]/10 to-transparent rounded-full blur-3xl pointer-events-none -z-10"></div>
  <div class="fixed top-1/2 left-1/2 -translate-x-1/2 -translate-y-1/2 w-[700px] h-[700px] bg-gradient-to-r from-blue-900/5 via-cyan-500/5 to-transparent rounded-full blur-3xl pointer-events-none -z-10"></div>

  <!-- Top Accent Bar: Electric Blue via Cyan to Fiery Orange -->
  <div class="h-1 w-full bg-gradient-to-r from-[#0052D4] via-[#00D2FF] via-[#FFB703] to-[#FF5E36] shadow-sm"></div>

  <header class="bg-[#080E1C]/85 backdrop-blur-md border-b border-slate-800 sticky top-0 z-30 shadow-lg shadow-black/40">
    <div class="max-w-6xl mx-auto px-4 py-3 flex items-center justify-between">
      <div class="flex items-center space-x-3.5">
        <div class="h-12 flex items-center">
          <img src="{{ logo_uri }}" alt="FERNOVA Logo" class="h-11 w-auto object-contain hover:scale-105 transition-transform drop-shadow-[0_0_12px_rgba(0,210,255,0.3)]">
        </div>
        <div>
          <div class="flex items-center space-x-2">
            <span class="font-black text-xl text-white tracking-wider leading-none">FERNOVA</span>
            <span class="px-2 py-0.5 text-[9px] font-black bg-gradient-to-r from-[#0052D4] to-[#00D2FF] text-white rounded uppercase tracking-widest shadow-sm">SYSTEM v2.5</span>
          </div>
          <p class="text-[10px] font-extrabold tracking-widest text-[#FF7A00] mt-0.5 uppercase">IDEAS • CRAFT • EVOLVE</p>
        </div>
      </div>
      <div class="flex items-center space-x-2">
        <span class="inline-flex items-center px-3 py-1 rounded-full text-xs font-bold bg-[#0C1B33] text-[#38BDF8] border border-cyan-500/30 shadow-sm">
          <span class="mr-1.5 text-sm">❄️</span> Sistem Frozen Aktif
        </span>
        <span class="inline-flex items-center px-3 py-1 rounded-full text-xs font-bold bg-[#0B251F] text-emerald-400 border border-emerald-500/30 shadow-sm">
          <span class="w-2 h-2 mr-1.5 bg-emerald-400 rounded-full animate-pulse"></span>
          Google Sheets Ready
        </span>
      </div>
    </div>
  </header>

  <main class="max-w-6xl mx-auto px-4 py-8 space-y-8">
    
    <div class="bg-[#0B132B]/80 backdrop-blur-md rounded-3xl border border-slate-800/90 p-6 md:p-9 shadow-2xl border-glow-dark relative overflow-hidden">
      <!-- Glow Orbs inside card -->
      <div class="absolute -top-16 -right-16 w-56 h-56 bg-gradient-to-bl from-blue-500/10 via-cyan-400/10 to-transparent rounded-full blur-2xl pointer-events-none"></div>
      <div class="absolute -bottom-16 -left-16 w-56 h-56 bg-gradient-to-tr from-orange-500/10 via-amber-400/10 to-transparent rounded-full blur-2xl pointer-events-none"></div>

      <div class="max-w-xl mx-auto text-center space-y-2 mb-7 relative z-10">
        <div class="inline-flex items-center space-x-1.5 px-3 py-1 rounded-full bg-slate-900 border border-slate-800 text-[11px] font-bold text-slate-300 mb-1">
          <span class="text-[#FF7A00]">✦</span>
          <span>ENTERPRISE POS RECONCILIATION</span>
        </div>
        <h2 class="text-3xl font-black text-white tracking-tight">Olah & Rekap Transaksi POS</h2>
        <p class="text-sm text-slate-400 leading-relaxed">Upload file riwayat transaksi POS (.xlsx) Depok & Kelapa Gading untuk dikonversi otomatis ke format master laporan lengkap dengan rumus.</p>
      </div>

      <!-- Banner Sistem Frozen Kelapa Gading FERNOVA -->
      <div class="max-w-xl mx-auto mb-6 p-4 rounded-2xl bg-gradient-to-r from-[#0C1B38]/90 via-[#0E172A]/80 to-[#23171B]/50 border border-blue-500/30 shadow-lg flex items-start space-x-3.5 text-left relative z-10">
        <div class="w-10 h-10 rounded-xl bg-gradient-to-br from-[#0052D4] to-[#00D2FF] text-white flex items-center justify-center text-xl shadow-lg shadow-blue-500/30 shrink-0">
          ❄️
        </div>
        <div class="text-xs text-slate-300 leading-relaxed">
          <span class="font-black text-white block text-sm mb-0.5 flex items-center">
            <span>FERNOVA Frozen & Branch Intelligence Engine</span>
            <span class="ml-2 text-[10px] px-1.5 py-0.2 bg-orange-950/80 text-[#FF7A00] border border-orange-500/40 font-bold rounded">Auto-Match</span>
          </span>
          Sistem secara cerdas memeriksa seluruh produk berawalan <strong>Frozen</strong> atau transaksi <strong>Kelapa Gading</strong>, mencocokkan total bruto per faktur ke buku besar <em>Report Penjualan Frozen</em> (Nov & Okt) untuk memetakan nama cabang NAV asli (seperti <em>NAV Blok M, NAV Citraland, NAV Artha Gading, NAV Buah Batu Bandung</em>, dll). Transaksi Kelapa Gading ditaruh rapi di bawah dengan 3 baris pemisah kosong.
        </div>
      </div>

      <form id="uploadForm" class="max-w-xl mx-auto space-y-5 relative z-10">
        <div id="dropZone" class="block border-2 border-dashed border-blue-500/30 hover:border-[#FF7A00] bg-[#070D1D]/70 hover:bg-[#0C152B]/90 rounded-2xl p-8 text-center transition-all cursor-pointer group shadow-inner relative overflow-hidden">
          <input type="file" id="fileInput" name="file" multiple class="absolute inset-0 w-full h-full opacity-0 cursor-pointer z-20" title="Klik atau tarik file Excel (.xlsx) ke sini">
          <div class="w-16 h-16 bg-gradient-to-tr from-[#0052D4] via-[#4364F7] to-[#00D2FF] text-white rounded-2xl flex items-center justify-center mx-auto mb-3.5 shadow-lg shadow-blue-500/30 group-hover:scale-105 transition-transform pointer-events-none">
            <svg class="w-8 h-8" fill="none" stroke="currentColor" viewBox="0 0 24 24">
              <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2.3" d="M7 16a4 4 0 01-.88-7.903A5 5 0 1115.9 6L16 6a5 5 0 011 9.9M15 13l-3-3m0 0l-3 3m3-3v12" />
            </svg>
          </div>
          <p id="fileNameDisplay" class="font-extrabold text-white text-base group-hover:text-[#38BDF8] transition-colors pointer-events-none">Klik untuk memilih file Tabel / Excel atau tarik ke sini</p>
          <p class="text-xs text-slate-400 mt-1 pointer-events-none">Mendukung semua format tabel: .xlsx, .xls, .csv, .tsv, .html, .json (bisa pilih banyak file)</p>
          <span class="inline-block mt-3 px-4 py-1.5 rounded-xl text-xs font-bold bg-blue-600/30 text-[#38BDF8] border border-blue-400/30 pointer-events-none">📁 Pilih File Tabel / Excel</span>
        </div>
        <div id="excelFileChips" class="hidden flex flex-wrap items-center gap-2"></div>

        <!-- Kotak Masukan Foto Customer Name (Khusus WDF Kelapa Gading) -->
        <div id="kgPhotoFormCard" class="rounded-2xl border border-cyan-500/30 bg-[#071124]/80 p-4 space-y-3 transition-all">
          <div class="flex items-center justify-between">
            <div class="flex items-center space-x-2">
              <span class="text-lg">📸</span>
              <div>
                <p class="text-xs font-extrabold text-[#38BDF8]">Input Foto Customer Name (WDF Kelapa Gading)</p>
                <p class="text-[11px] text-slate-400">Upload atau Paste (<kbd class="px-1 py-0.5 bg-slate-800 rounded text-[10px]">Ctrl+V</kbd>) foto Report Frozen / daftar nama NAV</p>
              </div>
            </div>
            <label for="photoInputForm" id="btnTriggerPhotoForm" class="cursor-pointer px-3 py-1.5 rounded-xl text-xs font-bold bg-gradient-to-r from-[#0052D4] to-[#00D2FF] hover:opacity-90 text-white shadow">
              + Pilih Foto
            </label>
            <input type="file" id="photoInputForm" accept="image/*" multiple class="sr-only">
          </div>

          <div id="photoDropZoneForm" class="border border-dashed border-cyan-500/30 hover:border-[#FF7A00] rounded-xl p-3 text-center cursor-pointer bg-[#050A16]/70 transition">
            <p id="photoStatusForm" class="text-[11px] text-slate-400">Tarik foto (.jpg/.png) ke sini, klik pilih foto, atau tekan Ctrl+V</p>
            <div id="photoOcrProgressForm" class="hidden mt-2">
              <div class="w-full bg-slate-800 rounded-full h-1.5 overflow-hidden">
                <div id="photoOcrBarForm" class="bg-gradient-to-r from-[#00D2FF] to-[#FF7A00] h-1.5 transition-all" style="width: 0%"></div>
              </div>
              <p id="photoOcrTextForm" class="text-[11px] text-cyan-300 font-semibold mt-1">Membaca teks dari foto...</p>
            </div>
          </div>

          <div id="photoThumbListForm" class="hidden flex flex-wrap gap-2"></div>

          <div id="photoParsedSummaryForm" class="hidden bg-[#050A16] border border-slate-800 rounded-xl p-3 space-y-2">
            <div class="flex items-center justify-between">
              <span class="text-[11px] font-bold text-emerald-400" id="photoParsedCountLabel">0 pasang Customer & Nominal terdeteksi dari foto</span>
              <button type="button" id="btnAddManualPhotoPair" class="text-[11px] font-bold text-[#38BDF8] hover:underline">+ Tambah Baris</button>
            </div>
            <div id="photoParsedRowsForm" class="max-h-40 overflow-y-auto space-y-1.5 pr-1"></div>
          </div>
        </div>

        <div>
          <label class="block text-xs font-bold text-slate-300 mb-1.5">Target Nama Sheet di Master Spreadsheet</label>
          <select id="sheetName" name="sheet_name" class="w-full bg-[#080E1C] border border-slate-700 rounded-xl px-3.5 py-3 text-sm font-semibold text-white focus:outline-none focus:ring-2 focus:ring-[#0052D4]">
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

        <button type="submit" id="btnProses" class="w-full bg-gradient-to-r from-[#0052D4] via-[#2563EB] to-[#00D2FF] hover:from-[#0041A8] hover:to-[#00B4D8] text-white font-extrabold py-3.5 px-6 rounded-xl shadow-lg shadow-blue-500/30 transition-all transform hover:-translate-y-0.5 flex items-center justify-center space-x-2">
          <span>Olah Data & Buat Rumus Otomatis</span>
          <span class="text-orange-300">✦</span>
        </button>
      </form>
    </div>

    <div id="loadingState" class="hidden text-center py-12">
      <div class="inline-block animate-spin rounded-full h-12 w-12 border-4 border-[#00D2FF] border-t-transparent shadow-lg shadow-cyan-500/20"></div>
      <p class="mt-4 text-sm font-bold text-slate-200">Sedang memproses formula & mencocokkan data Frozen...</p>
    </div>

    <div id="resultSection" class="hidden space-y-6">
      
      <!-- 5 Metric Cards Gelap -->
      <div class="grid grid-cols-2 lg:grid-cols-5 gap-4">
        <div class="bg-[#0B132B]/80 backdrop-blur-sm p-5 rounded-2xl border border-slate-800 shadow-lg">
          <p class="text-xs font-bold text-slate-400">Total Transaksi</p>
          <p id="statStruk" class="text-2xl font-black text-white mt-1">0</p>
          <span class="text-[11px] text-slate-500">Total struk gabungan</span>
        </div>
        <div class="bg-[#08152E]/90 p-5 rounded-2xl border border-blue-900/60 shadow-lg">
          <p class="text-xs font-bold text-[#38BDF8]">Transaksi Depok</p>
          <p id="statDepok" class="text-2xl font-black text-[#38BDF8] mt-1">0</p>
          <span class="text-[11px] text-slate-500">Reguler / Atas</span>
        </div>
        <div class="bg-gradient-to-br from-[#07243D]/90 to-[#1C162E]/90 p-5 rounded-2xl border border-cyan-500/40 shadow-lg">
          <p class="text-xs font-bold text-[#00D2FF] flex items-center"><span class="mr-1">❄️</span> Frozen KG</p>
          <p id="statFrozen" class="text-2xl font-black text-[#00D2FF] mt-1">0</p>
          <span id="statFrozenGross" class="text-[11px] text-[#FF7A00] font-black">Rp 0</span>
        </div>
        <div class="bg-[#1C111E]/90 p-5 rounded-2xl border border-orange-900/50 shadow-lg">
          <p class="text-xs font-bold text-[#FF5E36]">Gross Sales</p>
          <p id="statGross" class="text-2xl font-black text-[#FF5E36] mt-1">Rp 0</p>
          <span class="text-[11px] text-slate-500">Baris 5 Rumus =SUM</span>
        </div>
        <div class="bg-[#0A1F1B]/90 p-5 rounded-2xl border border-emerald-900/50 shadow-lg">
          <p class="text-xs font-bold text-emerald-400">Net Sales</p>
          <p id="statNet" class="text-2xl font-black text-emerald-400 mt-1">Rp 0</p>
          <span class="text-[11px] text-slate-500">Setelah diskon & pajak</span>
        </div>
      </div>

      <!-- Panel Khusus WDF Kelapa Gading: Posisi di bawah WDF Depok + Input Foto Customer Name -->
      <div id="kgResultEditorCard" class="hidden bg-[#0B132B]/90 backdrop-blur-md rounded-3xl border border-cyan-500/40 p-6 shadow-2xl space-y-5">
        <div class="flex flex-col md:flex-row md:items-center justify-between gap-3 border-b border-slate-800 pb-4">
          <div class="flex items-start space-x-3">
            <div class="w-10 h-10 rounded-xl bg-gradient-to-br from-[#0052D4] to-[#00D2FF] flex items-center justify-center text-xl shrink-0">📸</div>
            <div>
              <h3 class="font-black text-white text-base">Customer Name WDF Kelapa Gading (Input via Foto / Manual)</h3>
              <p id="kgPlacementNotice" class="text-xs text-cyan-300 font-semibold mt-0.5"></p>
            </div>
          </div>
          <div class="flex items-center space-x-2">
            <button type="button" id="btnUploadPhotoResult" class="px-3.5 py-2 rounded-xl text-xs font-extrabold bg-[#0C1E3E] hover:bg-[#132B56] text-[#38BDF8] border border-cyan-500/40 transition">
              📸 Upload / Ganti Foto
            </button>
            <button type="button" id="btnApplyKgCustomers" class="px-4 py-2 rounded-xl text-xs font-extrabold bg-gradient-to-r from-[#FF7A00] to-[#EA580C] hover:opacity-90 text-white shadow-lg shadow-orange-500/20 transition">
              💾 Simpan Customer Name & Update Excel
            </button>
          </div>
        </div>

        <div class="grid grid-cols-1 lg:grid-cols-12 gap-5">
          <!-- Kolom Kiri: Preview Foto & Status OCR -->
          <div class="lg:col-span-5 space-y-3">
            <div id="kgResultPhotoDrop" class="border-2 border-dashed border-cyan-500/30 hover:border-[#FF7A00] rounded-2xl p-4 bg-[#050A16]/80 text-center cursor-pointer transition min-h-[180px] flex flex-col items-center justify-center">
              <div id="kgResultPhotoEmpty" class="space-y-2">
                <span class="text-3xl block">🖼️</span>
                <p class="text-xs font-bold text-slate-300">Belum ada foto dimasukkan</p>
                <p class="text-[11px] text-slate-500">Klik di sini, drag foto, atau tekan <kbd class="px-1.5 py-0.5 bg-slate-800 rounded text-slate-300">Ctrl+V</kbd> untuk menempel foto daftar customer Kelapa Gading</p>
              </div>
              <div id="kgResultPhotoGallery" class="hidden w-full space-y-2"></div>
            </div>
            <div id="kgResultOcrBox" class="hidden bg-[#050A16] border border-slate-800 rounded-xl p-3 text-xs space-y-1">
              <p id="kgResultOcrStatus" class="text-cyan-300 font-semibold"></p>
            </div>
          </div>

          <!-- Kolom Kanan: Daftar Struk Kelapa Gading & Customer Name -->
          <div class="lg:col-span-7 space-y-2">
            <div class="flex items-center justify-between">
              <span class="text-xs font-bold text-slate-300">Daftar Struk Kelapa Gading (<span id="kgStrukCount">0</span> transaksi)</span>
              <span class="text-[11px] text-slate-400">Ketik langsung atau pilih dari saran cabang NAV</span>
            </div>
            <div id="kgStrukTableContainer" class="max-h-[340px] overflow-y-auto rounded-xl border border-slate-800 bg-[#050A16]/90 divide-y divide-slate-800/70"></div>
          </div>
        </div>
      </div>

      <datalist id="navBranchSuggestions">
        <option value="NAV Artha Gading">
        <option value="NAV Blok M">
        <option value="NAV Bogor">
        <option value="NAV Buah Batu Bandung">
        <option value="NAV Citilink Bandung">
        <option value="NAV Citraland">
        <option value="NAV Dago Bandung">
        <option value="NAV Depok">
        <option value="NAV Metro Bandung">
        <option value="NAV Piset Bandung">
        <option value="NAV Kelapa Gading">
      </datalist>

      <!-- Action Hero Card (Deep Midnight dengan Cyan & Orange Glow) -->
      <div class="bg-gradient-to-r from-[#070E20] via-[#0B1736] to-[#121C3D] text-white rounded-3xl p-6 md:p-8 shadow-2xl border border-blue-900/70 relative overflow-hidden">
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
            <button type="button" id="btnDownload" class="w-full sm:w-auto text-center bg-slate-800/90 hover:bg-slate-700 text-white font-extrabold px-6 py-3.5 rounded-xl shadow transition flex items-center justify-center space-x-2 border border-slate-700">
              <svg class="w-5 h-5 text-[#38BDF8]" fill="none" stroke="currentColor" viewBox="0 0 24 24">
                <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2.3" d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-4l-4 4m0 0l-4-4m4 4V4"/>
              </svg>
              <span>Download Excel (.xlsx)</span>
            </button>
            <button type="button" id="btnOpenSyncModal" class="w-full sm:w-auto text-center bg-gradient-to-r from-[#FF7A00] via-[#FF5E36] to-[#EA580C] hover:from-[#E66900] hover:to-[#C2410C] text-white font-extrabold px-6 py-3.5 rounded-xl shadow-lg shadow-orange-500/30 transition flex items-center justify-center space-x-2 transform hover:-translate-y-0.5">
              <svg class="w-5 h-5" fill="none" stroke="currentColor" viewBox="0 0 24 24">
                <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2.3" d="M7 16a4 4 0 01-.88-7.903A5 5 0 1115.9 6L16 6a5 5 0 011 9.9M9 19l3 3m0 0l3-3m-3 3V10"/>
              </svg>
              <span>Kirim ke Google Sheets</span>
            </button>
          </div>
        </div>
      </div>

      <!-- Preview Data Table Tema Gelap -->
      <div class="bg-[#0B132B]/90 backdrop-blur-sm rounded-3xl border border-slate-800 overflow-hidden shadow-2xl">
        <div class="px-6 py-4.5 border-b border-slate-800 flex items-center justify-between bg-[#080E1C]/80">
          <div>
            <h4 class="font-extrabold text-white text-base">Preview Data Hasil Rekap</h4>
            <p class="text-xs text-slate-400">Menampilkan sampel baris dari Depok dan Kelapa Gading (Frozen)</p>
          </div>
          <span class="text-xs px-3 py-1 bg-[#0D1B36] font-bold rounded-full text-[#38BDF8] border border-blue-900/60 shadow-sm">Urut Kronologis Ascending</span>
        </div>
        <div class="overflow-x-auto">
          <table class="w-full text-left text-xs border-collapse">
            <thead class="bg-[#050A16] text-slate-200 font-bold border-b border-slate-800">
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
            <tbody id="previewTableBody" class="divide-y divide-slate-800/80 text-slate-300">
            </tbody>
          </table>
        </div>
      </div>

    </div>

    <!-- Modal Zoom Foto -->
    <div id="photoZoomModal" class="hidden fixed inset-0 bg-black/90 backdrop-blur-sm z-50 flex items-center justify-center p-4" onclick="this.classList.add('hidden')">
      <img id="photoZoomImg" src="" alt="Zoom Foto" class="max-w-full max-h-[90vh] rounded-2xl shadow-2xl border border-slate-700 object-contain">
    </div>

    <!-- Modal Sinkronisasi Google Sheets Tema Gelap -->
    <div id="syncModal" class="hidden fixed inset-0 bg-black/75 backdrop-blur-sm z-50 flex items-center justify-center p-4">
      <div class="bg-[#0B132B] rounded-3xl max-w-lg w-full p-6 md:p-7 shadow-2xl space-y-4 border border-slate-700">
        <div class="flex items-center justify-between border-b border-slate-800 pb-3">
          <div class="flex items-center space-x-2">
            <span class="text-[#FF7A00] font-bold text-lg">✦</span>
            <h3 class="font-black text-lg text-white">Kirim Otomatis ke Google Sheets</h3>
          </div>
          <button id="btnCloseModal" class="text-slate-400 hover:text-white text-xl font-bold">&times;</button>
        </div>
        
        <p class="text-xs text-slate-400 leading-relaxed">
          Seluruh data transaksi dan formula akan langsung diisikan ke tab Google Spreadsheet yang dipilih via Webhook resmi FERNOVA.
        </p>

        <div class="space-y-3">
          <div>
            <label class="block text-xs font-bold text-slate-300 mb-1.5">Webhook URL Google Apps Script:</label>
            <input type="text" id="webhookUrl" value="https://script.google.com/macros/s/AKfycbznS-ya3TvKPVfYJsXKNEp8FtdR9MpxbjO7K-DqXoPTv9modtgxeeutgwd_PTFke5puFA/exec" class="w-full text-xs p-3 bg-[#060A14] border border-slate-700 rounded-xl focus:ring-2 focus:ring-[#00D2FF] font-mono text-slate-200 font-medium">
            <span class="inline-flex items-center mt-1.5 text-[11px] text-emerald-400 font-bold">
              <svg class="w-3.5 h-3.5 mr-1" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2.5" d="M5 13l4 4L19 7"/></svg>
              URL Resmi Apps Script Terpasang (Siap Kirim)
            </span>
          </div>
        </div>

        <div class="flex justify-end space-x-2 pt-2">
          <button id="btnCancelModal" class="px-4 py-2 text-xs font-bold text-slate-400 hover:bg-slate-800 rounded-xl">Batal</button>
          <button id="btnExecuteSync" class="px-5 py-2.5 text-xs font-extrabold bg-gradient-to-r from-[#FF7A00] to-[#EA580C] hover:from-[#E66900] hover:to-[#C2410C] text-white rounded-xl shadow-lg shadow-orange-500/25 flex items-center space-x-1.5 transform hover:-translate-y-0.5">
            <span id="btnSyncText">Kirim Sekarang</span>
            <span>✦</span>
          </button>
        </div>
      </div>
    </div>

    <!-- Footer FERNOVA Gelap -->
    <footer class="pt-10 pb-14 text-center text-xs text-slate-500 border-t border-slate-800/80 mt-14 space-y-2">
      <div class="flex items-center justify-center space-x-2">
        <span class="w-2 h-2 rounded-full bg-[#00D2FF] animate-pulse"></span>
        <span class="font-black text-white tracking-wider text-sm">FERNOVA</span>
        <span class="text-[#FF7A00] font-bold">✦</span>
        <span class="text-slate-400 font-medium tracking-wide">POS & Financial Automation System</span>
      </div>
      <p class="text-[11px] font-extrabold text-[#FF7A00] tracking-widest uppercase">IDEAS • CRAFT • EVOLVE</p>
      <p class="text-[10px] text-slate-600">© 2026 FERNOVA System. Developed for WDF Financial & POS Automation.</p>
    </footer>

  </main>

  <script src="https://cdn.jsdelivr.net/npm/tesseract.js@5/dist/tesseract.min.js" async defer></script>
  <script>
    const dropZone = document.getElementById('dropZone');
    const fileInput = document.getElementById('fileInput');
    const fileNameDisplay = document.getElementById('fileNameDisplay');
    const excelFileChips = document.getElementById('excelFileChips');
    const uploadForm = document.getElementById('uploadForm');
    const loadingState = document.getElementById('loadingState');
    const resultSection = document.getElementById('resultSection');

    // State File Excel (mendukung pilih sekaligus maupun satu per satu)
    let selectedExcelFiles = [];

    // State Foto Kelapa Gading & Peta Hasil OCR
    let uploadedPhotos = []; // [{ url, name }]
    let photoFrozenEntries = []; // [{ amount, customer }]
    let isOcrRunning = false;

    function buildPhotoMapDict() {
      const map = {};
      photoFrozenEntries.forEach(item => {
        const amt = parseInt(String(item.amount || '').replace(/[^\d]/g, ''), 10);
        const cust = (item.customer || '').trim();
        if (amt > 0 && cust) {
          map[amt] = cust;
        }
      });
      return map;
    }

    function normalizeBranchName(rawName) {
      let s = rawName.replace(/\s+/g, ' ').trim();
      if (!s) return '';
      // Perbaiki typo OCR umum pada kata NAV
      s = s.replace(/^(NAY|N4V|MAV|NAU|NAV)\b/i, 'NAV');
      const lower = s.toLowerCase();
      const knownBranches = [
        ['artha gading', 'NAV Artha Gading'],
        ['blok m', 'NAV Blok M'],
        ['buah batu', 'NAV Buah Batu Bandung'],
        ['citilink', 'NAV Citilink Bandung'],
        ['citraland', 'NAV Citraland'],
        ['dago', 'NAV Dago Bandung'],
        ['metro', 'NAV Metro Bandung'],
        ['piset', 'NAV Piset Bandung'],
        ['bogor', 'NAV Bogor'],
        ['depok', 'NAV Depok']
      ];
      for (const [kw, canonical] of knownBranches) {
        if (lower.includes(kw)) return canonical;
      }
      if (!s.toUpperCase().startsWith('NAV ')) {
        return 'NAV ' + s;
      }
      return s;
    }

    function parseOcrTextForFrozen(text) {
      const lines = (text || '').split(/\r?\n/);
      const found = [];
      const seenAmt = new Set();

      for (let rawLine of lines) {
        let line = rawLine.trim();
        if (!line || line.length < 5) continue;
        // Lewati baris header/total
        if (/^(total|tanggal|date|summary|no\.|customer)/i.test(line)) continue;

        // Cari semua angka nominal uang di baris (>= 50.000, misal Rp1.962.500 atau 1,962,500 atau 760000)
        const numMatches = [...line.matchAll(/(?:Rp\.?\s*)?(\d{1,3}(?:[.,]\d{3})+|\d{5,9})/gi)];
        if (!numMatches.length) continue;

        let chosenAmount = 0;
        let firstAmtIndex = line.length;
        for (const m of numMatches) {
          const digits = m[1].replace(/[^\d]/g, '');
          const val = parseInt(digits, 10);
          // Abaikan nomor invoice seperti 2026110001 (> 100.000.000) atau tahun/tanggal kecil
          if (val >= 50000 && val < 100000000) {
            chosenAmount = val;
            firstAmtIndex = m.index;
            break;
          }
        }
        if (!chosenAmount) continue;

        // Ambil teks di sekitar nominal (biasanya sebelum nominal pertama, setelah tanggal)
        let textPart = line.slice(0, firstAmtIndex).trim();
        if (textPart.length < 3) {
          textPart = line.slice(firstAmtIndex).replace(/(?:Rp\.?\s*)?[\d.,-]+/gi, ' ').trim();
        }
        // Hapus tanggal di depan seperti 02/11/2026 atau 02-11-2026
        textPart = textPart.replace(/^\d{1,2}[\/\-\.]\d{1,2}[\/\-\.]\d{2,4}\s*/g, '').trim();
        textPart = textPart.replace(/^[\|\[\]\(\)\s\-:]+|[\|\[\]\(\)\s\-:]+$/g, '').trim();

        // Cari frasa NAV ... atau nama cabang
        const navMatch = textPart.match(/(?:NAV|NAY|N4V|MAV)\s+[A-Za-z][A-Za-z\s.&-]+/i);
        let custCandidate = navMatch ? navMatch[0] : textPart;
        custCandidate = custCandidate.replace(/\bRp\b.*$/i, '').trim();
        const normalizedCust = normalizeBranchName(custCandidate);

        if (normalizedCust && normalizedCust.length > 4 && !seenAmt.has(chosenAmount)) {
          seenAmt.add(chosenAmount);
          found.push({ amount: chosenAmount, customer: normalizedCust });
        }
      }
      return found;
    }

    function renderPhotoUI() {
      // 1. Update Form UI
      const thumbList = document.getElementById('photoThumbListForm');
      const parsedSummary = document.getElementById('photoParsedSummaryForm');
      const parsedRows = document.getElementById('photoParsedRowsForm');
      const countLabel = document.getElementById('photoParsedCountLabel');
      const statusForm = document.getElementById('photoStatusForm');

      // 2. Update Result Gallery UI
      const resEmpty = document.getElementById('kgResultPhotoEmpty');
      const resGallery = document.getElementById('kgResultPhotoGallery');

      if (uploadedPhotos.length > 0) {
        statusForm.textContent = `${uploadedPhotos.length} foto terpasang (klik / tambah lagi atau Ctrl+V)`;
        thumbList.classList.remove('hidden');
        thumbList.innerHTML = '';
        resEmpty.classList.add('hidden');
        resGallery.classList.remove('hidden');
        resGallery.innerHTML = '';

        uploadedPhotos.forEach((p, idx) => {
          const imgWrap = document.createElement('div');
          imgWrap.className = 'relative group';
          imgWrap.innerHTML = `
            <img src="${p.url}" title="Klik untuk perbesar" class="h-16 w-20 object-cover rounded-lg border border-cyan-500/40 cursor-zoom-in" onclick="openZoomPhoto('${p.url}')">
            <button type="button" onclick="removePhoto(${idx})" class="absolute -top-1.5 -right-1.5 w-5 h-5 rounded-full bg-red-600 text-white text-[10px] font-bold flex items-center justify-center shadow">&times;</button>
          `;
          thumbList.appendChild(imgWrap);

          const resImgWrap = document.createElement('div');
          resImgWrap.className = 'relative w-full';
          resImgWrap.innerHTML = `
            <img src="${p.url}" title="Klik untuk perbesar" class="w-full max-h-56 object-contain rounded-xl border border-slate-700 cursor-zoom-in bg-black/40" onclick="event.stopPropagation(); openZoomPhoto('${p.url}')">
            <span class="text-[10px] text-slate-400 block mt-1">Klik gambar untuk zoom penuh</span>
          `;
          resGallery.appendChild(resImgWrap);
        });
      } else {
        statusForm.textContent = 'Tarik foto (.jpg/.png) ke sini, klik pilih foto, atau tekan Ctrl+V';
        thumbList.classList.add('hidden');
        resEmpty.classList.remove('hidden');
        resGallery.classList.add('hidden');
      }

      if (photoFrozenEntries.length > 0) {
        parsedSummary.classList.remove('hidden');
        countLabel.textContent = `${photoFrozenEntries.length} data Customer & Nominal siap dicocokkan`;
        parsedRows.innerHTML = '';
        photoFrozenEntries.forEach((entry, idx) => {
          const rowDiv = document.createElement('div');
          rowDiv.className = 'flex items-center gap-2 text-xs';
          rowDiv.innerHTML = `
            <input type="number" value="${entry.amount || ''}" placeholder="Nominal Rp" onchange="photoFrozenEntries[${idx}].amount = parseInt(this.value||0,10)" class="w-28 bg-[#0B132B] border border-slate-700 rounded-lg px-2 py-1 text-slate-200 font-mono text-[11px]">
            <span class="text-slate-500">→</span>
            <input type="text" list="navBranchSuggestions" value="${entry.customer || ''}" placeholder="Nama Customer NAV..." onchange="photoFrozenEntries[${idx}].customer = this.value" class="flex-1 bg-[#0B132B] border border-slate-700 rounded-lg px-2 py-1 text-cyan-300 font-semibold text-[11px]">
            <button type="button" onclick="photoFrozenEntries.splice(${idx},1); renderPhotoUI();" class="text-slate-500 hover:text-red-400 px-1">&times;</button>
          `;
          parsedRows.appendChild(rowDiv);
        });
      } else {
        parsedSummary.classList.add('hidden');
      }
    }

    window.openZoomPhoto = function(url) {
      document.getElementById('photoZoomImg').src = url;
      document.getElementById('photoZoomModal').classList.remove('hidden');
    };

    window.removePhoto = function(idx) {
      uploadedPhotos.splice(idx, 1);
      if (uploadedPhotos.length === 0) {
        photoFrozenEntries = [];
      }
      renderPhotoUI();
    };

    async function processPhotoFiles(files) {
      if (!files || !files.length) return;
      const ocrProg = document.getElementById('photoOcrProgressForm');
      const ocrBar = document.getElementById('photoOcrBarForm');
      const ocrText = document.getElementById('photoOcrTextForm');
      const resOcrBox = document.getElementById('kgResultOcrBox');
      const resOcrStatus = document.getElementById('kgResultOcrStatus');

      ocrProg.classList.remove('hidden');
      resOcrBox.classList.remove('hidden');
      isOcrRunning = true;

      for (const file of Array.from(files)) {
        if (!file.type.startsWith('image/')) continue;
        const url = URL.createObjectURL(file);
        uploadedPhotos.push({ url, name: file.name || 'Foto' });
        renderPhotoUI();

        try {
          if (typeof Tesseract === 'undefined') {
            throw new Error('Library OCR belum siap, silakan cek koneksi internet atau isi manual.');
          }
          ocrText.textContent = `Membaca teks dari ${file.name || 'foto'}...`;
          resOcrStatus.textContent = `⏳ Sedang memindai ${file.name || 'foto'} dengan OCR...`;

          const result = await Tesseract.recognize(file, 'eng', {
            logger: m => {
              if (m.status === 'recognizing text') {
                const pct = Math.round((m.progress || 0) * 100);
                ocrBar.style.width = pct + '%';
                ocrText.textContent = `Membaca teks foto (${pct}%)...`;
                resOcrStatus.textContent = `⏳ Membaca teks foto (${pct}%)...`;
              }
            }
          });

          const parsed = parseOcrTextForFrozen(result.data.text);
          parsed.forEach(item => {
            const existIdx = photoFrozenEntries.findIndex(e => e.amount === item.amount);
            if (existIdx >= 0) {
              photoFrozenEntries[existIdx].customer = item.customer;
            } else {
              photoFrozenEntries.push(item);
            }
          });

          renderPhotoUI();
          resOcrStatus.textContent = parsed.length > 0
            ? `✅ Berhasil membaca ${parsed.length} pasangan Customer & Nominal dari foto!`
            : `ℹ️ Foto tampil di atas. Jika OCR kurang jelas, silakan ketik/pilih Customer Name langsung di tabel sebelah kanan.`;

          // Jika sudah ada hasil proses (Kelapa Gading), langsung cocokan ke input tabel hasil!
          if (window.currentProcessedData && window.currentProcessedData.kg_struks_summary && parsed.length > 0) {
            applyPhotoMapToResultInputs();
          }
        } catch (err) {
          ocrText.textContent = 'Catatan OCR: ' + err.message;
          resOcrStatus.textContent = 'ℹ️ Foto ditampilkan. Silakan lengkapi Customer Name di tabel sebelah kanan.';
        }
      }

      isOcrRunning = false;
      setTimeout(() => ocrProg.classList.add('hidden'), 1500);
    }

    function applyPhotoMapToResultInputs() {
      const pMap = buildPhotoMapDict();
      let updatedCount = 0;
      document.querySelectorAll('.kg-cust-input').forEach(inp => {
        const grossAmt = parseInt(inp.dataset.gross || '0', 10);
        if (pMap[grossAmt]) {
          inp.value = pMap[grossAmt];
          const badge = document.getElementById('kg-badge-' + inp.dataset.struk);
          if (badge) {
            badge.className = 'text-[10px] px-2 py-0.5 rounded font-bold bg-cyan-950 text-cyan-300 border border-cyan-500/40';
            badge.textContent = '📸 Dari Foto';
          }
          updatedCount++;
        }
      });
      if (updatedCount > 0) {
        document.getElementById('kgResultOcrStatus').textContent = `✅ ${updatedCount} transaksi Kelapa Gading otomatis dicocokkan dari foto! Klik "Simpan Customer Name & Update Excel" untuk menerapkan.`;
      }
    }

    function renderKgEditorTable(kgList, hasDepok) {
      const card = document.getElementById('kgResultEditorCard');
      if (!kgList || kgList.length === 0) {
        card.classList.add('hidden');
        return;
      }
      card.classList.remove('hidden');
      document.getElementById('kgStrukCount').textContent = kgList.length;
      const notice = document.getElementById('kgPlacementNotice');
      if (hasDepok) {
        notice.textContent = `✓ Posisi benar: ${kgList.length} transaksi WDF Kelapa Gading otomatis ditaruh di BAWAH WDF Depok (dipisah 3 baris kosong).`;
      } else {
        notice.textContent = `ℹ️ Upload khusus Kelapa Gading (${kgList.length} transaksi). Saat dikirim ke Google Sheets, otomatis ditaruh di BAWAH WDF Depok.`;
      }

      const container = document.getElementById('kgStrukTableContainer');
      container.innerHTML = '';
      kgList.forEach(item => {
        let badgeHtml = '';
        if (item.match_source === 'photo') {
          badgeHtml = `<span id="kg-badge-${item.struk}" class="text-[10px] px-2 py-0.5 rounded font-bold bg-cyan-950 text-cyan-300 border border-cyan-500/40">📸 Dari Foto</span>`;
        } else if (item.match_source === 'ledger' || item.match_source === 'report_file') {
          badgeHtml = `<span id="kg-badge-${item.struk}" class="text-[10px] px-2 py-0.5 rounded font-bold bg-emerald-950 text-emerald-300 border border-emerald-500/40">⚡ Ledger</span>`;
        } else {
          badgeHtml = `<span id="kg-badge-${item.struk}" class="text-[10px] px-2 py-0.5 rounded font-bold bg-orange-950 text-orange-300 border border-orange-500/40">⚠️ Belum Cocok</span>`;
        }

        const rowEl = document.createElement('div');
        rowEl.className = 'p-3 flex flex-col sm:flex-row sm:items-center justify-between gap-2 hover:bg-slate-900/60';
        rowEl.innerHTML = `
          <div class="space-y-0.5">
            <div class="flex items-center space-x-2">
              <span class="font-mono font-bold text-white text-xs">${item.struk}</span>
              <span class="text-[11px] text-slate-400">${item.tanggal}</span>
              ${badgeHtml}
            </div>
            <div class="text-[11px] text-slate-400">
              Total: <strong class="text-[#FF7A00]">Rp ${item.gross.toLocaleString()}</strong> • ${item.item_count} item (${item.sample_product})
            </div>
          </div>
          <div class="sm:w-56">
            <input type="text" list="navBranchSuggestions" data-struk="${item.struk}" data-gross="${item.gross}" value="${item.customer}" placeholder="Isi Customer Name..." class="kg-cust-input w-full bg-[#0B132B] border border-slate-700 focus:border-[#00D2FF] rounded-xl px-3 py-1.5 text-xs font-bold text-cyan-300 focus:outline-none">
          </div>
        `;
        container.appendChild(rowEl);
      });
    }

    function renderExcelFilesUI() {
      if (selectedExcelFiles.length === 0) {
        fileNameDisplay.textContent = 'Klik untuk memilih file Excel atau tarik ke sini';
        excelFileChips.classList.add('hidden');
        excelFileChips.innerHTML = '';
      } else {
        fileNameDisplay.textContent = selectedExcelFiles.length === 1
          ? selectedExcelFiles[0].name
          : `${selectedExcelFiles.length} file Excel dipilih`;
        excelFileChips.classList.remove('hidden');
        excelFileChips.innerHTML = '';
        selectedExcelFiles.forEach((f, idx) => {
          const chip = document.createElement('span');
          chip.className = 'inline-flex items-center space-x-1.5 px-2.5 py-1 rounded-lg text-[11px] font-bold bg-[#0B1B36] text-cyan-300 border border-cyan-500/30';
          chip.innerHTML = `<span>📄 ${f.name}</span><button type="button" onclick="removeExcelFile(${idx})" class="text-slate-400 hover:text-red-400 font-black ml-1">&times;</button>`;
          excelFileChips.appendChild(chip);
        });
      }
      // Highlight kotak foto jika ada file Kelapa Gading / Frozen
      const hasKgFile = selectedExcelFiles.some(f => /kelapa|gading|frozen|riwayat-transaksi-/i.test(f.name));
      const photoCard = document.getElementById('kgPhotoFormCard');
      if (hasKgFile) {
        photoCard.classList.add('ring-2', 'ring-[#00D2FF]', 'shadow-lg', 'shadow-cyan-500/20');
      } else {
        photoCard.classList.remove('ring-2', 'ring-[#00D2FF]', 'shadow-lg', 'shadow-cyan-500/20');
      }
    }

    window.removeExcelFile = function(idx) {
      selectedExcelFiles.splice(idx, 1);
      renderExcelFilesUI();
    };

    function addExcelFiles(fileList) {
      for (const f of Array.from(fileList)) {
        if (f.type && f.type.startsWith('image/')) {
          processPhotoFiles([f]);
          continue;
        }
        const exists = selectedExcelFiles.some(x => x.name === f.name && x.size === f.size);
        if (!exists) {
          selectedExcelFiles.push(f);
        }
      }
      renderExcelFilesUI();
    }

    window.addEventListener('dragover', (e) => { e.preventDefault(); });
    window.addEventListener('drop', (e) => { e.preventDefault(); });

    dropZone.addEventListener('dragover', (e) => { e.preventDefault(); dropZone.classList.add('bg-blue-900/30'); });
    dropZone.addEventListener('dragleave', () => dropZone.classList.remove('bg-blue-900/30'));
    dropZone.addEventListener('drop', (e) => {
      e.preventDefault();
      dropZone.classList.remove('bg-blue-900/30');
      if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length > 0) {
        addExcelFiles(e.dataTransfer.files);
      }
    });

    fileInput.addEventListener('change', () => {
      if (fileInput.files && fileInput.files.length > 0) {
        addExcelFiles(fileInput.files);
        setTimeout(() => { fileInput.value = ''; }, 50);
      }
    });

    // Event Listener Foto Kelapa Gading (Form & Result Panel & Paste Ctrl+V)
    const photoInputForm = document.getElementById('photoInputForm');
    document.getElementById('photoDropZoneForm').addEventListener('click', () => photoInputForm.click());
    document.getElementById('btnUploadPhotoResult').addEventListener('click', () => photoInputForm.click());
    document.getElementById('kgResultPhotoDrop').addEventListener('click', () => photoInputForm.click());

    photoInputForm.addEventListener('change', () => {
      if (photoInputForm.files.length > 0) {
        processPhotoFiles(photoInputForm.files);
        photoInputForm.value = '';
      }
    });

    ['photoDropZoneForm', 'kgResultPhotoDrop'].forEach(zoneId => {
      const z = document.getElementById(zoneId);
      z.addEventListener('dragover', (e) => { e.preventDefault(); z.classList.add('border-[#FF7A00]', 'bg-blue-900/20'); });
      z.addEventListener('dragleave', () => z.classList.remove('border-[#FF7A00]', 'bg-blue-900/20'));
      z.addEventListener('drop', (e) => {
        e.preventDefault();
        z.classList.remove('border-[#FF7A00]', 'bg-blue-900/20');
        if (e.dataTransfer.files.length > 0) {
          processPhotoFiles(e.dataTransfer.files);
        }
      });
    });

    document.addEventListener('paste', (e) => {
      const items = (e.clipboardData || e.originalEvent?.clipboardData)?.items;
      if (!items) return;
      const pastedImages = [];
      for (const item of items) {
        if (item.type && item.type.startsWith('image/')) {
          const blob = item.getAsFile();
          if (blob) pastedImages.push(blob);
        }
      }
      if (pastedImages.length > 0) {
        processPhotoFiles(pastedImages);
      }
    });

    document.getElementById('btnAddManualPhotoPair').addEventListener('click', () => {
      photoFrozenEntries.push({ amount: '', customer: '' });
      renderPhotoUI();
    });

    function renderPreviewTable(previewRows) {
      const tbody = document.getElementById('previewTableBody');
      tbody.innerHTML = '';
      previewRows.forEach(row => {
        const tr = document.createElement('tr');
        if (row.is_divider) {
          tr.className = 'bg-gradient-to-r from-[#040812] via-[#0C1B3E] to-[#040812] text-cyan-300 font-bold text-center border-y-2 border-[#FF5E36]';
          tr.innerHTML = `<td colspan="13" class="py-2.5 text-xs tracking-wider uppercase"><span class="text-[#FF7A00] mr-2">✦</span>${row.title}<span class="text-[#FF7A00] ml-2">✦</span></td>`;
        } else {
          tr.className = row.is_first_in_struk ? (row.is_frozen ? 'bg-cyan-950/30 font-medium' : 'bg-blue-950/25 font-medium') : 'hover:bg-slate-800/40';
          let custBadge = '';
          if (row.is_frozen || (row.customer.startsWith('NAV') && row.customer !== 'NAV Depok')) {
            custBadge = `<span class="inline-flex items-center px-2 py-0.5 rounded text-[11px] font-extrabold bg-cyan-950/80 text-cyan-300 border border-cyan-500/40 shadow-sm"><span class="mr-1">❄️</span>${row.customer}</span>`;
          } else if (row.customer === 'NAV Depok') {
            custBadge = `<span class="px-2 py-0.5 rounded text-[11px] font-bold bg-blue-950/80 text-blue-300 border border-blue-600/30">${row.customer}</span>`;
          } else if (row.customer === 'CASH') {
            custBadge = `<span class="px-2 py-0.5 rounded text-[11px] font-bold bg-emerald-950/80 text-emerald-300 border border-emerald-600/30">${row.customer}</span>`;
          } else {
            custBadge = `<span class="px-2 py-0.5 rounded text-[11px] font-bold bg-slate-800 text-slate-300 border border-slate-700">${row.customer}</span>`;
          }

          tr.innerHTML = `
            <td class="p-3 font-mono text-xs text-slate-300">${row.struk}</td>
            <td class="p-3 whitespace-nowrap text-slate-300">${row.tanggal}</td>
            <td class="p-3 whitespace-nowrap text-slate-300">${row.outlet}</td>
            <td class="p-3 whitespace-nowrap">${custBadge}</td>
            <td class="p-3 text-slate-200">${row.produk}</td>
            <td class="p-3 text-right font-medium text-slate-200">${row.qty}</td>
            <td class="p-3 text-right font-medium text-slate-200">${Number(row.harga_satuan || 0).toLocaleString()}</td>
            <td class="p-3 text-right font-mono text-slate-400">${row.formula_harga}</td>
            <td class="p-3 text-right font-mono font-semibold text-slate-100">${row.formula_gross || '-'}</td>
            <td class="p-3 text-right font-mono text-slate-400">${row.formula_disc || '-'}</td>
            <td class="p-3 text-right font-mono text-slate-400">${row.formula_tax || '-'}</td>
            <td class="p-3 text-right font-mono font-bold text-[#38BDF8]">${row.formula_net || '-'}</td>
            <td class="p-3 text-center text-xs font-bold text-slate-300">${row.rekening || '-'}</td>
          `;
        }
        tbody.appendChild(tr);
      });
    }

    uploadForm.addEventListener('submit', async (e) => {
      e.preventDefault();
      if (!selectedExcelFiles.length) {
        alert('Silakan pilih minimal satu file Excel (.xlsx) terlebih dahulu!');
        return;
      }

      const formData = new FormData();
      for (let i = 0; i < selectedExcelFiles.length; i++) {
        formData.append('file', selectedExcelFiles[i]);
      }
      formData.append('sheet_name', document.getElementById('sheetName').value);
      formData.append('photo_frozen_map', JSON.stringify(buildPhotoMapDict()));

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
        document.getElementById('statDepok').textContent = (data.summary.total_depok || 0).toLocaleString();
        document.getElementById('statFrozen').textContent = (data.summary.total_frozen || 0).toLocaleString();
        document.getElementById('statFrozenGross').textContent = 'Rp ' + (data.summary.total_frozen_gross || 0).toLocaleString();
        document.getElementById('statGross').textContent = 'Rp ' + data.summary.total_gross.toLocaleString();
        document.getElementById('statNet').textContent = 'Rp ' + data.summary.total_net.toLocaleString();

        window.currentProcessedData = data;
        renderPreviewTable(data.preview_rows || []);
        renderKgEditorTable(data.kg_struks_summary || [], data.has_depok);
        renderPhotoUI();

        resultSection.classList.remove('hidden');

      } catch (err) {
        loadingState.classList.add('hidden');
        alert('Terjadi kesalahan saat mengolah file: ' + err.message);
      }
    });

    // Simpan perubahan Customer Name Kelapa Gading dari Foto / Edit Manual
    document.getElementById('btnApplyKgCustomers').addEventListener('click', async () => {
      if (!window.currentProcessedData) return;
      const overrides = {};
      document.querySelectorAll('.kg-cust-input').forEach(inp => {
        const struk = inp.dataset.struk;
        const val = inp.value.trim();
        if (struk && val) overrides[struk] = val;
      });

      const btn = document.getElementById('btnApplyKgCustomers');
      const oldLabel = btn.textContent;
      btn.disabled = true;
      btn.textContent = 'Menyimpan...';

      try {
        const resp = await fetch('/api/rebuild-excel', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            batch_id: window.currentProcessedData.batch_id,
            sheet_name: window.currentProcessedData.sheet_name,
            rows: window.currentProcessedData.rows,
            customer_overrides: overrides
          })
        });
        const txt = await resp.text();
        let res;
        try { res = JSON.parse(txt); } catch (e) { throw new Error('Respon server tidak valid (' + resp.status + ')'); }

        btn.disabled = false;
        btn.textContent = oldLabel;

        if (!resp.ok) {
          alert('Gagal memperbarui: ' + (res.error || 'Unknown error'));
          return;
        }

        window.currentProcessedData.rows = res.rows;
        window.currentProcessedData.excel_base64 = res.excel_base64;
        window.currentProcessedData.preview_rows = res.preview_rows;
        renderPreviewTable(res.preview_rows || []);
        alert('Customer Name WDF Kelapa Gading berhasil diperbarui pada file Excel & data Google Sheets!');
      } catch (err) {
        btn.disabled = false;
        btn.textContent = oldLabel;
        alert('Error: ' + err.message);
      }
    });

    // Download Excel dari Base64 Blob agar tidak pernah error File Tidak Ditemukan di Vercel
    document.getElementById('btnDownload').addEventListener('click', () => {
      const d = window.currentProcessedData;
      if (!d) return;
      if (d.excel_base64) {
        const byteChars = atob(d.excel_base64);
        const byteNums = new Array(byteChars.length);
        for (let i = 0; i < byteChars.length; i++) {
          byteNums[i] = byteChars.charCodeAt(i);
        }
        const blob = new Blob([new Uint8Array(byteNums)], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
        const link = document.createElement('a');
        link.href = URL.createObjectURL(blob);
        link.download = d.filename || ('FERNOVA_Rekap_' + (d.sheet_name || 'Nov') + '.xlsx');
        document.body.appendChild(link);
        link.click();
        link.remove();
      } else {
        window.location.href = d.download_param || d.download_url;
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

      const syncPayload = {
        webhook_url: url,
        batch_id: window.currentProcessedData.batch_id,
        sheet_name: window.currentProcessedData.sheet_name,
        rows: window.currentProcessedData.rows,
        has_depok: window.currentProcessedData.has_depok,
        has_kelapa_gading: window.currentProcessedData.has_kelapa_gading
      };

      try {
        const resp = await fetch('/api/sync-google-sheets', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify(syncPayload)
        });

        const text = await resp.text();
        let res = null;
        try {
          res = JSON.parse(text);
        } catch (parseErr) {
          // Jika server Vercel timeout (504 HTML), lakukan fallback kirim langsung ke Google Apps Script dari browser
          if (resp.status === 504 || resp.status >= 502) {
            await fetch(url, {
              method: 'POST',
              mode: 'no-cors',
              headers: { 'Content-Type': 'text/plain;charset=utf-8' },
              body: JSON.stringify({
                sheet_name: syncPayload.sheet_name,
                rows: syncPayload.rows,
                has_depok: syncPayload.has_depok,
                has_kelapa_gading: syncPayload.has_kelapa_gading
              })
            });
            btn.disabled = false;
            btnText.textContent = 'Kirim Sekarang';
            alert('FERNOVA SYSTEM: Data telah dikirim via jalur langsung ke Google Spreadsheet Anda! Silakan cek tab "' + syncPayload.sheet_name + '".');
            syncModal.classList.add('hidden');
            return;
          }
          throw new Error('Server mengembalikan respon tidak valid (Status ' + resp.status + ')');
        }

        btn.disabled = false;
        btnText.textContent = 'Kirim Sekarang';

        if (resp.ok && res && res.status === 'success') {
          alert('FERNOVA SYSTEM: Berhasil! Seluruh data transaksi dan rumusnya sudah otomatis masuk ke Google Spreadsheet Anda!');
          syncModal.classList.add('hidden');
        } else {
          alert('Gagal mengirim ke Google Sheets: ' + ((res && (res.message || res.error)) || 'Status ' + resp.status));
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

class SimpleHTMLTableParser(HTMLParser):
    def __init__(self):
        super().__init__()
        self.in_td = False
        self.current_row = []
        self.rows = []
        self.current_cell = []

    def handle_starttag(self, tag, attrs):
        t = tag.lower()
        if t == "tr":
            self.current_row = []
        elif t in ("td", "th"):
            self.in_td = True
            self.current_cell = []

    def handle_data(self, data):
        if self.in_td:
            self.current_cell.append(data)

    def handle_endtag(self, tag):
        t = tag.lower()
        if t in ("td", "th") and self.in_td:
            self.in_td = False
            self.current_row.append("".join(self.current_cell).strip())
        elif t == "tr":
            if any(c != "" for c in self.current_row):
                self.rows.append(self.current_row)
            self.current_row = []

def decode_text_bytes(raw_bytes):
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            return raw_bytes.decode(enc)
        except Exception:
            continue
    return raw_bytes.decode("utf-8", errors="ignore")

def read_any_table_sheets(raw_bytes, filename):
    """Membaca berbagai format tabel (.xlsx, .xls, .csv, .tsv, .txt, .html, .json) menjadi dict {sheet_name: 2D_rows}."""
    fname = (filename or "").lower()
    sheets = {}

    # 1. ZIP / OOXML (.xlsx, .xlsm)
    if raw_bytes[:2] == b"PK" or fname.endswith((".xlsx", ".xlsm")):
        try:
            wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True)
            for sname in wb.sheetnames:
                ws = wb[sname]
                srows = []
                for r in range(1, ws.max_row + 1):
                    row_vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
                    if any(v is not None and str(v).strip() != "" for v in row_vals):
                        srows.append(row_vals)
                sheets[sname] = srows
            return sheets
        except Exception:
            pass

    # 2. Legacy Binary Excel (.xls OLE2) via xlrd
    if (raw_bytes[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" or fname.endswith(".xls")) and xlrd is not None:
        try:
            book = xlrd.open_workbook(file_contents=raw_bytes)
            for sname in book.sheet_names():
                sh = book.sheet_by_name(sname)
                srows = []
                for r in range(sh.nrows):
                    row_vals = []
                    for c in range(sh.ncols):
                        cell = sh.cell(r, c)
                        val = cell.value
                        if cell.ctype == xlrd.XL_CELL_DATE:
                            try:
                                dt = xlrd.xldate_as_datetime(val, book.datemode)
                                val = dt
                            except Exception:
                                pass
                        row_vals.append(val)
                    if any(v is not None and str(v).strip() != "" for v in row_vals):
                        srows.append(row_vals)
                sheets[sname] = srows
            return sheets
        except Exception:
            pass

    # 3. Text-based formats (HTML table, JSON, CSV/TSV/semicolon/pipe)
    text = decode_text_bytes(raw_bytes).strip()
    if not text:
        return {}

    # 3a. HTML Table (termasuk .xls hasil export HTML)
    if "<table" in text.lower() or ("<tr" in text.lower() and "<td" in text.lower()):
        parser = SimpleHTMLTableParser()
        parser.feed(text)
        if parser.rows:
            return {"Sheet1": parser.rows}

    # 3b. JSON Table (list of dicts or 2D list)
    if text.startswith("[") or text.startswith("{"):
        try:
            obj = json.loads(text)
            if isinstance(obj, dict):
                for k, v in obj.items():
                    if isinstance(v, list):
                        obj = v
                        break
            if isinstance(obj, list) and len(obj) > 0:
                if isinstance(obj[0], dict):
                    keys = list(dict.fromkeys(k for item in obj if isinstance(item, dict) for k in item.keys()))
                    srows = [keys] + [[item.get(k, "") for k in keys] for item in obj if isinstance(item, dict)]
                    return {"Sheet1": srows}
                elif isinstance(obj[0], list):
                    return {"Sheet1": obj}
        except Exception:
            pass

    # 3c. Delimited Text (CSV, TSV, semicolon, pipe)
    lines = [ln for ln in text.splitlines() if ln.strip()]
    if lines:
        sample = "\n".join(lines[:10])
        best_delim = ","
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
            best_delim = dialect.delimiter
        except Exception:
            counts = {d: sample.count(d) for d in (",", ";", "\t", "|")}
            best_delim = max(counts, key=counts.get)
            if counts[best_delim] == 0:
                best_delim = "\t" if "\t" in sample else ","
        reader = csv.reader(io.StringIO(text), delimiter=best_delim)
        srows = [row for row in reader if any(str(c).strip() != "" for c in row)]
        if srows and max(len(r) for r in srows) >= 2:
            return {"Sheet1": srows}

    return {}

def parse_frozen_report_rows(rows):
    f_map = {}
    for row in rows:
        if len(row) < 3:
            continue
        # Cari kolom NAV ... dan nominal di baris
        cust_str = ""
        gross_clean = 0
        for idx, cell in enumerate(row):
            s = str(cell or "").strip()
            if not cust_str and s.lower().startswith("nav"):
                cust_str = s
            elif cust_str and not gross_clean:
                val = safe_float(cell, 0)
                if val >= 10000:
                    gross_clean = val
                    break
        if cust_str and gross_clean > 0:
            f_map[int(round(gross_clean))] = cust_str
    return f_map

def parse_frozen_report_file(wb):
    f_map = {}
    summary_ws = None
    for name in wb.sheetnames:
        if "summary" in name.lower():
            summary_ws = wb[name]
            break
    if not summary_ws:
        summary_ws = wb.active

    rows = [[summary_ws.cell(r, c).value for c in range(1, summary_ws.max_column + 1)] for r in range(1, summary_ws.max_row + 1)]
    return parse_frozen_report_rows(rows)

COLUMN_ALIASES = {
    "struk": ["no. struk", "no struk", "struk", "faktur number", "no faktur", "no. faktur", "faktur", "invoice", "no invoice", "no. invoice", "no. nota", "nota", "kode transaksi", "order id", "id transaksi", "receipt"],
    "tanggal": ["tanggal", "date", "tgl", "tanggal transaksi", "created at", "order date"],
    "jam": ["jam", "time", "pukul", "waktu"],
    "outlet": ["nama outlet", "outlet", "cabang", "toko", "store", "branch", "lokasi"],
    "pelanggan": ["nama pelanggan", "pelanggan", "customer name", "customer", "member", "pembeli", "klien", "nama customer"],
    "produk": ["produk", "product", "nama produk", "item", "menu", "barang", "nama barang", "deskripsi", "item name"],
    "qty": ["jumlah produk", "qty", "jumlah", "kuantitas", "quantity", "jml"],
    "harga": ["harga per produk", "harga satuan", "harga jual", "harga", "price", "unit price"],
    "subtotal": ["subtotal", "gross sales", "gross", "total harga", "total"],
    "disc_p": ["diskon produk", "diskon", "disc", "discount", "potongan"],
    "disc_t": ["diskon transaksi"],
    "tax": ["pajak", "tax", "ppn", "pb1"],
    "kode_byr": ["kode pembayaran", "kode bayar", "payment code"],
    "metode": ["metode pembayaran", "metode", "payment method", "pembayaran", "jenis bayar"]
}

def detect_header_and_col_map(rows):
    best_idx = None
    best_score = 0
    best_map = {}

    scan_limit = min(15, len(rows))
    for r_idx in range(scan_limit):
        row = rows[r_idx]
        col_map = {}
        score = 0
        for c_idx, cell in enumerate(row):
            h = str(cell or "").strip().lower()
            if not h:
                continue
            for key, aliases in COLUMN_ALIASES.items():
                if key in col_map:
                    continue
                if h in aliases or any(h == al for al in aliases):
                    col_map[key] = c_idx
                    score += 2
                    break
            else:
                for key, aliases in COLUMN_ALIASES.items():
                    if key in col_map:
                        continue
                    if any(al in h for al in aliases):
                        col_map[key] = c_idx
                        score += 1
                        break
        if score > best_score:
            best_score = score
            best_idx = r_idx
            best_map = col_map

    # Fallback tabel umum: jika ada minimal 2 kolom non-kosong di baris pertama & belum ketemu header POS
    if best_idx is None or best_score < 2:
        for r_idx in range(scan_limit):
            non_empty = [c_idx for c_idx, cell in enumerate(rows[r_idx]) if str(cell or "").strip() != ""]
            if len(non_empty) >= 2:
                return r_idx, {}
        return None, {}

    return best_idx, best_map

def safe_float(val, default=0.0):
    if val is None:
        return default
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if not s or s == "-":
        return default
    # Handle Indonesian / standard number formats like "Rp 19.000", "1,500", etc.
    cleaned = re.sub(r"[^\d.,-]", "", s)
    if not cleaned:
        return default
    if "." in cleaned and "," in cleaned:
        if cleaned.rfind(",") > cleaned.rfind("."):
            cleaned = cleaned.replace(".", "").replace(",", ".")
        else:
            cleaned = cleaned.replace(",", "")
    elif "." in cleaned:
        parts = cleaned.split(".")
        if len(parts[-1]) == 3 and len(parts) > 1:
            cleaned = cleaned.replace(".", "")
    elif "," in cleaned:
        parts = cleaned.split(",")
        if len(parts[-1]) == 3 and len(parts) > 1:
            cleaned = cleaned.replace(",", "")
        else:
            cleaned = cleaned.replace(",", ".")
    try:
        return float(cleaned)
    except ValueError:
        return default

def build_workbook_from_rows(target_sheet, raw_rows, output_filepath=None):
    wb_out = openpyxl.Workbook()
    ws_out = wb_out.active
    ws_out.title = target_sheet or "Nov"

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

    start_data_row = 6
    curr_row = start_data_row

    for row_vals in raw_rows:
        for c_idx in range(20):
            val = row_vals[c_idx] if c_idx < len(row_vals) else ""
            if val == "" or val is None:
                continue
            if c_idx in (10, 11) and val == "0":
                val = 0.0
            elif c_idx == 10 and isinstance(val, str) and val.isdigit():
                val = float(val)
            ws_out.cell(row=curr_row, column=c_idx + 1, value=val)
        curr_row += 1

    last_data_row = max(start_data_row, curr_row - 1)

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

    buf = io.BytesIO()
    wb_out.save(buf)
    excel_bytes = buf.getvalue()
    if output_filepath:
        with open(output_filepath, "wb") as f_out:
            f_out.write(excel_bytes)
    return base64.b64encode(excel_bytes).decode("ascii")

def execute_process_file():
    uploaded_files = request.files.getlist("file")
    if not uploaded_files or uploaded_files[0].filename == "":
        return jsonify({"error": "File tidak ditemukan dalam request"}), 400

    target_sheet = request.form.get("sheet_name", "Nov").strip()
    batch_id = str(uuid.uuid4())[:8]

    # Peta Customer Name hasil bacaan foto (dari frontend OCR / input manual)
    photo_frozen_map = {}
    raw_photo_map = request.form.get("photo_frozen_map", "").strip()
    if raw_photo_map:
        try:
            parsed_pm = json.loads(raw_photo_map)
            if isinstance(parsed_pm, dict):
                for k, v in parsed_pm.items():
                    amt = int(round(safe_float(k, 0)))
                    cust = str(v or "").strip()
                    if amt > 0 and cust:
                        photo_frozen_map[amt] = cust
        except Exception:
            pass

    orders = defaultdict(list)
    order_order = []
    dynamic_frozen_map = {}

    try:
        auto_struk_counter = 1
        for file in uploaded_files:
            if not file.filename:
                continue
            fname_lower = file.filename.lower()
            # Lewati file gambar jika tidak sengaja ikut terpilih di input tabel
            if fname_lower.endswith((".png", ".jpg", ".jpeg", ".webp", ".gif", ".bmp")):
                continue

            raw_bytes = file.read()
            if not raw_bytes:
                continue

            sheets_dict = read_any_table_sheets(raw_bytes, file.filename)
            if not sheets_dict:
                return jsonify({"error": f"File '{file.filename}' tidak terdeteksi sebagai tabel yang valid. Gunakan file tabel (.xlsx, .xls, .csv, .tsv, .html, atau .json)."}), 400

            sheet_names_list = list(sheets_dict.keys())
            is_frozen_wb = any("summary" in name.lower() for name in sheet_names_list)

            if is_frozen_wb:
                for sname, srows in sheets_dict.items():
                    if "summary" in sname.lower():
                        parsed_f = parse_frozen_report_rows(srows)
                        if parsed_f:
                            dynamic_frozen_map.update(parsed_f)
                        break
                continue

            # Ambil sheet pertama yang berisi data tabel valid
            active_rows = []
            for sname, srows in sheets_dict.items():
                if len(srows) >= 2:
                    active_rows = srows
                    break
            if not active_rows:
                active_rows = sheets_dict[sheet_names_list[0]]

            header_row_idx, col_map = detect_header_and_col_map(active_rows)
            if header_row_idx is None:
                return jsonify({"error": f"Tidak ditemukan baris tabel pada '{file.filename}'."}), 400

            # Cek apakah ini sebenarnya file Report Penjualan Frozen (tidak ada kolom produk/struk, tapi ada baris NAV + nominal)
            if "struk" not in col_map and "produk" not in col_map:
                parsed_f = parse_frozen_report_rows(active_rows)
                if parsed_f:
                    dynamic_frozen_map.update(parsed_f)
                    continue

            def cell_at(row_arr, key, default_idx=None):
                idx = col_map.get(key)
                if idx is None and not col_map and default_idx is not None:
                    idx = default_idx
                if idx is not None and 0 <= idx < len(row_arr):
                    return row_arr[idx]
                return None

            for r_idx in range(header_row_idx + 1, len(active_rows)):
                row_arr = active_rows[r_idx]
                if not any(v is not None and str(v).strip() != "" for v in row_arr):
                    continue

                raw_struk = cell_at(row_arr, "struk", 0 if not col_map else None)
                struk_str = str(raw_struk or "").strip()
                if struk_str.lower() in ("total", "no. struk", "faktur number", "grand total"):
                    continue

                produk_val = str(cell_at(row_arr, "produk", 5 if not col_map else None) or "").strip()
                if not produk_val and not struk_str:
                    continue

                if not struk_str:
                    # Tabel umum tanpa kolom No. Struk -> buat nomor struk otomatis per baris
                    struk_str = f"AUTO-{auto_struk_counter:04d}"
                    auto_struk_counter += 1

                if struk_str not in orders:
                    order_order.append(struk_str)

                outlet_val = str(cell_at(row_arr, "outlet") or "WDF DEPOK").strip()
                tgl_raw = cell_at(row_arr, "tanggal")
                if isinstance(tgl_raw, (datetime.date, datetime.datetime)):
                    tgl_str = tgl_raw.strftime("%d-%m-%Y")
                else:
                    tgl_str = str(tgl_raw or "").strip()

                jam_raw = cell_at(row_arr, "jam")
                if isinstance(jam_raw, (datetime.time, datetime.datetime)):
                    jam_str = jam_raw.strftime("%H:%M:%S")
                else:
                    jam_str = str(jam_raw or "").strip()

                qty_val = safe_float(cell_at(row_arr, "qty"), 1.0)
                if qty_val <= 0:
                    qty_val = 1.0
                harga_val = safe_float(cell_at(row_arr, "harga"), -1.0)
                if harga_val < 0:
                    subtotal_val = safe_float(cell_at(row_arr, "subtotal"), 0.0)
                    harga_val = (subtotal_val / qty_val) if (subtotal_val > 0 and qty_val > 0) else 0.0

                row_data = {
                    "struk": struk_str,
                    "tanggal": tgl_str,
                    "jam": jam_str,
                    "outlet": outlet_val,
                    "pelanggan": str(cell_at(row_arr, "pelanggan") or "").strip(),
                    "produk": produk_val or "Item Transaksi",
                    "qty": qty_val,
                    "harga_satuan": harga_val,
                    "disc_produk": safe_float(cell_at(row_arr, "disc_p"), 0.0),
                    "disc_transaksi": safe_float(cell_at(row_arr, "disc_t"), 0.0),
                    "raw_pajak": safe_float(cell_at(row_arr, "tax"), 0.0),
                    "kode_bayar": str(cell_at(row_arr, "kode_byr") or "").strip(),
                    "metode_bayar": str(cell_at(row_arr, "metode") or "").strip()
                }
                orders[struk_str].append(row_data)

        if not order_order:
            return jsonify({"error": "Tidak ada baris data transaksi yang terdeteksi dalam tabel file yang diupload."}), 400

        # Pisahkan transaksi menjadi 2 kelompok:
        # 1. Kelompok WDF Depok & Reguler (di atas)
        # 2. Kelompok WDF Kelapa Gading & Frozen (SELALU berada di bawah WDF Depok dengan 3 baris pemisah)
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

        curr_row = 6
        preview_rows = []
        raw_rows_for_sync = []
        kg_struks_summary = []
        total_gross_nominal = 0
        total_net_nominal = 0

        for group_idx, (group_type, struk_list) in enumerate(struk_groups):
            if group_idx > 0:
                # 3 baris kosong pemisah antara WDF Depok dan WDF Kelapa Gading
                curr_row += 3
                raw_rows_for_sync.extend([[""] * 20, [""] * 20, [""] * 20])
                preview_rows.append({
                    "is_divider": True,
                    "title": "--- Pemisah 3 Baris Kosong: Kelompok WDF Kelapa Gading / Frozen (Di Bawah WDF Depok) ---"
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
                    gross_key = int(round(inv_gross_nominal))
                    match_source = "unmatched"
                    if gross_key in photo_frozen_map:
                        customer_name = photo_frozen_map[gross_key]
                        match_source = "photo"
                    elif pelanggan_str and "nav" in pelanggan_str.lower() and pelanggan_str.lower() != "nav kelapa gading":
                        customer_name = pelanggan_str
                        match_source = "pos"
                    elif gross_key in dynamic_frozen_map:
                        customer_name = dynamic_frozen_map[gross_key]
                        match_source = "report_file"
                    else:
                        is_nov = target_sheet.lower().startswith("nov")
                        if is_nov:
                            matched_cust = BUILTIN_FROZEN_NOV_MAP.get(gross_key) or BUILTIN_FROZEN_OKT_MAP.get(gross_key)
                        else:
                            matched_cust = BUILTIN_FROZEN_OKT_MAP.get(gross_key) or BUILTIN_FROZEN_NOV_MAP.get(gross_key)

                        if matched_cust:
                            customer_name = matched_cust
                            match_source = "ledger"
                        elif pelanggan_str:
                            customer_name = f"NAV {pelanggan_str}"
                            match_source = "pos"
                        else:
                            customer_name = "NAV Kelapa Gading"
                            match_source = "unmatched"

                    kg_struks_summary.append({
                        "struk": struk,
                        "tanggal": first_item["tanggal"],
                        "jam": first_item["jam"],
                        "outlet": outlet_str,
                        "gross": gross_key,
                        "item_count": len(items),
                        "sample_product": first_item["produk"],
                        "customer": customer_name,
                        "match_source": match_source
                    })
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
                    formula_gross = ""
                    formula_disc = ""
                    formula_tax = ""
                    formula_net = ""
                    admin_formula_str = ""

                    if idx == 0:
                        formula_gross = f"=SUM(I{r})" if first_row_inv == last_row_inv else f"=SUM(I{first_row_inv}:I{last_row_inv})"
                        formula_disc = disc_formula_str
                        formula_tax = tax_formula_str
                        formula_net = f"=J{r}-K{r}+L{r}"
                        if transaction_type == "MALL_SEMANGGI":
                            admin_formula_str = f"=(M{r}*25%)+(M{r}*0.781%)"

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

        output_filename = f"FERNOVA_Rekap_{target_sheet}_{batch_id}.xlsx"
        output_filepath = os.path.join(EXPORT_DIR, output_filename)
        excel_base64 = build_workbook_from_rows(target_sheet, raw_rows_for_sync, output_filepath)

        BATCH_CACHE[batch_id] = {
            "sheet_name": target_sheet,
            "rows": raw_rows_for_sync
        }

        return jsonify({
            "status": "success",
            "batch_id": batch_id,
            "sheet_name": target_sheet,
            "filename": output_filename,
            "download_url": f"/api/download/{output_filename}",
            "download_param": f"/?download={output_filename}",
            "excel_base64": excel_base64,
            "has_depok": len(depok_struks) > 0,
            "has_kelapa_gading": len(kg_struks) > 0,
            "kg_struks_summary": kg_struks_summary,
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

def execute_rebuild_excel():
    data = request.json or {}
    target_sheet = str(data.get("sheet_name", "Nov")).strip()
    rows = data.get("rows") or []
    overrides = data.get("customer_overrides") or {}
    batch_id = data.get("batch_id") or str(uuid.uuid4())[:8]

    if not rows:
        return jsonify({"error": "Data baris tidak ditemukan."}), 400

    updated_rows = []
    for row in rows:
        r_copy = list(row)
        struk = str(r_copy[0] or "").strip() if len(r_copy) > 0 else ""
        if struk and struk in overrides and str(overrides[struk]).strip():
            r_copy[4] = str(overrides[struk]).strip()
        updated_rows.append(r_copy)

    # Rebuild preview_rows (ambil maksimal 12 dari Depok dan 12 dari Kelapa Gading)
    preview_rows = []
    depok_cnt = 0
    kg_cnt = 0
    divider_added = False
    seen_struk = set()

    for r_copy in updated_rows:
        if not r_copy[0]:
            if not divider_added and depok_cnt > 0:
                preview_rows.append({
                    "is_divider": True,
                    "title": "--- Pemisah 3 Baris Kosong: Kelompok WDF Kelapa Gading / Frozen (Di Bawah WDF Depok) ---"
                })
                divider_added = True
            continue

        struk = str(r_copy[0])
        is_first = struk not in seen_struk
        seen_struk.add(struk)
        outlet_str = str(r_copy[2] or "")
        prod_str = str(r_copy[5] or "")
        is_kg = ("KELAPA GADING" in outlet_str.upper()) or ("frozen" in prod_str.lower())

        if is_kg:
            if not divider_added and depok_cnt > 0:
                preview_rows.append({
                    "is_divider": True,
                    "title": "--- Pemisah 3 Baris Kosong: Kelompok WDF Kelapa Gading / Frozen (Di Bawah WDF Depok) ---"
                })
                divider_added = True
            if kg_cnt >= 12:
                continue
            kg_cnt += 1
        else:
            if depok_cnt >= 12:
                continue
            depok_cnt += 1

        rekening = ""
        if is_first:
            if r_copy[14]:
                rekening = "Dana Tunai"
            elif r_copy[15]:
                rekening = "Rek BCA"
            elif r_copy[17]:
                rekening = "Rek BRI/Mandiri"
            else:
                rekening = "Rek PT"

        preview_rows.append({
            "is_divider": False,
            "is_first_in_struk": is_first,
            "struk": struk,
            "tanggal": r_copy[1],
            "outlet": outlet_str,
            "customer": r_copy[4],
            "is_frozen": is_kg,
            "produk": prod_str,
            "qty": r_copy[6],
            "harga_satuan": r_copy[7],
            "formula_harga": r_copy[8],
            "formula_gross": r_copy[9],
            "formula_disc": r_copy[10] if r_copy[10] != "" else "0",
            "formula_tax": r_copy[11] if r_copy[11] != "" else "0",
            "formula_net": r_copy[12],
            "rekening": rekening
        })

    output_filename = f"FERNOVA_Rekap_{target_sheet}_{batch_id}.xlsx"
    output_filepath = os.path.join(EXPORT_DIR, output_filename)
    excel_base64 = build_workbook_from_rows(target_sheet, updated_rows, output_filepath)

    BATCH_CACHE[batch_id] = {
        "sheet_name": target_sheet,
        "rows": updated_rows
    }

    return jsonify({
        "status": "success",
        "filename": output_filename,
        "download_url": f"/api/download/{output_filename}",
        "download_param": f"/?download={output_filename}",
        "excel_base64": excel_base64,
        "rows": updated_rows,
        "preview_rows": preview_rows
    })

def execute_sync():
    data = request.json or {}
    webhook_url = data.get("webhook_url") or DEFAULT_WEBHOOK_URL
    batch_id = data.get("batch_id")
    sheet_name = data.get("sheet_name", "Nov")
    rows = data.get("rows")
    has_depok = data.get("has_depok", True)
    has_kelapa_gading = data.get("has_kelapa_gading", False)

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
        "rows": rows,
        "has_depok": has_depok,
        "has_kelapa_gading": has_kelapa_gading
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
    except urllib.error.HTTPError as he:
        err_body = he.read().decode("utf-8", errors="ignore")[:300]
        return jsonify({"error": f"Google Apps Script HTTP {he.code}: {err_body}"}), 500
    except Exception as e:
        return jsonify({"error": f"Gagal menghubungi Google Apps Script: {str(e)}"}), 500

def execute_download(filename):
    file_path = os.path.join(EXPORT_DIR, filename)
    if os.path.exists(file_path):
        return send_file(file_path, as_attachment=True, download_name=filename)
    return jsonify({"error": "File tidak ditemukan"}), 404

def render_home_page():
    resp = make_response(render_template_string(HTML_TEMPLATE, logo_uri=FERNOVA_LOGO_DATA_URI))
    resp.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
    resp.headers["Pragma"] = "no-cache"
    return resp

@app.route("/", methods=["GET", "POST"])
@app.route("/api", methods=["GET", "POST"])
@app.route("/api/index", methods=["GET", "POST"])
@app.route("/api/index.py", methods=["GET", "POST"])
@app.route("/api/process", methods=["GET", "POST"])
@app.route("/process", methods=["GET", "POST"])
@app.route("/api/rebuild-excel", methods=["POST"])
@app.route("/rebuild-excel", methods=["POST"])
@app.route("/api/sync-google-sheets", methods=["GET", "POST"])
@app.route("/sync-google-sheets", methods=["GET", "POST"])
def universal_handler():
    if request.method == "POST":
        if "file" in request.files or len(request.files) > 0:
            return execute_process_file()
        elif request.is_json:
            body = request.json or {}
            if "customer_overrides" in body or "/rebuild-excel" in request.path:
                return execute_rebuild_excel()
            return execute_sync()

    dl_name = request.args.get("download")
    if not dl_name:
        orig_uri = request.headers.get("x-matched-path") or request.headers.get("x-vercel-matched-path") or request.path
        if "/download/" in orig_uri:
            dl_name = orig_uri.split("/download/")[-1]
    if dl_name:
        return execute_download(dl_name)

    return render_home_page()

@app.route("/api/download/<filename>")
@app.route("/download/<filename>")
def download_route(filename):
    return execute_download(filename)

@app.route("/api/rebuild-excel", methods=["POST"])
@app.route("/rebuild-excel", methods=["POST"])
def rebuild_route():
    return execute_rebuild_excel()

@app.route("/api/sync-google-sheets", methods=["POST"])
@app.route("/sync-google-sheets", methods=["POST"])
def sync_route():
    return execute_sync()

@app.errorhandler(404)
def handle_404(e):
    if request.method == "POST":
        if "file" in request.files or len(request.files) > 0:
            return execute_process_file()
        elif request.is_json:
            body = request.json or {}
            if "customer_overrides" in body or "/rebuild-excel" in request.path:
                return execute_rebuild_excel()
            return execute_sync()
    if request.method == "GET" and not request.path.startswith("/api/download"):
        return render_home_page()
    return jsonify({"error": "Not found"}), 404

handler = app

if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=True)
