@echo off
title Otomatisasi Rekap POS WDF ke Google Spreadsheet
echo ========================================================
echo   Menjalankan Web Aplikasi Otomatisasi Excel WDF...
echo ========================================================
echo.
start http://127.0.0.1:5000
python app.py
pause
