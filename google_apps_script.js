/**
 * ====================================================
 * FERNOVA SYSTEM — PUSH OTOMATIS KE SPREADSHEET WDF
 * ====================================================
 * Versi: FERNOVA v2.5 (POS Rekap & Frozen Intelligence)
 * Cara Pasang:
 * 1. Di Google Spreadsheet Anda, klik menu "Extensions" (Ekstensi) > "Apps Script".
 * 2. Hapus semua kode default, lalu tempelkan (paste) seluruh kode di bawah ini.
 * 3. Klik tombol "Deploy" (Terapkan) di pojok kanan atas > "New deployment" (Penerapan baru).
 * 4. Pada jenis penerapan (Select type), pilih "Web app".
 * 5. Setelan:
 *    - Description: "FERNOVA SYSTEM — Sinkronisasi Rekap POS WDF"
 *    - Execute as: "Me" (Email Google Anda)
 *    - Who has access: "Anyone" (Siapa saja)
 * 6. Klik "Deploy", beri izin akses Google jika diminta.
 * 7. Salin "Web App URL" yang diberikan, lalu paste ke Web Aplikasi FERNOVA!
 */

function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    var targetSheetName = data.sheet_name || "Nov";
    var rows = data.rows || [];

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(targetSheetName);

    if (!sheet) {
      sheet = ss.insertSheet(targetSheetName);
    }

    // Tulis baris transaksi mulai baris ke-6
    var startRow = 6;
    var numRows = rows.length;
    var numCols = 20;

    if (numRows > 0) {
      // Bersihkan sisa data/kolom di sebelah kanan (kolom U sampai AC) jika ada tumpahan data
      var lastCol = Math.max(sheet.getLastColumn(), 35);
      var lastRow = Math.max(sheet.getLastRow(), startRow + numRows + 10);
      if (lastCol > numCols && lastRow >= startRow) {
        sheet.getRange(startRow, numCols + 1, lastRow - startRow + 1, lastCol - numCols).clearContent();
      }

      // Menyiapkan range untuk nilai dan formula
      var range = sheet.getRange(startRow, 1, numRows, numCols);
      
      // Matriks nilai dan matriks formula
      var valuesMatrix = [];
      var formulasMatrix = [];

      for (var r = 0; r < numRows; r++) {
        var rowVal = [];
        var rowForm = [];
        var sourceRow = rows[r];

        for (var c = 0; c < numCols; c++) {
          var cellVal = (c < sourceRow.length) ? sourceRow[c] : "";
          if (typeof cellVal === 'string' && cellVal.indexOf('=') === 0) {
            // Ini adalah rumus Excel / Google Sheets
            rowForm.push(cellVal);
            rowVal.push("");
          } else {
            rowForm.push("");
            rowVal.push(cellVal);
          }
        }
        valuesMatrix.push(rowVal);
        formulasMatrix.push(rowForm);
      }

      // Tulis nilai statis dan rumus
      range.setValues(valuesMatrix);
      for (var r = 0; r < numRows; r++) {
        for (var c = 0; c < numCols; c++) {
          if (formulasMatrix[r][c] !== "") {
            sheet.getRange(startRow + r, c + 1).setFormula(formulasMatrix[r][c]);
          }
        }
      }

      // Update Baris 5 TOTAL
      var lastRow = startRow + numRows - 1;
      var sumCols = ["I", "J", "K", "L", "M", "O", "P", "Q", "R", "S"];
      var colLetterToIndex = {
        "I": 9, "J": 10, "K": 11, "L": 12, "M": 13,
        "O": 15, "P": 16, "Q": 17, "R": 18, "S": 19
      };

      for (var i = 0; i < sumCols.length; i++) {
        var colLet = sumCols[i];
        var colIdx = colLetterToIndex[colLet];
        var totalFormula = "=SUM(" + colLet + startRow + ":" + colLet + lastRow + ")";
        sheet.getRange(5, colIdx).setFormula(totalFormula);
      }
    }

    return ContentService.createTextOutput(JSON.stringify({
      status: "success",
      message: "[FERNOVA SYSTEM] Berhasil menulis " + numRows + " baris ke sheet " + targetSheetName
    })).setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({
      status: "error",
      error: err.toString()
    })).setMimeType(ContentService.MimeType.JSON);
  }
}
