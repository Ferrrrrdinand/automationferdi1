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

function shiftFormulaRows(formula, offset) {
  if (offset === 0 || typeof formula !== "string" || formula.indexOf("=") !== 0) {
    return formula;
  }
  return formula.replace(/\b([G-S])(\d+)\b/g, function (_, col, num) {
    return col + (parseInt(num, 10) + offset);
  });
}

function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    var targetSheetName = data.sheet_name || "Nov";
    var rows = data.rows || [];
    var hasDepok = (data.has_depok !== undefined) ? data.has_depok : true;
    var hasKelapaGading = (data.has_kelapa_gading !== undefined) ? data.has_kelapa_gading : false;

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(targetSheetName);

    if (!sheet) {
      sheet = ss.insertSheet(targetSheetName);
    }

    var numRows = rows.length;
    var numCols = 20;
    var startRow = 6;
    var rowOffset = 0;

    if (numRows > 0) {
      var existingLastRow = sheet.getLastRow();
      var existingLastCol = Math.max(sheet.getLastColumn(), 35);

      // Jika hanya data Kelapa Gading yang dikirim, taruh 3 baris di bawah WDF Depok yang sudah ada
      if (!hasDepok && hasKelapaGading && existingLastRow >= 6) {
        var existingData = sheet.getRange(6, 1, existingLastRow - 5, numCols).getValues();
        var lastDepokRow = 5;
        for (var idx = 0; idx < existingData.length; idx++) {
          var rowArr = existingData[idx];
          var fakturStr = String(rowArr[0] || "").trim();
          var outletStr = String(rowArr[2] || "").toUpperCase();
          var prodStr = String(rowArr[5] || "").toLowerCase();

          if (outletStr.indexOf("KELAPA GADING") !== -1 || prodStr.indexOf("frozen") !== -1) {
            break;
          }
          if (fakturStr !== "" || outletStr !== "" || prodStr !== "") {
            lastDepokRow = 6 + idx;
          }
        }

        if (lastDepokRow >= 6) {
          startRow = lastDepokRow + 4; // Sisakan 3 baris kosong setelah WDF Depok
          rowOffset = startRow - 6;

          // Bersihkan 3 baris pemisah + sisa data Kelapa Gading lama ke bawah
          var clearFromRow = lastDepokRow + 1;
          var clearToRow = Math.max(existingLastRow, startRow + numRows + 10);
          sheet.getRange(clearFromRow, 1, clearToRow - clearFromRow + 1, existingLastCol).clearContent();
        } else {
          // Belum ada WDF Depok di sheet
          var clearEnd = Math.max(existingLastRow, startRow + numRows + 10);
          sheet.getRange(startRow, 1, clearEnd - startRow + 1, existingLastCol).clearContent();
        }
      } else {
        // Mode penuh (Depok saja atau Depok + Kelapa Gading): bersihkan mulai baris 6 ke bawah & kolom kanan
        var maxClearRow = Math.max(existingLastRow, startRow + numRows + 10);
        if (maxClearRow >= startRow) {
          sheet.getRange(startRow, 1, maxClearRow - startRow + 1, existingLastCol).clearContent();
        }
      }

      // Siapkan matriks gabungan nilai & formula (setValues sekali jalan jauh lebih cepat, ~0.5 detik)
      var combinedMatrix = [];
      for (var r = 0; r < numRows; r++) {
        var rowOut = [];
        var sourceRow = rows[r];
        for (var c = 0; c < numCols; c++) {
          var cellVal = (c < sourceRow.length) ? sourceRow[c] : "";
          if (typeof cellVal === "string" && cellVal.indexOf("=") === 0) {
            rowOut.push(shiftFormulaRows(cellVal, rowOffset));
          } else {
            rowOut.push(cellVal);
          }
        }
        combinedMatrix.push(rowOut);
      }

      var targetRange = sheet.getRange(startRow, 1, numRows, numCols);
      targetRange.setValues(combinedMatrix);

      // Update Baris 5 TOTAL dari baris 6 s/d baris terakhir aktif
      var finalLastRow = startRow + numRows - 1;
      var sumCols = ["I", "J", "K", "L", "M", "O", "P", "Q", "R", "S"];
      var colLetterToIndex = {
        "I": 9, "J": 10, "K": 11, "L": 12, "M": 13,
        "O": 15, "P": 16, "Q": 17, "R": 18, "S": 19
      };

      for (var i = 0; i < sumCols.length; i++) {
        var colLet = sumCols[i];
        var colIdx = colLetterToIndex[colLet];
        var totalFormula = "=SUM(" + colLet + "6:" + colLet + finalLastRow + ")";
        sheet.getRange(5, colIdx).setFormula(totalFormula);
      }
    }

    return ContentService.createTextOutput(JSON.stringify({
      status: "success",
      message: "[FERNOVA SYSTEM] Berhasil menulis " + numRows + " baris ke sheet " + targetSheetName + " (mulai baris " + startRow + ")"
    })).setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({
      status: "error",
      error: err.toString()
    })).setMimeType(ContentService.MimeType.JSON);
  }
}
