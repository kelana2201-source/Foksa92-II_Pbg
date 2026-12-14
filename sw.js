const SCHEMA = {
  CONFIG: ["Kunci", "Nilai", "Keterangan"],
  ANGGOTA: ["ID", "Nama", "No_HP", "Alamat", "Status", "Diperbarui"],
  KAS: ["ID", "Tanggal", "Jenis", "Kategori", "Keterangan", "Nominal", "Diperbarui"],
  ARISAN: ["ID", "Periode", "Tanggal", "Anggota_ID", "Nama_Anggota", "Status_Bayar", "Pemenang", "Diperbarui"],
  AGENDA: ["ID", "Judul", "Tanggal", "Lokasi", "Susunan_Acara", "Deskripsi", "Diperbarui"],
  PRESENSI: ["ID", "Agenda_ID", "Susunan_Acara", "Anggota_ID", "Nama_Anggota", "Status_Hadir", "Waktu", "Diperbarui"],
  INFO: ["ID", "Judul", "Tanggal", "Isi", "Diperbarui"]
};

function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  Object.keys(SCHEMA).forEach((sheetName) => {
    const headers = SCHEMA[sheetName];
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) sheet = ss.insertSheet(sheetName);

    const lastCol = Math.max(sheet.getLastColumn(), headers.length);
    const firstRow = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    const isEmptyHeader = firstRow.every((cell) => String(cell).trim() === "");

    if (isEmptyHeader) {
      const headerRange = sheet.getRange(1, 1, 1, headers.length);
      headerRange.setValues([headers]);
      headerRange.setFontWeight("bold");
      headerRange.setBackground("#f9e6ea");
      sheet.setFrozenRows(1);
    } else if (sheet.getLastRow() <= 1) {
      // Jika tab masih kosong data, selaraskan header otomatis
      const headerRange = sheet.getRange(1, 1, 1, headers.length);
      headerRange.setValues([headers]);
      headerRange.setFontWeight("bold");
      headerRange.setBackground("#f9e6ea");
      sheet.setFrozenRows(1);
    }
  });

  const configSheet = ss.getSheetByName("CONFIG");
  if (configSheet.getLastRow() === 1) {
    configSheet.getRange(2, 1, 6, 3).setValues([
      ["APP_TITLE", "FOKSA 92-II PURABLINGA", "Nama utama aplikasi"],
      ["APP_SUBTITLE", "Forum Komunikasi dan Silaturahmi Angkatan 392-II", "Subjudul / keterangan organisasi"],
      ["APP_LOGO", "logo-foksa.png", "URL atau Data URL logo aplikasi"],
      ["ARISAN_SESSION", "CLOSED", "Status sesi kocok arisan (OPEN/CLOSED)"],
      ["ARISAN_PERIODE", "Putaran 1 - 2026", "Periode kocok arisan aktif"],
      ["ARISAN_LIVE_DRAW", "", "JSON sinyal undian live terakhir"]
    ]);
  }

  const defaultSheet = ss.getSheetByName("Sheet1");
  if (defaultSheet && ss.getSheets().length > 1 && defaultSheet.getLastRow() === 0) {
    ss.deleteSheet(defaultSheet);
  }
}

function getSheetRows(sheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return [];

  const values = sheet.getDataRange().getValues();
  if (values.length <= 1) return [];

  const headers = values[0];
  return values.slice(1).map((row) => {
    const obj = {};
    headers.forEach((h, idx) => {
      let val = row[idx];
      if (val instanceof Date) {
        val = Utilities.formatDate(val, Session.getScriptTimeZone(), "yyyy-MM-dd");
      }
      obj[h] = val;
    });
    return obj;
  });
}

function findRowIndexById(sheet, idColIndex, targetId) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const ids = sheet.getRange(2, idColIndex + 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]).trim() === String(targetId).trim()) {
      return i + 2;
    }
  }
  return -1;
}

function upsertConfigItem(sheet, key, value, desc) {
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    const keys = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < keys.length; i++) {
      if (String(keys[i][0]).trim() === String(key).trim()) {
        sheet.getRange(i + 2, 2).setValue(value);
        if (desc !== undefined) sheet.getRange(i + 2, 3).setValue(desc);
        return;
      }
    }
  }
  sheet.appendRow([key, value, desc || ""]);
}

function doGet(e) {
  setupDatabase();
  const action = (e && e.parameter && e.parameter.action) || "all";

  if (action === "all") {
    return jsonResponse({
      ok: true,
      data: {
        config: getSheetRows("CONFIG"),
        anggota: getSheetRows("ANGGOTA"),
        kas: getSheetRows("KAS"),
        arisan: getSheetRows("ARISAN"),
        agenda: getSheetRows("AGENDA"),
        presensi: getSheetRows("PRESENSI"),
        info: getSheetRows("INFO")
      }
    });
  }

  if (action === "live_arisan") {
    return jsonResponse({
      ok: true,
      config: getSheetRows("CONFIG"),
      arisan: getSheetRows("ARISAN")
    });
  }

  return jsonResponse({ ok: false, error: "Action tidak dikenali" });
}

function doPost(e) {
  setupDatabase();
  try {
    const body = JSON.parse(e.postData.contents);
    const sheetName = String(body.sheet || "").toUpperCase();
    const headers = SCHEMA[sheetName];

    if (!headers) {
      return jsonResponse({ ok: false, error: "Nama sheet tidak valid: " + sheetName });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(sheetName);
    const action = body.action || "append";
    const data = body.data || {};

    if (action === "save_config") {
      const items = Array.isArray(body.items) ? body.items : [];
      items.forEach((item) => {
        if (item && item.Kunci) {
          upsertConfigItem(sheet, item.Kunci, item.Nilai !== undefined ? item.Nilai : "", item.Keterangan);
        }
      });
      return jsonResponse({ ok: true, message: "Konfigurasi diperbarui" });
    }

    if (action === "live_draw") {
      // Simpan ke ARISAN dan siarkan sinyal undian ke CONFIG agar semua perangkat ikut animasi
      const arisanSheet = ss.getSheetByName("ARISAN");
      const arisanHeaders = SCHEMA.ARISAN;
      const newRow = arisanHeaders.map((col) => (data[col] !== undefined ? data[col] : ""));
      arisanSheet.appendRow(newRow);

      const configSheet = ss.getSheetByName("CONFIG");
      const signalPayload = JSON.stringify({
        drawId: data.ID,
        periode: data.Periode,
        winnerId: data.Anggota_ID,
        winnerName: data.Pemenang,
        timestamp: data.Diperbarui
      });
      upsertConfigItem(configSheet, "ARISAN_LIVE_DRAW", signalPayload, "Sinyal undian live terakhir");
      return jsonResponse({ ok: true, message: "Undian live tersimpan & disiarkan" });
    }

    if (action === "append") {
      const newRow = headers.map((col) => (data[col] !== undefined ? data[col] : ""));
      sheet.appendRow(newRow);
      return jsonResponse({ ok: true, message: "Data ditambahkan ke " + sheetName });
    }

    if (action === "update") {
      const idIdx = headers.indexOf("ID");
      if (idIdx === -1 || !data.ID) {
        return jsonResponse({ ok: false, error: "ID diperlukan untuk update" });
      }
      const rowNum = findRowIndexById(sheet, idIdx, data.ID);
      if (rowNum === -1) {
        return jsonResponse({ ok: false, error: "Data ID tidak ditemukan: " + data.ID });
      }
      const currentRow = sheet.getRange(rowNum, 1, 1, headers.length).getValues()[0];
      const updatedRow = headers.map((col, idx) =>
        data[col] !== undefined ? data[col] : currentRow[idx]
      );
      sheet.getRange(rowNum, 1, 1, headers.length).setValues([updatedRow]);
      return jsonResponse({ ok: true, message: "Data diperbarui di " + sheetName });
    }

    if (action === "delete") {
      const idIdx = headers.indexOf("ID");
      const targetId = body.id || data.ID;
      if (idIdx === -1 || !targetId) {
        return jsonResponse({ ok: false, error: "ID diperlukan untuk hapus" });
      }
      const rowNum = findRowIndexById(sheet, idIdx, targetId);
      if (rowNum === -1) {
        return jsonResponse({ ok: false, error: "Data ID tidak ditemukan: " + targetId });
      }
      sheet.deleteRow(rowNum);
      return jsonResponse({ ok: true, message: "Data dihapus dari " + sheetName });
    }

    if (action === "bulk_presensi") {
      const records = Array.isArray(body.records) ? body.records : [];
      const agendaIdx = headers.indexOf("Agenda_ID");
      const anggotaIdx = headers.indexOf("Anggota_ID");
      const lastRow = sheet.getLastRow();
      const existingData = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, headers.length).getValues() : [];

      let inserted = 0;
      let updated = 0;

      records.forEach((rec) => {
        let matchedRowIndex = -1;
        for (let i = 0; i < existingData.length; i++) {
          const sameAgenda = String(existingData[i][agendaIdx]).trim() === String(rec.Agenda_ID).trim();
          const sameAnggota = String(existingData[i][anggotaIdx]).trim() === String(rec.Anggota_ID).trim();
          if (sameAgenda && sameAnggota) {
            matchedRowIndex = i + 2;
            break;
          }
        }

        if (matchedRowIndex !== -1) {
          const currentRow = sheet.getRange(matchedRowIndex, 1, 1, headers.length).getValues()[0];
          const merged = headers.map((col, idx) => (rec[col] !== undefined ? rec[col] : currentRow[idx]));
          sheet.getRange(matchedRowIndex, 1, 1, headers.length).setValues([merged]);
          updated++;
        } else {
          const newRow = headers.map((col) => (rec[col] !== undefined ? rec[col] : ""));
          sheet.appendRow(newRow);
          inserted++;
        }
      });

      return jsonResponse({ ok: true, message: `Presensi tersimpan (${inserted} baru, ${updated} diperbarui)` });
    }

    return jsonResponse({ ok: false, error: "Action POST tidak dikenali" });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}