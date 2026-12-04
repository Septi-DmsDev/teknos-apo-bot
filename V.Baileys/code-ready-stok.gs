// =========================================================================
// APPS SCRIPT KHUSUS SPREADSHEET: APO READY STOK (Tab: "APO Ready Stok")
// Struktur Kolom (Header Baris 1-2, Data Mulai Baris 3):
//   Col A (1) : NOMER PESANAN
//   Col B (2) : CHEKER - TANGGAL
//   Col C (3) : CHEKER - W (Operator)
//   Col D (4) : PACKING - TANGGAL
//   Col E (5) : PACKING - W (Operator)
// =========================================================================

const DEFAULT_SHEET_NAME = 'APO Ready Stok';
const DEFAULT_DATA_START_ROW = 3;

const PROGRESS_COLUMNS = {
  CK: { timeCol: 2, workerCol: 3, label: 'CHEKER' },
  PAC: { timeCol: 4, workerCol: 5, label: 'PACKING' }
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('⚡ READY STOK MENU')
    .addItem('🔍 Cek Duplikat Nomor Pesanan', 'auditDuplicateOrders')
    .addToUi();
}

function onEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  if (sheet.getName() !== DEFAULT_SHEET_NAME) return;

  const row = e.range.getRow();
  const col = e.range.getColumn();
  if (row < DEFAULT_DATA_START_ROW) return;

  if (col === 2 || col === 4) {
    const val = String(e.range.getValue() || '').trim();
    if (val === ',' || val === '.') {
      const tz = Session.getScriptTimeZone();
      e.range.setValue(Utilities.formatDate(new Date(), tz, 'dd/MM/ HH.mm'));
    }
  }
}

function normalizeOrderCode(value) {
  return String(value || '').trim().toUpperCase();
}

function formatCellString(value) {
  if (value === null || value === undefined) return '';
  if (value instanceof Date) {
    const tz = Session.getScriptTimeZone();
    return Utilities.formatDate(value, tz, 'dd/MM/ HH.mm');
  }
  return String(value).trim();
}

function jsonOutput(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function resolveProgressTarget(params) {
  const rawProgress = String(params.progress || '').trim().toUpperCase();
  if (rawProgress && PROGRESS_COLUMNS[rawProgress]) {
    return {
      progress: rawProgress,
      timeCol: parseInt(params.kolom, 10) || PROGRESS_COLUMNS[rawProgress].timeCol,
      workerCol: parseInt(params.kolom_petugas || params.kolomNama, 10) || PROGRESS_COLUMNS[rawProgress].workerCol,
      label: PROGRESS_COLUMNS[rawProgress].label
    };
  }

  const kolom = parseInt(params.kolom, 10);
  if (kolom === 2) {
    return { progress: 'CK', timeCol: 2, workerCol: 3, label: 'CHEKER' };
  }
  if (kolom === 4) {
    return { progress: 'PAC', timeCol: 4, workerCol: 5, label: 'PACKING' };
  }

  return null;
}

function findOrderRow(rows, cleanKode, dataStartRow) {
  let exactRow = null;
  const suffixMatches = [];
  let lastNonEmptyRow = dataStartRow - 1;

  for (let i = 0; i < rows.length; i++) {
    const rowNumber = dataStartRow + i;
    const rowValues = rows[i];

    const hasAnyValue = rowValues.some(function (cell) {
      return formatCellString(cell) !== '';
    });
    if (hasAnyValue) {
      lastNonEmptyRow = rowNumber;
    }

    const cellOrder = normalizeOrderCode(rowValues[0]);
    if (!cellOrder) continue;

    if (cellOrder === cleanKode) {
      if (exactRow === null) {
        exactRow = { rowNumber: rowNumber, rowIndex: i, orderInSheet: cellOrder };
      }
      continue;
    }

    // Izinkan pencocokan full order (>= 12 char) <-> kode pendek (4-8 char) hanya jika unik
    const isOneFullOneShort =
      (cellOrder.length >= 12 && cleanKode.length >= 4 && cleanKode.length <= 8 && cellOrder.endsWith(cleanKode)) ||
      (cleanKode.length >= 12 && cellOrder.length >= 4 && cellOrder.length <= 8 && cleanKode.endsWith(cellOrder));

    if (isOneFullOneShort) {
      suffixMatches.push({ rowNumber: rowNumber, rowIndex: i, orderInSheet: cellOrder });
    }
  }

  const match = exactRow || (suffixMatches.length === 1 ? suffixMatches[0] : null);
  return {
    match: match,
    ambiguousSuffixCount: !exactRow && suffixMatches.length > 1 ? suffixMatches.length : 0,
    lastNonEmptyRow: lastNonEmptyRow
  };
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);

    const params = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const cleanKode = normalizeOrderCode(params.kode);
    const sheetName = String(params.sheet || DEFAULT_SHEET_NAME).trim();
    const dataStartRow = parseInt(params.dataStartRow, 10) || DEFAULT_DATA_START_ROW;
    const tz = Session.getScriptTimeZone();
    const timestamp = formatCellString(params.timestamp || params.value) ||
      Utilities.formatDate(new Date(), tz, 'dd/MM/ HH.mm');
    const petugas = String(params.petugas || params.namaPetugas || '').trim();
    const target = resolveProgressTarget(params);

    if (!cleanKode || !petugas || !target) {
      return jsonOutput({
        success: false,
        message: 'Data tidak lengkap (kode, petugas, dan progress CK/PAC wajib diisi).'
      });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      return jsonOutput({
        success: false,
        message: `Sheet "${sheetName}" tidak ditemukan.`
      });
    }

    const lastRow = sheet.getLastRow();
    const rows = lastRow >= dataStartRow
      ? sheet.getRange(dataStartRow, 1, lastRow - dataStartRow + 1, 5).getValues()
      : [];

    const lookup = findOrderRow(rows, cleanKode, dataStartRow);

    if (lookup.ambiguousSuffixCount > 1) {
      return jsonOutput({
        success: false,
        duplicate: true,
        code: 'AMBIGUOUS_ORDER',
        kode: cleanKode,
        progress: target.progress,
        message: `Kode "${cleanKode}" cocok dengan ${lookup.ambiguousSuffixCount} nomor pesanan berbeda. Gunakan nomor pesanan lengkap.`
      });
    }

    if (lookup.match) {
      const matchedRow = lookup.match.rowNumber;
      const existingRow = rows[lookup.match.rowIndex];
      const existingTime = formatCellString(existingRow[target.timeCol - 1]);
      const existingWorker = formatCellString(existingRow[target.workerCol - 1]);

      if (existingTime !== '' || existingWorker !== '') {
        const detailPetugas = existingWorker || '-';
        const detailWaktu = existingTime || '-';
        return jsonOutput({
          success: false,
          duplicate: true,
          code: 'DUPLICATE_PROGRESS',
          kode: lookup.match.orderInSheet,
          progress: target.progress,
          row: matchedRow,
          existingTimestamp: detailWaktu,
          existingPetugas: detailPetugas,
          message: `${lookup.match.orderInSheet} (${target.label}) sudah terisi di baris ${matchedRow} oleh ${detailPetugas} (${detailWaktu}).`
        });
      }

      sheet.getRange(matchedRow, target.timeCol).setValue(timestamp);
      sheet.getRange(matchedRow, target.workerCol).setValue(petugas);

      return jsonOutput({
        success: true,
        action: 'updated',
        kode: lookup.match.orderInSheet,
        progress: target.progress,
        row: matchedRow,
        message: `Berhasil update ${target.label} untuk ${lookup.match.orderInSheet} di baris ${matchedRow}.`
      });
    }

    const insertRow = Math.max(lookup.lastNonEmptyRow + 1, dataStartRow);
    sheet.getRange(insertRow, 1).setValue(cleanKode);
    sheet.getRange(insertRow, target.timeCol).setValue(timestamp);
    sheet.getRange(insertRow, target.workerCol).setValue(petugas);

    return jsonOutput({
      success: true,
      action: 'inserted',
      kode: cleanKode,
      progress: target.progress,
      row: insertRow,
      message: `Berhasil input baru ${cleanKode} (${target.label}) di baris ${insertRow}.`
    });
  } catch (err) {
    return jsonOutput({
      success: false,
      message: err && err.message ? err.message : String(err)
    });
  } finally {
    try {
      lock.releaseLock();
    } catch (ignore) {}
  }
}

function auditDuplicateOrders() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(DEFAULT_SHEET_NAME) || ss.getActiveSheet();
  const ui = SpreadsheetApp.getUi();
  const lastRow = sheet.getLastRow();

  if (lastRow < DEFAULT_DATA_START_ROW) {
    ui.alert('ℹ️ Belum ada data di bawah header.');
    return;
  }

  const values = sheet.getRange(DEFAULT_DATA_START_ROW, 1, lastRow - DEFAULT_DATA_START_ROW + 1, 1).getValues();
  const seen = {};
  const duplicates = [];

  for (let i = 0; i < values.length; i++) {
    const rowNumber = DEFAULT_DATA_START_ROW + i;
    const kode = normalizeOrderCode(values[i][0]);
    if (!kode) continue;

    if (seen[kode]) {
      duplicates.push(`${kode} (baris ${seen[kode]} & ${rowNumber})`);
    } else {
      seen[kode] = rowNumber;
    }
  }

  if (duplicates.length === 0) {
    ui.alert('✅ Tidak ditemukan duplikat NOMER PESANAN.');
  } else {
    ui.alert('⚠️ Ditemukan duplikat NOMER PESANAN:\n\n' + duplicates.slice(0, 20).join('\n'));
  }
}

