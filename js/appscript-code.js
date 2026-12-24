window.FKT_APPS_SCRIPT = String.raw`/**
 * Google Apps Script — Penghubung Aplikasi Formulir Kebutuhan Tamu ke Google Sheets
 * Layout 100% identik dengan file Excel (.xlsx): A1:AK (4 baris header berwarna + zebra row + badge status)
 *
 * Cara Update di Google Sheets Anda:
 * 1. Buka Google Sheets -> Extensions (Ekstensi) -> Apps Script.
 * 2. Hapus semua kode lama, paste seluruh kode ini, tekan Ctrl+S.
 * 3. Klik Deploy -> Manage deployments -> ikon Pensil (Edit) ->
 *    pada Version pilih "New version" -> klik Deploy.
 *    (URL Web App tetap sama, tidak perlu ubah pengaturan di aplikasi!)
 * 4. Di aplikasi -> tab Riwayat & Rekap Data -> klik "Sync ke Google Sheets".
 */

var BANNER_TITLE = 'REKAP FORMULIR KEBUTUHAN TAMU — PT. ZHI XING INDONESIA (ZXI/FRM/HRG/23/02)';

// 37 kolom tampil (A..AK) + 1 kolom tersembunyi (AL = ID Record)
var HEADERS = [
  'No',
  'Nama File Sumber',
  'Status Cek',
  'Nama Pemohon',
  'Departemen',
  'Divisi',
  'Tanggal Pengajuan',
  'Nama Tamu',
  'Nama Perusahaan',
  'Jumlah Tamu',
  'Tanggal Kedatangan',
  'Waktu Kedatangan',
  'Kunjungan Mulai',
  'Kunjungan Selesai',
  'Penjemputan',
  'Waktu Jemput',
  'Lokasi Jemput',
  'Jenis Kendaraan',
  'Jumlah Unit',
  'Akomodasi',
  'Nama Hotel & Alamat',
  'Jumlah Kamar',
  'Check-in',
  'Check-out',
  'Catatan Akomodasi',
  'Transportasi',
  'Jenis Kendaraan',
  'Jumlah Unit',
  'Makanan/Minuman',
  'Jenis Makanan/Minuman',
  'Lainnya (Sebutkan)',
  'Halal / Non Halal',
  'Catatan Kebutuhan Lainnya',
  'Prepared By',
  'Acknowledge (Country Mgr)',
  'Approved (HRGA Mgr)',
  'Approved (Finance Dir)',
  'ID Record'
];

var VISIBLE_COLS = 37; // A..AK

var GROUPS = [
  { start: 1,  end: 3,  title: 'INFO DATA',                      bg: '#334155' },
  { start: 4,  end: 7,  title: 'IDENTITAS PEMOHON',              bg: '#1E40AF' },
  { start: 8,  end: 14, title: 'IDENTITAS TAMU',                 bg: '#0F766E' },
  { start: 15, end: 19, title: '1. PENJEMPUTAN BANDARA/STASIUN', bg: '#0369A1' },
  { start: 20, end: 25, title: '2. AKOMODASI',                   bg: '#6D28D9' },
  { start: 26, end: 28, title: '3. TRANSPORTASI KUNJUNGAN',      bg: '#B45309' },
  { start: 29, end: 32, title: '4. MAKANAN / MINUMAN',           bg: '#15803D' },
  { start: 33, end: 33, title: '5. KEBUTUHAN LAINNYA',           bg: '#4338CA' },
  { start: 34, end: 37, title: 'APPROVAL / TANDA TANGAN',        bg: '#475569' }
];

var COL_WIDTHS = [
  48, 175, 115,
  155, 105, 105, 135,
  170, 155, 95, 135, 120, 115, 115,
  105, 105, 125, 125, 90,
  100, 210, 100, 115, 115, 175,
  105, 125, 90,
  125, 185, 145, 125,
  300,
  165, 145, 145, 145,
  100
];

var CENTER_COLS = [1, 3, 5, 6, 7, 10, 11, 12, 13, 14, 15, 16, 19, 20, 22, 23, 24, 26, 28, 29, 32, 35, 36, 37];
var BADGE_COLS  = [3, 15, 20, 26, 29, 35, 36, 37];

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function formatTimestamp() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd MMM yyyy HH:mm');
}

function applyHeaderLayout(sheet) {
  var totalCols = HEADERS.length;

  var existingFilter = sheet.getFilter();
  if (existingFilter) existingFilter.remove();

  // Pastikan sheet punya minimal totalCols kolom
  if (sheet.getMaxColumns() < totalCols) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), totalCols - sheet.getMaxColumns());
  }

  sheet.getRange(1, 1, 4, totalCols).breakApart();

  // Row 1: Title banner (A1:AK1)
  var r1 = sheet.getRange(1, 1, 1, VISIBLE_COLS);
  r1.merge();
  r1.setValue(BANNER_TITLE)
    .setBackground('#1B365D')
    .setFontColor('#FFFFFF')
    .setFontFamily('Arial')
    .setFontSize(13)
    .setFontWeight('bold')
    .setHorizontalAlignment('left')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 34);

  // Row 2: Subtitle bar (A2:AK2)
  var totalDataRows = Math.max(0, sheet.getLastRow() - 4);
  var r2 = sheet.getRange(2, 1, 1, VISIBLE_COLS);
  r2.merge();
  r2.setValue('Terakhir diperbarui: ' + formatTimestamp() + '   |   Total Formulir: ' + totalDataRows)
    .setBackground('#EEF3F8')
    .setFontColor('#475569')
    .setFontFamily('Arial')
    .setFontSize(9.5)
    .setFontStyle('italic')
    .setHorizontalAlignment('left')
    .setVerticalAlignment('middle')
    .setBorder(false, false, true, false, false, false, '#CBD5E1', SpreadsheetApp.BorderStyle.SOLID);
  sheet.setRowHeight(2, 24);

  // Row 3: Colorful grouped section headers (A3:AK3)
  for (var g = 0; g < GROUPS.length; g++) {
    var grp = GROUPS[g];
    var span = grp.end - grp.start + 1;
    var gr = sheet.getRange(3, grp.start, 1, span);
    if (span > 1) gr.merge();
    gr.setValue(grp.title)
      .setBackground(grp.bg)
      .setFontColor('#FFFFFF')
      .setFontFamily('Arial')
      .setFontSize(10)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle')
      .setBorder(true, true, true, true, true, true, '#FFFFFF', SpreadsheetApp.BorderStyle.SOLID);
  }
  sheet.setRowHeight(3, 28);

  // Row 4: Sub-column headers (A4:AL4)
  var r4 = sheet.getRange(4, 1, 1, totalCols);
  r4.setValues([HEADERS])
    .setBackground('#E2E8F0')
    .setFontColor('#0F172A')
    .setFontFamily('Arial')
    .setFontSize(10)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setWrap(true)
    .setBorder(true, true, true, true, true, true, '#94A3B8', SpreadsheetApp.BorderStyle.SOLID);
  sheet.setRowHeight(4, 34);

  // Atur lebar kolom & sembunyikan kolom AL (ID Record)
  for (var c = 0; c < COL_WIDTHS.length; c++) {
    sheet.setColumnWidth(c + 1, COL_WIDTHS[c]);
  }
  sheet.hideColumns(totalCols);
  sheet.setFrozenRows(4);
}

function styleDataRow(sheet, rowNum, rowValues) {
  var isOdd = ((rowNum - 5) % 2) === 1;
  var baseBg = isOdd ? '#F8FAFC' : '#FFFFFF';

  var bgs = [];
  var colors = [];
  var weights = [];
  var aligns = [];

  for (var c = 1; c <= VISIBLE_COLS; c++) {
    var val = String(rowValues[c - 1] == null ? '' : rowValues[c - 1]).trim();
    var bg = baseBg;
    var color = '#1E293B';
    var weight = 'normal';
    var align = CENTER_COLS.indexOf(c) >= 0 ? 'center' : 'left';

    if (BADGE_COLS.indexOf(c) >= 0) {
      var lower = val.toLowerCase();
      if (lower === 'ya' || lower === 'terverifikasi' || lower === 'sudah ttd') {
        bg = '#D1FAE5';
        color = '#065F46';
        weight = 'bold';
        align = 'center';
      } else if (lower === 'tidak') {
        bg = '#F1F5F9';
        color = '#64748B';
        align = 'center';
      } else if (lower === 'perlu cek' || lower === 'belum ttd') {
        bg = '#FEF3C7';
        color = '#92400E';
        weight = 'bold';
        align = 'center';
      }
    }

    bgs.push(bg);
    colors.push(color);
    weights.push(weight);
    aligns.push(align);
  }

  sheet.getRange(rowNum, 1, 1, VISIBLE_COLS)
    .setBackgrounds([bgs])
    .setFontColors([colors])
    .setFontWeights([weights])
    .setHorizontalAlignments([aligns])
    .setFontFamily('Arial')
    .setFontSize(10)
    .setVerticalAlignment('top')
    .setWrap(true)
    .setBorder(true, true, true, true, true, true, '#CBD5E1', SpreadsheetApp.BorderStyle.SOLID);
}

// Kolom No dibuat rumus (=ROW()-4) sehingga selalu urut otomatis,
// termasuk saat baris dihapus manual di Google Sheets.
function fixNumbering(sheet) {
  var last = sheet.getLastRow();
  if (last >= 5) {
    var f = [];
    for (var i = 5; i <= last; i++) f.push(['=ROW()-4']);
    sheet.getRange(5, 1, last - 4, 1).setFormulas(f);
  }
}

function updateSubtitleAndFilter(sheet) {
  fixNumbering(sheet);
  var lastRow = sheet.getLastRow();
  var totalDataRows = Math.max(0, lastRow - 4);
  sheet.getRange(2, 1).setValue(
    'Terakhir diperbarui: ' + formatTimestamp() + '   |   Total Formulir: ' + totalDataRows
  );
  var existingFilter = sheet.getFilter();
  if (existingFilter) existingFilter.remove();
  if (lastRow >= 4) {
    sheet.getRange(4, 1, Math.max(1, lastRow - 3), VISIBLE_COLS).createFilter();
  }
}

function getOrCreateSheet(sheetName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var name = (sheetName || 'Kebutuhan Tamu').trim();
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }

  var a1 = sheet.getLastRow() > 0 ? String(sheet.getRange(1, 1).getValue() || '').trim() : '';

  if (sheet.getLastRow() === 0) {
    applyHeaderLayout(sheet);
  } else if (a1 === 'No') {
    // Auto-upgrade dari versi lama (1 baris header polos -> 4 baris header berwarna A..AK)
    var oldLastRow = sheet.getLastRow();
    var oldCols = sheet.getLastColumn();
    if (oldLastRow > 1) {
      var oldData = sheet.getRange(2, 1, oldLastRow - 1, Math.max(oldCols, 39)).getValues();
      var migrated = [];
      for (var i = 0; i < oldData.length; i++) {
        var r = oldData[i];
        var newRow = r.slice(0, 37);
        // Tukar B (Status) & C (Nama File) agar sama persis dengan Excel
        var tmp = newRow[1];
        newRow[1] = newRow[2];
        newRow[2] = tmp;
        // Ambil ID Record (dulu di kolom 39 / index 38)
        newRow.push(r[38] || r[37] || '');
        migrated.push(newRow);
      }
      sheet.clear();
      applyHeaderLayout(sheet);
      sheet.getRange(5, 1, migrated.length, HEADERS.length).setValues(migrated);
      for (var k = 0; k < migrated.length; k++) {
        styleDataRow(sheet, 5 + k, migrated[k]);
      }
      updateSubtitleAndFilter(sheet);
    } else {
      sheet.clear();
      applyHeaderLayout(sheet);
    }
  } else if (a1 !== BANNER_TITLE) {
    applyHeaderLayout(sheet);
  }

  return sheet;
}

function recordToRow(rec, rowNumber) {
  var foods = Array.isArray(rec.makanan_jenis)
    ? rec.makanan_jenis.join(', ')
    : String(rec.makanan_jenis || '');

  return [
    '=ROW()-4',
    rec.source_filename || '',
    rec.status || 'Perlu Cek',
    rec.nama_pemohon || '',
    rec.departemen || '',
    rec.divisi || '',
    rec.tanggal_pengajuan || '',
    rec.nama_tamu || '',
    rec.nama_perusahaan || '',
    rec.jumlah_tamu || '',
    rec.tanggal_kedatangan || '',
    rec.waktu_kedatangan || '',
    rec.masa_kunjungan_mulai || '',
    rec.masa_kunjungan_selesai || '',
    rec.penjemputan_ya_tidak || '',
    rec.penjemputan_waktu || '',
    rec.penjemputan_lokasi || '',
    rec.penjemputan_jenis_kendaraan || '',
    rec.penjemputan_jumlah || '',
    rec.akomodasi_ya_tidak || '',
    rec.akomodasi_hotel || '',
    rec.akomodasi_jumlah_kamar || '',
    rec.akomodasi_checkin || '',
    rec.akomodasi_checkout || '',
    rec.akomodasi_catatan || '',
    rec.transportasi_ya_tidak || '',
    rec.transportasi_jenis_kendaraan || '',
    rec.transportasi_jumlah || '',
    rec.makanan_ya_tidak || '',
    foods,
    rec.makanan_lainnya || '',
    rec.makanan_halal || '',
    rec.kebutuhan_lainnya_catatan || '',
    rec.ttd_prepared_by || '',
    rec.ttd_acknowledge || '',
    rec.ttd_hrga_manager || '',
    rec.ttd_finance_director || '',
    rec.id || ''
  ];
}

// Menu di Google Sheets: Rekap Tamu -> Rapikan Tabel (langsung merapikan tanpa perlu deploy ulang)
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Rekap Tamu')
    .addItem('Rapikan Tabel (header berwarna)', 'rapikanTabel')
    .addToUi();
}

function rapikanTabel() {
  var sheet = getOrCreateSheet(SpreadsheetApp.getActiveSheet().getName());
  var last = sheet.getLastRow();
  if (last >= 5) {
    var vals = sheet.getRange(5, 1, last - 4, HEADERS.length).getValues();
    for (var i = 0; i < vals.length; i++) {
      styleDataRow(sheet, 5 + i, vals[i]);
    }
  }
  applyHeaderLayout(sheet);
  updateSubtitleAndFilter(sheet);
  SpreadsheetApp.getActiveSpreadsheet().toast('Tabel sudah dirapikan.', 'Rekap Tamu', 5);
}

function deleteRecordsFromSheet(sheet, ids) {
  var wanted = {};
  for (var a = 0; a < ids.length; a++) {
    var k = String(ids[a] || '').trim();
    if (k) wanted[k] = true;
  }
  var lastRow = sheet.getLastRow();
  var deleted = 0;
  if (lastRow > 4) {
    var idValues = sheet.getRange(5, HEADERS.length, lastRow - 4, 1).getValues();
    var rowsToDelete = [];
    for (var i = 0; i < idValues.length; i++) {
      if (wanted[String(idValues[i][0] || '').trim()]) rowsToDelete.push(i + 5);
    }
    // Hapus dari bawah ke atas agar nomor baris tidak bergeser
    for (var r = rowsToDelete.length - 1; r >= 0; r--) {
      sheet.deleteRow(rowsToDelete[r]);
      deleted++;
    }
    // Nomor urut & warna selang-seling dirapikan ulang
    var newLast = sheet.getLastRow();
    if (newLast >= 5) {
      var vals = sheet.getRange(5, 1, newLast - 4, HEADERS.length).getValues();
      for (var n = 0; n < vals.length; n++) {
        styleDataRow(sheet, 5 + n, vals[n]);
      }
    }
  }
  updateSubtitleAndFilter(sheet);
  return { ok: true, deleted: deleted, totalRows: Math.max(0, sheet.getLastRow() - 4), sheetName: sheet.getName() };
}

function doGet(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    return jsonOut({
      ok: true,
      spreadsheetName: ss.getName(),
      message: 'Terhubung ke Google Sheets: ' + ss.getName() + ' (skrip v5 - nomor urut otomatis)'
    });
  } catch (err) {
    return jsonOut({ ok: false, error: err.message });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var body = JSON.parse(e.postData.contents || '{}');
    var sheet = getOrCreateSheet(body.sheetName);
    var records = [];

    if (body.action === 'delete') {
      return jsonOut(deleteRecordsFromSheet(sheet, body.ids || []));
    }

    if (body.action === 'upsertBatch' && Array.isArray(body.records)) {
      records = body.records;
    } else if (body.record) {
      records = [body.record];
    } else {
      return jsonOut({ ok: false, error: 'Tidak ada data record yang dikirim.' });
    }

    var idCol = HEADERS.length;
    var lastRow = Math.max(4, sheet.getLastRow());
    var idMap = {};

    if (lastRow > 4) {
      var idValues = sheet.getRange(5, idCol, lastRow - 4, 1).getValues();
      for (var i = 0; i < idValues.length; i++) {
        var existingId = String(idValues[i][0] || '').trim();
        if (existingId) idMap[existingId] = i + 5;
      }
    }

    var inserted = 0;
    var updated = 0;

    for (var j = 0; j < records.length; j++) {
      var rec = records[j];
      var recId = String(rec.id || '').trim();
      if (recId && idMap[recId]) {
        var targetRow = idMap[recId];
        var rowData = recordToRow(rec, targetRow - 4);
        sheet.getRange(targetRow, 1, 1, HEADERS.length).setValues([rowData]);
        styleDataRow(sheet, targetRow, rowData);
        updated++;
      } else {
        lastRow++;
        var newRowData = recordToRow(rec, lastRow - 4);
        sheet.getRange(lastRow, 1, 1, HEADERS.length).setValues([newRowData]);
        styleDataRow(sheet, lastRow, newRowData);
        if (recId) idMap[recId] = lastRow;
        inserted++;
      }
    }

    updateSubtitleAndFilter(sheet);

    return jsonOut({
      ok: true,
      inserted: inserted,
      updated: updated,
      totalRows: Math.max(0, lastRow - 4),
      sheetName: sheet.getName()
    });
  } catch (err) {
    return jsonOut({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}
`;
