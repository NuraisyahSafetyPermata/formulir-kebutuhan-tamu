/**
 * Zero-dependency OpenXML (.xlsx) generator for Formulir Kebutuhan Tamu.
 * Produces natively styled Excel workbooks (merged grouped headers, borders,
 * zebra striping, status pills, freeze panes, auto-filter, column widths).
 */
(function (global) {
  const FKT = (global.FKT = global.FKT || {});

  // 37 columns (A through AK)
  const COLUMNS = [
    // Group 0: INFO DATA (A-C)
    { key: '_no', header: 'No', width: 6, group: 0, align: 'center', type: 'number' },
    { key: 'source_filename', header: 'Nama File Sumber', width: 24, group: 0 },
    { key: 'status', header: 'Status Cek', width: 14, group: 0, align: 'badge' },

    // Group 1: IDENTITAS PEMOHON (D-G)
    { key: 'nama_pemohon', header: 'Nama Pemohon', width: 20, group: 1 },
    { key: 'departemen', header: 'Departemen', width: 14, group: 1, align: 'center' },
    { key: 'divisi', header: 'Divisi', width: 14, group: 1, align: 'center' },
    { key: 'tanggal_pengajuan', header: 'Tanggal Pengajuan', width: 18, group: 1, align: 'center' },

    // Group 2: IDENTITAS TAMU (H-N)
    { key: 'nama_tamu', header: 'Nama Tamu', width: 22, group: 2 },
    { key: 'nama_perusahaan', header: 'Nama Perusahaan', width: 20, group: 2 },
    { key: 'jumlah_tamu', header: 'Jumlah Tamu', width: 12, group: 2, align: 'center', type: 'number_opt' },
    { key: 'tanggal_kedatangan', header: 'Tanggal Kedatangan', width: 18, group: 2, align: 'center' },
    { key: 'waktu_kedatangan', header: 'Waktu Kedatangan', width: 16, group: 2, align: 'center' },
    { key: 'masa_kunjungan_mulai', header: 'Kunjungan Mulai', width: 15, group: 2, align: 'center' },
    { key: 'masa_kunjungan_selesai', header: 'Kunjungan Selesai', width: 15, group: 2, align: 'center' },

    // Group 3: 1. PENJEMPUTAN DI BANDARA/STASIUN (O-S)
    { key: 'penjemputan_ya_tidak', header: 'Penjemputan', width: 13, group: 3, align: 'badge' },
    { key: 'penjemputan_waktu', header: 'Waktu Jemput', width: 14, group: 3, align: 'center' },
    { key: 'penjemputan_lokasi', header: 'Lokasi Jemput', width: 16, group: 3 },
    { key: 'penjemputan_jenis_kendaraan', header: 'Jenis Kendaraan', width: 16, group: 3 },
    { key: 'penjemputan_jumlah', header: 'Jumlah Unit', width: 12, group: 3, align: 'center' },

    // Group 4: 2. AKOMODASI (T-Y)
    { key: 'akomodasi_ya_tidak', header: 'Akomodasi', width: 12, group: 4, align: 'badge' },
    { key: 'akomodasi_hotel', header: 'Nama Hotel & Alamat', width: 26, group: 4 },
    { key: 'akomodasi_jumlah_kamar', header: 'Jumlah Kamar', width: 13, group: 4, align: 'center' },
    { key: 'akomodasi_checkin', header: 'Check-in', width: 15, group: 4, align: 'center' },
    { key: 'akomodasi_checkout', header: 'Check-out', width: 15, group: 4, align: 'center' },
    { key: 'akomodasi_catatan', header: 'Catatan Akomodasi', width: 22, group: 4 },

    // Group 5: 3. TRANSPORTASI SELAMA KUNJUNGAN (Z-AB)
    { key: 'transportasi_ya_tidak', header: 'Transportasi', width: 13, group: 5, align: 'badge' },
    { key: 'transportasi_jenis_kendaraan', header: 'Jenis Kendaraan', width: 16, group: 5 },
    { key: 'transportasi_jumlah', header: 'Jumlah Unit', width: 12, group: 5, align: 'center' },

    // Group 6: 4. KEBUTUHAN MAKANAN/MINUMAN (AC-AF)
    { key: 'makanan_ya_tidak', header: 'Makanan/Minuman', width: 16, group: 6, align: 'badge' },
    { key: '_makanan_jenis_str', header: 'Jenis Makanan/Minuman', width: 24, group: 6 },
    { key: 'makanan_lainnya', header: 'Lainnya (Sebutkan)', width: 18, group: 6 },
    { key: 'makanan_halal', header: 'Halal / Non Halal', width: 16, group: 6, align: 'center' },

    // Group 7: 5. KEBUTUHAN LAINNYA (AG)
    { key: 'kebutuhan_lainnya_catatan', header: 'Catatan Kebutuhan Lainnya', width: 42, group: 7 },

    // Group 8: APPROVAL / TANDA TANGAN (AH-AK)
    { key: 'ttd_prepared_by', header: 'Prepared By', width: 22, group: 8 },
    { key: 'ttd_acknowledge', header: 'Acknowledge (Country Mgr)', width: 18, group: 8, align: 'badge' },
    { key: 'ttd_hrga_manager', header: 'Approved (HRGA Mgr)', width: 18, group: 8, align: 'badge' },
    { key: 'ttd_finance_director', header: 'Approved (Finance Dir)', width: 18, group: 8, align: 'badge' },
  ];

  const GROUPS = [
    { title: 'INFO DATA', styleIdx: 3 },
    { title: 'IDENTITAS PEMOHON', styleIdx: 4 },
    { title: 'IDENTITAS TAMU', styleIdx: 5 },
    { title: '1. PENJEMPUTAN BANDARA/STASIUN', styleIdx: 6 },
    { title: '2. AKOMODASI', styleIdx: 7 },
    { title: '3. TRANSPORTASI KUNJUNGAN', styleIdx: 8 },
    { title: '4. MAKANAN / MINUMAN', styleIdx: 9 },
    { title: '5. KEBUTUHAN LAINNYA', styleIdx: 10 },
    { title: 'APPROVAL / TANDA TANGAN', styleIdx: 11 },
  ];

  function colLetter(idx) {
    let n = idx + 1;
    let s = '';
    while (n > 0) {
      const rem = (n - 1) % 26;
      s = String.fromCharCode(65 + rem) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  function escapeXml(str) {
    return String(str == null ? '' : str)
      .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&apos;');
  }

  function cellInlineStr(ref, styleIdx, text) {
    const clean = escapeXml(text);
    return '<c r="' + ref + '" s="' + styleIdx + '" t="inlineStr"><is><t xml:space="preserve">' + clean + '</t></is></c>';
  }

  function cellNumber(ref, styleIdx, num) {
    return '<c r="' + ref + '" s="' + styleIdx + '"><v>' + num + '</v></c>';
  }

  function buildStylesXml() {
    // Fills: 0=none, 1=gray125 (required by Excel), 2+ custom fills
    const fills = [
      '<fill><patternFill patternType="none"/></fill>',
      '<fill><patternFill patternType="gray125"/></fill>',
      '<fill><patternFill patternType="solid"><fgColor rgb="FF1B365D"/></patternFill></fill>', // 2: Title navy
      '<fill><patternFill patternType="solid"><fgColor rgb="FFEEF3F8"/></patternFill></fill>', // 3: Subtitle ice
      '<fill><patternFill patternType="solid"><fgColor rgb="FF334155"/></patternFill></fill>', // 4: Group 0 slate
      '<fill><patternFill patternType="solid"><fgColor rgb="FF1E40AF"/></patternFill></fill>', // 5: Group 1 blue
      '<fill><patternFill patternType="solid"><fgColor rgb="FF0F766E"/></patternFill></fill>', // 6: Group 2 teal
      '<fill><patternFill patternType="solid"><fgColor rgb="FF0369A1"/></patternFill></fill>', // 7: Group 3 sky
      '<fill><patternFill patternType="solid"><fgColor rgb="FF6D28D9"/></patternFill></fill>', // 8: Group 4 violet
      '<fill><patternFill patternType="solid"><fgColor rgb="FFB45309"/></patternFill></fill>', // 9: Group 5 amber
      '<fill><patternFill patternType="solid"><fgColor rgb="FF15803D"/></patternFill></fill>', // 10: Group 6 green
      '<fill><patternFill patternType="solid"><fgColor rgb="FF4338CA"/></patternFill></fill>', // 11: Group 7 indigo
      '<fill><patternFill patternType="solid"><fgColor rgb="FF475569"/></patternFill></fill>', // 12: Group 8 dark slate
      '<fill><patternFill patternType="solid"><fgColor rgb="FFE2E8F0"/></patternFill></fill>', // 13: Col header
      '<fill><patternFill patternType="solid"><fgColor rgb="FFFFFFFF"/></patternFill></fill>', // 14: Data even
      '<fill><patternFill patternType="solid"><fgColor rgb="FFF8FAFC"/></patternFill></fill>', // 15: Data odd
      '<fill><patternFill patternType="solid"><fgColor rgb="FFD1FAE5"/></patternFill></fill>', // 16: Positive badge
      '<fill><patternFill patternType="solid"><fgColor rgb="FFF1F5F9"/></patternFill></fill>', // 17: Neutral badge
      '<fill><patternFill patternType="solid"><fgColor rgb="FFFEF3C7"/></patternFill></fill>', // 18: Warning badge
    ];

    const fonts = [
      '<font><sz val="10"/><color rgb="FF1E293B"/><name val="Calibri"/></font>', // 0: normal
      '<font><b/><sz val="13"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>', // 1: title
      '<font><i/><sz val="9.5"/><color rgb="FF475569"/><name val="Calibri"/></font>', // 2: subtitle
      '<font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>', // 3: group header
      '<font><b/><sz val="10"/><color rgb="FF0F172A"/><name val="Calibri"/></font>', // 4: col header
      '<font><b/><sz val="10"/><color rgb="FF065F46"/><name val="Calibri"/></font>', // 5: positive
      '<font><sz val="10"/><color rgb="FF64748B"/><name val="Calibri"/></font>', // 6: neutral
      '<font><b/><sz val="10"/><color rgb="FF92400E"/><name val="Calibri"/></font>', // 7: warning
    ];

    const borders = [
      '<border><left/><right/><top/><bottom/><diagonal/></border>', // 0: none
      '<border><left style="thin"><color rgb="FFCBD5E1"/></left><right style="thin"><color rgb="FFCBD5E1"/></right><top style="thin"><color rgb="FFCBD5E1"/></top><bottom style="thin"><color rgb="FFCBD5E1"/></bottom><diagonal/></border>', // 1: data
      '<border><left style="thin"><color rgb="FF94A3B8"/></left><right style="thin"><color rgb="FF94A3B8"/></right><top style="thin"><color rgb="FF94A3B8"/></top><bottom style="medium"><color rgb="FF64748B"/></bottom><diagonal/></border>', // 2: header
      '<border><left style="thin"><color rgb="FFFFFFFF"/></left><right style="thin"><color rgb="FFFFFFFF"/></right><top style="thin"><color rgb="FFFFFFFF"/></top><bottom style="thin"><color rgb="FFFFFFFF"/></bottom><diagonal/></border>', // 3: group header
    ];

    const xfs = [
      // 0: default
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>',
      // 1: Title banner
      '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>',
      // 2: Subtitle bar
      '<xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>',
      // 3..11: Group headers 0..8 (fillId 4..12)
      '<xf numFmtId="0" fontId="3" fillId="4" borderId="3" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>',
      '<xf numFmtId="0" fontId="3" fillId="5" borderId="3" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>',
      '<xf numFmtId="0" fontId="3" fillId="6" borderId="3" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>',
      '<xf numFmtId="0" fontId="3" fillId="7" borderId="3" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>',
      '<xf numFmtId="0" fontId="3" fillId="8" borderId="3" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>',
      '<xf numFmtId="0" fontId="3" fillId="9" borderId="3" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>',
      '<xf numFmtId="0" fontId="3" fillId="10" borderId="3" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>',
      '<xf numFmtId="0" fontId="3" fillId="11" borderId="3" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>',
      '<xf numFmtId="0" fontId="3" fillId="12" borderId="3" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>',
      // 12: Sub-column header
      '<xf numFmtId="0" fontId="4" fillId="13" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>',
      // 13: Data even left
      '<xf numFmtId="0" fontId="0" fillId="14" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="top" wrapText="1"/></xf>',
      // 14: Data odd left
      '<xf numFmtId="0" fontId="0" fillId="15" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="top" wrapText="1"/></xf>',
      // 15: Data even center
      '<xf numFmtId="0" fontId="0" fillId="14" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="top" wrapText="1"/></xf>',
      // 16: Data odd center
      '<xf numFmtId="0" fontId="0" fillId="15" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="top" wrapText="1"/></xf>',
      // 17: Positive badge (Ya / Terverifikasi / Sudah TTD)
      '<xf numFmtId="0" fontId="5" fillId="16" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="top" wrapText="1"/></xf>',
      // 18: Neutral badge (Tidak)
      '<xf numFmtId="0" fontId="6" fillId="17" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="top" wrapText="1"/></xf>',
      // 19: Warning badge (Perlu Cek / Belum TTD)
      '<xf numFmtId="0" fontId="7" fillId="18" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="top" wrapText="1"/></xf>',
    ];

    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<fonts count="' + fonts.length + '">' + fonts.join('') + '</fonts>' +
      '<fills count="' + fills.length + '">' + fills.join('') + '</fills>' +
      '<borders count="' + borders.length + '">' + borders.join('') + '</borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="' + xfs.length + '">' + xfs.join('') + '</cellXfs>' +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
      '</styleSheet>'
    );
  }

  function buildSheetXml(records) {
    const colCount = COLUMNS.length;
    const lastCol = colLetter(colCount - 1);
    const lastRow = Math.max(5, 4 + records.length);

    const merges = [];
    const rows = [];

    // Row 1: Title banner
    merges.push('A1:' + lastCol + '1');
    let r1 = '<row r="1" ht="30" customHeight="1">';
    for (let c = 0; c < colCount; c++) {
      r1 += cellInlineStr(colLetter(c) + '1', 1, c === 0 ? 'REKAP FORMULIR KEBUTUHAN TAMU — PT. ZHI XING INDONESIA (ZXI/FRM/HRG/23/02)' : '');
    }
    r1 += '</row>';
    rows.push(r1);

    // Row 2: Export metadata
    const nowStr = new Date().toLocaleString('id-ID', {
      day: '2-digit',
      month: 'long',
      year: 'numeric',
      hour: '2-digit',
      minute: '2-digit',
    });
    merges.push('A2:' + lastCol + '2');
    let r2 = '<row r="2" ht="20" customHeight="1">';
    for (let c = 0; c < colCount; c++) {
      r2 += cellInlineStr(colLetter(c) + '2', 2, c === 0 ? 'Diekspor pada: ' + nowStr + '   |   Total Formulir: ' + records.length : '');
    }
    r2 += '</row>';
    rows.push(r2);

    // Row 3: Grouped section headers
    const groupRanges = [];
    let gStart = 0;
    while (gStart < colCount) {
      const gId = COLUMNS[gStart].group;
      let gEnd = gStart;
      while (gEnd + 1 < colCount && COLUMNS[gEnd + 1].group === gId) gEnd++;
      groupRanges.push({ groupId: gId, start: gStart, end: gEnd });
      if (gEnd > gStart) {
        merges.push(colLetter(gStart) + '3:' + colLetter(gEnd) + '3');
      }
      gStart = gEnd + 1;
    }

    let r3 = '<row r="3" ht="24" customHeight="1">';
    groupRanges.forEach(function (gr) {
      const gMeta = GROUPS[gr.groupId];
      for (let c = gr.start; c <= gr.end; c++) {
        r3 += cellInlineStr(colLetter(c) + '3', gMeta.styleIdx, c === gr.start ? gMeta.title : '');
      }
    });
    r3 += '</row>';
    rows.push(r3);

    // Row 4: Column headers
    let r4 = '<row r="4" ht="30" customHeight="1">';
    COLUMNS.forEach(function (col, cIdx) {
      r4 += cellInlineStr(colLetter(cIdx) + '4', 12, col.header);
    });
    r4 += '</row>';
    rows.push(r4);

    // Row 5+: Data rows
    records.forEach(function (rec, idx) {
      const rowNum = 5 + idx;
      const isOdd = idx % 2 === 1;
      const noteLen = (rec.kebutuhan_lainnya_catatan || '').length;
      const hotelLen = (rec.akomodasi_hotel || '').length;
      const estLines = Math.max(1, Math.ceil(Math.max(noteLen / 38, hotelLen / 24)));
      const rowHeight = Math.min(90, Math.max(22, estLines * 16 + 6));

      let rowXml = '<row r="' + rowNum + '" ht="' + rowHeight + '" customHeight="1">';
      COLUMNS.forEach(function (col, cIdx) {
        const ref = colLetter(cIdx) + rowNum;
        let val = '';
        if (col.key === '_no') {
          rowXml += cellNumber(ref, isOdd ? 16 : 15, idx + 1);
          return;
        } else if (col.key === '_makanan_jenis_str') {
          val = Array.isArray(rec.makanan_jenis) ? rec.makanan_jenis.join(', ') : String(rec.makanan_jenis || '');
        } else {
          val = rec[col.key] != null ? String(rec[col.key]) : '';
        }

        // Numeric optional (e.g. jumlah_tamu if pure integer)
        if (col.type === 'number_opt' && /^\d+$/.test(val.trim())) {
          rowXml += cellNumber(ref, isOdd ? 16 : 15, parseInt(val.trim(), 10));
          return;
        }

        let styleIdx = isOdd ? 14 : 13;
        if (col.align === 'center') {
          styleIdx = isOdd ? 16 : 15;
        } else if (col.align === 'badge') {
          const lower = val.trim().toLowerCase();
          if (lower === 'ya' || lower === 'terverifikasi' || lower === 'sudah ttd') {
            styleIdx = 17;
          } else if (lower === 'tidak') {
            styleIdx = 18;
          } else if (lower === 'perlu cek' || lower === 'belum ttd') {
            styleIdx = 19;
          } else {
            styleIdx = isOdd ? 16 : 15;
          }
        }

        rowXml += cellInlineStr(ref, styleIdx, val);
      });
      rowXml += '</row>';
      rows.push(rowXml);
    });

    const colsXml = COLUMNS.map(function (col, i) {
      return '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + col.width + '" customWidth="1"/>';
    }).join('');

    const mergesXml =
      '<mergeCells count="' +
      merges.length +
      '">' +
      merges
        .map(function (m) {
          return '<mergeCell ref="' + m + '"/>';
        })
        .join('') +
      '</mergeCells>';

    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<dimension ref="A1:' + lastCol + lastRow + '"/>' +
      '<sheetViews><sheetView workbookViewId="0">' +
      '<pane ySplit="4" topLeftCell="A5" activePane="bottomLeft" state="frozen"/>' +
      '<selection pane="bottomLeft" activeCell="A5" sqref="A5"/>' +
      '</sheetView></sheetViews>' +
      '<sheetFormatPr defaultRowHeight="20"/>' +
      '<cols>' + colsXml + '</cols>' +
      '<sheetData>' + rows.join('') + '</sheetData>' +
      '<autoFilter ref="A4:' + lastCol + lastRow + '"/>' +
      mergesXml +
      '<pageSetup orientation="landscape" paperSize="9"/>' +
      '</worksheet>'
    );
  }

  // ---- Pure JS ZIP writer (Store method, valid CRC-32, UTF-8 filenames) ----
  const CRC_TABLE = (function () {
    const t = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) {
        c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      }
      t[n] = c >>> 0;
    }
    return t;
  })();

  function crc32(bytes) {
    let c = 0xffffffff;
    for (let i = 0; i < bytes.length; i++) {
      c = CRC_TABLE[(c ^ bytes[i]) & 0xff] ^ (c >>> 8);
    }
    return (c ^ 0xffffffff) >>> 0;
  }

  function dosTimeDate(date) {
    const d = date || new Date();
    const dosTime = ((d.getHours() & 0x1f) << 11) | ((d.getMinutes() & 0x3f) << 5) | ((d.getSeconds() >> 1) & 0x1f);
    const dosDate = (((Math.max(1980, d.getFullYear()) - 1980) & 0x7f) << 9) | (((d.getMonth() + 1) & 0x0f) << 5) | (d.getDate() & 0x1f);
    return { time: dosTime, date: dosDate };
  }

  function createZipBlob(files) {
    const encoder = new TextEncoder();
    const dt = dosTimeDate(new Date());
    const localParts = [];
    const centralParts = [];
    let offset = 0;

    files.forEach(function (entry) {
      const nameBytes = encoder.encode(entry.name);
      const dataBytes = typeof entry.content === 'string' ? encoder.encode(entry.content) : entry.content;
      const crc = crc32(dataBytes);
      const size = dataBytes.length;

      // Local File Header (30 bytes)
      const lfh = new ArrayBuffer(30);
      const lv = new DataView(lfh);
      lv.setUint32(0, 0x04034b50, true);
      lv.setUint16(4, 20, true); // version needed
      lv.setUint16(6, 0x0800, true); // UTF-8 flag
      lv.setUint16(8, 0, true); // store (uncompressed)
      lv.setUint16(10, dt.time, true);
      lv.setUint16(12, dt.date, true);
      lv.setUint32(14, crc, true);
      lv.setUint32(18, size, true);
      lv.setUint32(22, size, true);
      lv.setUint16(26, nameBytes.length, true);
      lv.setUint16(28, 0, true);

      localParts.push(new Uint8Array(lfh), nameBytes, dataBytes);

      // Central Directory Header (46 bytes)
      const cdh = new ArrayBuffer(46);
      const cv = new DataView(cdh);
      cv.setUint32(0, 0x02014b50, true);
      cv.setUint16(4, 20, true); // version made by
      cv.setUint16(6, 20, true); // version needed
      cv.setUint16(8, 0x0800, true); // UTF-8 flag
      cv.setUint16(10, 0, true); // store
      cv.setUint16(12, dt.time, true);
      cv.setUint16(14, dt.date, true);
      cv.setUint32(16, crc, true);
      cv.setUint32(20, size, true);
      cv.setUint32(24, size, true);
      cv.setUint16(28, nameBytes.length, true);
      cv.setUint16(30, 0, true); // extra
      cv.setUint16(32, 0, true); // comment
      cv.setUint16(34, 0, true); // disk start
      cv.setUint16(36, 0, true); // internal attrs
      cv.setUint32(38, 0, true); // external attrs
      cv.setUint32(42, offset, true);

      centralParts.push(new Uint8Array(cdh), nameBytes);
      offset += 30 + nameBytes.length + size;
    });

    let centralSize = 0;
    centralParts.forEach(function (p) {
      centralSize += p.length;
    });

    // End of Central Directory (22 bytes)
    const eocd = new ArrayBuffer(22);
    const ev = new DataView(eocd);
    ev.setUint32(0, 0x06054b50, true);
    ev.setUint16(4, 0, true);
    ev.setUint16(6, 0, true);
    ev.setUint16(8, files.length, true);
    ev.setUint16(10, files.length, true);
    ev.setUint32(12, centralSize, true);
    ev.setUint32(16, offset, true);
    ev.setUint16(20, 0, true);

    return new Blob(localParts.concat(centralParts, [new Uint8Array(eocd)]), {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
  }

  FKT.Excel = {
    COLUMNS: COLUMNS,

    buildWorkbookBlob: function (records) {
      const contentTypesXml =
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
        '</Types>';

      const rootRelsXml =
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
        '</Relationships>';

      const wbRelsXml =
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
        '</Relationships>';

      const wbXml =
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        '<sheets><sheet name="Rekap Kebutuhan Tamu" sheetId="1" r:id="rId1"/></sheets>' +
        '</workbook>';

      const files = [
        { name: '[Content_Types].xml', content: contentTypesXml },
        { name: '_rels/.rels', content: rootRelsXml },
        { name: 'xl/workbook.xml', content: wbXml },
        { name: 'xl/_rels/workbook.xml.rels', content: wbRelsXml },
        { name: 'xl/styles.xml', content: buildStylesXml() },
        { name: 'xl/worksheets/sheet1.xml', content: buildSheetXml(records || []) },
      ];

      return createZipBlob(files);
    },

    downloadExcel: function (records, filename) {
      if (!records || !records.length) {
        throw new Error('Belum ada data formulir untuk diekspor ke Excel.');
      }
      const blob = this.buildWorkbookBlob(records);
      const pad = function (n) {
        return String(n).padStart(2, '0');
      };
      const now = new Date();
      const stamp =
        now.getFullYear() +
        pad(now.getMonth() + 1) +
        pad(now.getDate()) +
        '_' +
        pad(now.getHours()) +
        pad(now.getMinutes());
      const outName = filename || 'Rekap_Formulir_Kebutuhan_Tamu_' + stamp + '.xlsx';

      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = outName;
      document.body.appendChild(a);
      a.click();
      setTimeout(function () {
        document.body.removeChild(a);
        URL.revokeObjectURL(url);
      }, 1500);
      return outName;
    },
  };
})(window);
