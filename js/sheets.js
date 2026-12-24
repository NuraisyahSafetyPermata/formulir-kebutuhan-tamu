/**
 * Google Sheets Auto-Sync client via Google Apps Script Web App.
 * Uses text/plain POST to avoid CORS preflight issues from browser/file://.
 */
(function (global) {
  const FKT = (global.FKT = global.FKT || {});

  function validateUrl(url) {
    const clean = (url || '').trim();
    if (!clean) {
      throw new Error('URL Web App Google Sheets belum diisi.');
    }
    if (!/^https:\/\/script\.google\.com\/macros\/s\/.+\/exec/i.test(clean)) {
      throw new Error('Format URL tidak valid. Pastikan URL berawalan https://script.google.com/macros/s/... dan berakhiran /exec');
    }
    return clean;
  }

  FKT.Sheets = {
    testConnection: async function (url) {
      const cleanUrl = validateUrl(url);
      const res = await fetch(cleanUrl + '?action=ping', {
        method: 'GET',
        redirect: 'follow',
      });
      const text = await res.text();
      let data = null;
      try {
        data = JSON.parse(text);
      } catch (e) {
        throw new Error(
          'Respons bukan JSON. Pastikan saat Deploy Apps Script Anda memilih "Who has access: Anyone".'
        );
      }
      if (!data || !data.ok) {
        throw new Error((data && data.error) || 'Gagal terhubung ke Google Sheets.');
      }
      return data;
    },

    syncRecord: async function (record, settings) {
      const cleanUrl = validateUrl(settings && settings.sheetsUrl);
      const sheetName = (settings && settings.sheetsName ? settings.sheetsName : 'Kebutuhan Tamu').trim();

      const res = await fetch(cleanUrl, {
        method: 'POST',
        redirect: 'follow',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({
          action: 'upsert',
          sheetName: sheetName,
          record: record,
        }),
      });

      const text = await res.text();
      let data = null;
      try {
        data = JSON.parse(text);
      } catch (e) {
        throw new Error('Gagal membaca respons Google Sheets. Cek izin akses "Anyone" di Apps Script.');
      }
      if (!data || !data.ok) {
        throw new Error((data && data.error) || 'Gagal menyimpan ke Google Sheets.');
      }
      return data;
    },

    deleteRecords: async function (ids, settings) {
      if (!ids || !ids.length) return { ok: true, deleted: 0 };
      const cleanUrl = validateUrl(settings && settings.sheetsUrl);
      const sheetName = (settings && settings.sheetsName ? settings.sheetsName : 'Kebutuhan Tamu').trim();

      const res = await fetch(cleanUrl, {
        method: 'POST',
        redirect: 'follow',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({ action: 'delete', sheetName: sheetName, ids: ids }),
      });

      const text = await res.text();
      let data = null;
      try {
        data = JSON.parse(text);
      } catch (e) {
        throw new Error('Gagal membaca respons Google Sheets.');
      }
      if (!data || !data.ok) {
        throw new Error((data && data.error) || 'Gagal menghapus data di Google Sheets.');
      }
      return data;
    },

    syncBatch: async function (records, settings) {
      if (!records || !records.length) {
        throw new Error('Belum ada data untuk dikirim ke Google Sheets.');
      }
      const cleanUrl = validateUrl(settings && settings.sheetsUrl);
      const sheetName = (settings && settings.sheetsName ? settings.sheetsName : 'Kebutuhan Tamu').trim();

      const res = await fetch(cleanUrl, {
        method: 'POST',
        redirect: 'follow',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({
          action: 'upsertBatch',
          sheetName: sheetName,
          records: records,
        }),
      });

      const text = await res.text();
      let data = null;
      try {
        data = JSON.parse(text);
      } catch (e) {
        throw new Error('Gagal membaca respons Google Sheets. Cek izin akses "Anyone" di Apps Script.');
      }
      if (!data || !data.ok) {
        throw new Error((data && data.error) || 'Gagal mengirim batch ke Google Sheets.');
      }
      return data;
    },
  };
})(window);
