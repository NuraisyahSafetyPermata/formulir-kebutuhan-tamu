/**
 * Main UI controller for Formulir Kebutuhan Tamu AI Scanner & Excel Rekap.
 */
(function (global) {
  const FKT = global.FKT;

  // ---- Application State ----
  const state = {
    settings: FKT.DB.getSettings(),
    queue: [], // { uid, file, filename, mimeType, previewUrl, thumbnailDataUrl, status: 'pending'|'scanning'|'review'|'saved'|'error', error, record, isExistingEdit }
    selectedUid: null,
    history: [],
    selectedHistoryIds: new Set(),
    viewerZoom: 1,
    viewerRotate: 0,
    isBatchScanning: false,
  };

  // ---- DOM Helpers ----
  const $ = function (id) {
    return document.getElementById(id);
  };

  function showToast(msg, type) {
    const el = document.createElement('div');
    el.className = 'toast ' + (type || '');
    el.textContent = msg;
    $('toastContainer').appendChild(el);
    setTimeout(function () {
      el.remove();
    }, 3600);
  }

  function escapeHtml(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  // ---- Tabs ----
  function switchTab(tabName) {
    document.querySelectorAll('.tab-btn').forEach(function (btn) {
      btn.classList.toggle('active', btn.dataset.tab === tabName);
    });
    document.querySelectorAll('.tab-panel').forEach(function (panel) {
      panel.classList.toggle('active', panel.id === 'tab-' + tabName);
    });
    if (tabName === 'history') {
      renderHistory();
    }
  }

  // ---- Settings & API Status ----
  function updateApiStatusUI() {
    const pill = $('btnApiStatus');
    const txt = $('apiStatusText');
    if (state.settings.apiKey) {
      pill.classList.add('ready');
      txt.textContent = 'Gemini AI Siap (' + state.settings.model + ')';
    } else {
      pill.classList.remove('ready');
      txt.textContent = 'Atur API Key Gemini';
    }
  }

  function openSettingsModal() {
    $('inputApiKey').value = state.settings.apiKey || '';
    $('inputApiKey').type = 'password';
    $('btnToggleKey').textContent = 'Lihat';
    $('selectModel').value = state.settings.model || FKT.DEFAULT_MODEL;
    if (!$('selectModel').value) $('selectModel').value = FKT.DEFAULT_MODEL;
    $('testResultBox').textContent = '';
    $('settingsModal').classList.add('open');
  }

  function closeSettingsModal() {
    $('settingsModal').classList.remove('open');
  }

  function updateSheetsStatusUI() {
    const pill = $('btnSheetsStatus');
    const txt = $('sheetsStatusText');
    if (state.settings.sheetsUrl) {
      pill.classList.add('ready');
      txt.textContent = state.settings.autoSyncSheets ? 'Sheets Auto-Sync' : 'Sheets Terhubung';
    } else {
      pill.classList.remove('ready');
      txt.textContent = 'Atur Google Sheets';
    }
  }

  function openSheetsModal() {
    $('inputSheetsUrl').value = state.settings.sheetsUrl || '';
    $('inputSheetsName').value = state.settings.sheetsName || 'Kebutuhan Tamu';
    $('chkAutoSyncSheets').checked = state.settings.autoSyncSheets !== false;
    $('sheetsTestResultBox').textContent = '';
    $('sheetsModal').classList.add('open');
  }

  function closeSheetsModal() {
    $('sheetsModal').classList.remove('open');
  }

  const APPS_SCRIPT_CODE = window.FKT_APPS_SCRIPT || '';

  // ---- Queue & Upload Handling ----
  function getSelectedItem() {
    return state.queue.find(function (q) {
      return q.uid === state.selectedUid;
    });
  }

  async function addFilesToQueue(fileList) {
    const files = Array.from(fileList || []).filter(function (f) {
      return /^image\//.test(f.type) || f.type === 'application/pdf' || /\.(jpg|jpeg|png|webp|pdf)$/i.test(f.name);
    });

    if (!files.length) {
      showToast('Format file tidak didukung. Gunakan JPG, PNG, WebP, atau PDF.', 'warn');
      return;
    }

    const newItems = [];
    for (let i = 0; i < files.length; i++) {
      const f = files[i];
      const uid = 'q_' + Date.now() + '_' + Math.random().toString(36).slice(2, 7);
      const isPdf = f.type === 'application/pdf' || /\.pdf$/i.test(f.name);
      const item = {
        uid: uid,
        file: f,
        filename: f.name,
        mimeType: isPdf ? 'application/pdf' : f.type || 'image/jpeg',
        previewUrl: URL.createObjectURL(f),
        thumbnailDataUrl: '',
        status: 'pending',
        error: '',
        record: FKT.createEmptyRecord({ source_filename: f.name, source_mime: isPdf ? 'application/pdf' : 'image/jpeg' }),
        isExistingEdit: false,
      };
      state.queue.push(item);
      newItems.push(item);
    }

    if (!state.selectedUid && newItems.length) {
      selectQueueItem(newItems[0].uid);
    } else {
      renderQueue();
    }

    showToast(newItems.length + ' file ditambahkan ke antrean.', 'success');

    if ($('chkAutoScan').checked) {
      if (!state.settings.apiKey) {
        showToast('Masukkan Gemini API Key terlebih dahulu untuk membaca file secara otomatis.', 'warn');
        openSettingsModal();
        return;
      }
      await scanItems(newItems);
    }
  }

  async function scanSingleItem(item) {
    if (!item || !item.file) {
      showToast('Item ini tidak memiliki file gambar/PDF untuk di-scan AI.', 'warn');
      return;
    }
    if (!state.settings.apiKey) {
      openSettingsModal();
      showToast('Silakan isi Gemini API Key terlebih dahulu.', 'warn');
      return;
    }

    item.status = 'scanning';
    item.error = '';
    renderQueue();
    if (state.selectedUid === item.uid) renderWorkbench();

    try {
      const payload = await FKT.Gemini.prepareFilePayload(item.file);
      item.thumbnailDataUrl = payload.thumbnailDataUrl;
      if (payload.mimeType !== 'application/pdf') {
        item.previewUrl = payload.previewUrl;
      }

      const extracted = await FKT.Gemini.extractForm(payload, state.settings);
      item.record = FKT.normalizeRecord(extracted, {
        id: item.record.id,
        source_filename: item.filename,
        source_mime: payload.mimeType,
        thumbnail_data_url: payload.thumbnailDataUrl,
        status: extracted.catatan_ai ? 'Perlu Cek' : 'Perlu Cek',
      });
      item.status = 'review';
      item.error = '';
    } catch (err) {
      item.status = 'error';
      item.error = err && err.message ? err.message : 'Gagal membaca dokumen.';
    }

    renderQueue();
    if (state.selectedUid === item.uid) renderWorkbench();
  }

  async function scanItems(items) {
    if (state.isBatchScanning) return;
    const targets = items.filter(function (i) {
      return i.file && (i.status === 'pending' || i.status === 'error');
    });
    if (!targets.length) {
      showToast('Semua file pada antrean sudah dibaca.', 'warn');
      return;
    }

    state.isBatchScanning = true;
    const track = $('queueProgressTrack');
    const fill = $('queueProgressFill');
    track.classList.add('visible');
    fill.style.width = '5%';

    let okCount = 0;
    let errCount = 0;

    for (let i = 0; i < targets.length; i++) {
      const item = targets[i];
      if (i === 0 && (!state.selectedUid || !getSelectedItem())) {
        state.selectedUid = item.uid;
      }
      await scanSingleItem(item);
      if (item.status === 'review') okCount++;
      else if (item.status === 'error') errCount++;
      fill.style.width = Math.round(((i + 1) / targets.length) * 100) + '%';
    }

    state.isBatchScanning = false;
    setTimeout(function () {
      track.classList.remove('visible');
      fill.style.width = '0%';
    }, 600);

    if (okCount > 0 && errCount === 0) {
      showToast('Selesai membaca ' + okCount + ' formulir! Silakan cek lalu simpan ke rekap.', 'success');
    } else if (okCount > 0 && errCount > 0) {
      showToast(okCount + ' berhasil dibaca, ' + errCount + ' gagal. Cek item bertanda merah.', 'warn');
    } else if (errCount > 0) {
      showToast('Gagal membaca ' + errCount + ' file. Periksa pesan error atau API Key.', 'error');
    }
  }

  function selectQueueItem(uid) {
    // Flush current form edits into previously selected item before switching
    syncFormToSelectedItem();
    state.selectedUid = uid;
    state.viewerZoom = 1;
    state.viewerRotate = 0;
    renderQueue();
    renderWorkbench();
  }

  function removeQueueItem(uid) {
    const idx = state.queue.findIndex(function (q) {
      return q.uid === uid;
    });
    if (idx < 0) return;
    const removed = state.queue.splice(idx, 1)[0];
    if (removed.previewUrl && removed.previewUrl.startsWith('blob:')) {
      URL.revokeObjectURL(removed.previewUrl);
    }
    if (state.selectedUid === uid) {
      state.selectedUid = state.queue.length ? state.queue[Math.min(idx, state.queue.length - 1)].uid : null;
    }
    renderQueue();
    renderWorkbench();
  }

  function renderQueue() {
    $('queueCountBadge').textContent = state.queue.length;
    const sec = $('queueSection');
    if (!state.queue.length) {
      sec.classList.add('hidden');
      $('workbench').classList.add('hidden');
      return;
    }
    sec.classList.remove('hidden');

    const counts = { pending: 0, scanning: 0, review: 0, saved: 0, error: 0 };
    state.queue.forEach(function (q) {
      counts[q.status] = (counts[q.status] || 0) + 1;
    });
    $('queueStatsText').textContent =
      state.queue.length +
      ' file · ' +
      counts.review +
      ' siap cek · ' +
      counts.saved +
      ' tersimpan' +
      (counts.error ? ' · ' + counts.error + ' gagal' : '');

    const statusBadgeMap = {
      pending: '<span class="badge badge-pending">Menunggu Scan</span>',
      scanning: '<span class="badge badge-scanning"><span class="spinner"></span> Membaca AI...</span>',
      review: '<span class="badge badge-review">Siap Dicek</span>',
      saved: '<span class="badge badge-saved">&#10003; Tersimpan</span>',
      error: '<span class="badge badge-error">Gagal</span>',
    };

    const strip = $('queueStrip');
    strip.innerHTML = state.queue
      .map(function (item) {
        const guest = item.record.nama_tamu
          ? item.record.nama_tamu + (item.record.nama_perusahaan ? ' (' + item.record.nama_perusahaan + ')' : '')
          : 'Belum terbaca';
        return (
          '<div class="queue-item ' +
          (item.uid === state.selectedUid ? 'selected' : '') +
          '" data-uid="' +
          item.uid +
          '">' +
          '<div class="queue-item-top">' +
          '<div class="queue-filename" title="' +
          escapeHtml(item.filename) +
          '">' +
          escapeHtml(item.filename) +
          '</div>' +
          '<button type="button" class="queue-remove" data-remove-uid="' +
          item.uid +
          '" title="Hapus dari antrean">&times;</button>' +
          '</div>' +
          '<div class="queue-meta">' +
          escapeHtml(guest) +
          '</div>' +
          '<div>' +
          (statusBadgeMap[item.status] || '') +
          '</div>' +
          '</div>'
        );
      })
      .join('');
  }

  // ---- Workbench (Viewer + Form) ----
  function renderWorkbench() {
    const item = getSelectedItem();
    const wb = $('workbench');
    if (!item) {
      wb.classList.add('hidden');
      return;
    }
    wb.classList.remove('hidden');

    // Viewer
    $('viewerFilename').textContent = item.filename || 'Formulir';
    const stage = $('viewerStage');
    const preview = item.previewUrl || item.record.thumbnail_data_url;
    const isPdfPreview = Boolean(preview && item.mimeType === 'application/pdf');
    document.querySelector('.viewer-controls').classList.toggle('hidden', !preview || isPdfPreview);
    if (preview) {
      if (isPdfPreview) {
        stage.innerHTML = '<iframe src="' + preview + '" title="Pratinjau PDF"></iframe>';
      } else {
        stage.innerHTML = '<img id="viewerImg" src="' + preview + '" alt="Pratinjau Formulir" />';
        applyViewerTransform();
      }
    } else {
      stage.innerHTML =
        '<div class="viewer-empty">' +
        'Tidak ada gambar/PDF terlampir.<br/><span style="font-size:12px;">(Mode input manual atau data contoh)</span>' +
        '</div>';
    }

    // Header & status
    $('editorTitle').textContent = item.isExistingEdit ? 'Edit Data Tersimpan' : 'Hasil Pembacaan Formulir';
    $('editorSubtitle').textContent =
      item.status === 'scanning'
        ? 'Sedang membaca formulir dengan Gemini AI Vision...'
        : item.status === 'saved'
        ? 'Sudah tersimpan di Riwayat & siap diekspor ke Excel.'
        : 'Periksa hasil bacaan di bawah ini lalu klik Simpan ke Rekap.';
    $('btnRescanItem').classList.toggle('hidden', !item.file);
    $('btnRescanItem').disabled = item.status === 'scanning';

    // Banners
    const errBanner = $('editorErrorBanner');
    if (item.status === 'error' && item.error) {
      $('editorErrorText').textContent = item.error;
      errBanner.classList.add('visible');
    } else {
      errBanner.classList.remove('visible');
    }

    const noteBanner = $('aiNoteBanner');
    if (item.record.catatan_ai) {
      $('aiNoteText').textContent = item.record.catatan_ai;
      noteBanner.classList.add('visible');
    } else {
      noteBanner.classList.remove('visible');
    }

    // Populate form inputs
    populateForm(item.record);
    $('editorSourceMeta').textContent = 'File: ' + (item.filename || '-');
  }

  function applyViewerTransform() {
    const img = $('viewerImg');
    if (!img) return;
    img.style.transform = 'scale(' + state.viewerZoom + ') rotate(' + state.viewerRotate + 'deg)';
    $('btnZoomReset').textContent = Math.round(state.viewerZoom * 100) + '%';
  }

  function populateForm(rec) {
    $('fieldStatus').value = rec.status || 'Perlu Cek';
    const form = $('formEditor');
    const inputs = form.querySelectorAll('input[name], textarea[name]');
    inputs.forEach(function (el) {
      el.value = rec[el.name] || '';
    });

    // Ya / Tidak buttons
    form.querySelectorAll('.yn-group').forEach(function (grp) {
      const field = grp.dataset.ynField;
      const val = rec[field] || '';
      grp.querySelectorAll('.yn-btn').forEach(function (btn) {
        btn.classList.remove('active-ya', 'active-tidak', 'active-empty');
        if (btn.dataset.val === val) {
          if (val === 'Ya') btn.classList.add('active-ya');
          else if (val === 'Tidak') btn.classList.add('active-tidak');
          else btn.classList.add('active-empty');
        }
      });
    });

    // Food checkboxes
    const foods = Array.isArray(rec.makanan_jenis) ? rec.makanan_jenis : [];
    $('foodChecks')
      .querySelectorAll('input[type="checkbox"]')
      .forEach(function (chk) {
        chk.checked = foods.some(function (f) {
          return f.toLowerCase() === chk.value.toLowerCase();
        });
      });
  }

  function readFormIntoRecord(baseRecord) {
    const rec = Object.assign({}, baseRecord);
    const form = $('formEditor');
    form.querySelectorAll('input[name], textarea[name]').forEach(function (el) {
      rec[el.name] = el.value.trim();
    });
    rec.status = $('fieldStatus').value;

    // Food checkboxes
    const selectedFoods = [];
    $('foodChecks')
      .querySelectorAll('input[type="checkbox"]:checked')
      .forEach(function (chk) {
        selectedFoods.push(chk.value);
      });
    rec.makanan_jenis = selectedFoods;
    return rec;
  }

  function syncFormToSelectedItem() {
    const item = getSelectedItem();
    if (!item) return;
    item.record = readFormIntoRecord(item.record);
  }

  async function saveCurrentItem(andAdvance) {
    const item = getSelectedItem();
    if (!item) return;
    syncFormToSelectedItem();

    if (!item.record.nama_tamu && !item.record.nama_pemohon) {
      showToast('Isi minimal Nama Tamu atau Nama Pemohon sebelum menyimpan.', 'warn');
      return;
    }

    item.record.status = 'Terverifikasi';
    if (item.thumbnailDataUrl) {
      item.record.thumbnail_data_url = item.thumbnailDataUrl;
    }

    const saved = await FKT.DB.save(item.record);
    item.record = saved;
    item.status = 'saved';
    await refreshHistory();
    renderQueue();
    renderWorkbench();

    if (state.settings.sheetsUrl && state.settings.autoSyncSheets) {
      try {
        await FKT.Sheets.syncRecord(saved, state.settings);
        showToast('Tersimpan & masuk ke Google Sheets: ' + (saved.nama_tamu || saved.source_filename), 'success');
      } catch (err) {
        showToast('Tersimpan lokal, tapi gagal kirim ke Sheets: ' + err.message, 'warn');
      }
    } else {
      showToast('Tersimpan: ' + (saved.nama_tamu || saved.source_filename), 'success');
    }

    if (andAdvance) {
      const next = state.queue.find(function (q) {
        return q.uid !== item.uid && q.status !== 'saved';
      });
      if (next) {
        selectQueueItem(next.uid);
      } else {
        showToast('Semua formulir dalam antrean sudah tersimpan! Siap Export Excel.', 'success');
      }
    }
  }

  async function saveAllReadyItems() {
    syncFormToSelectedItem();
    const ready = state.queue.filter(function (q) {
      return q.status === 'review' || (q.status === 'pending' && (q.record.nama_tamu || q.record.nama_pemohon));
    });
    if (!ready.length) {
      showToast('Tidak ada formulir baru yang siap disimpan.', 'warn');
      return;
    }
    const savedRecords = [];
    for (let i = 0; i < ready.length; i++) {
      const item = ready[i];
      if (item.thumbnailDataUrl) item.record.thumbnail_data_url = item.thumbnailDataUrl;
      item.record = await FKT.DB.save(item.record);
      item.status = 'saved';
      savedRecords.push(item.record);
    }
    await refreshHistory();
    renderQueue();
    renderWorkbench();

    if (state.settings.sheetsUrl && state.settings.autoSyncSheets) {
      try {
        await FKT.Sheets.syncBatch(savedRecords, state.settings);
        showToast(ready.length + ' formulir tersimpan & terkirim ke Google Sheets!', 'success');
      } catch (err) {
        showToast(ready.length + ' tersimpan lokal, tapi gagal sync Sheets: ' + err.message, 'warn');
      }
    } else {
      showToast(ready.length + ' formulir berhasil disimpan ke Rekap!', 'success');
    }
  }

  // Hapus baris yang sama di Google Sheets (jika Sheets terhubung)
  async function deleteFromSheets(ids, baseMsg) {
    if (!state.settings.sheetsUrl) {
      showToast(baseMsg, 'success');
      return;
    }
    try {
      const res = await FKT.Sheets.deleteRecords(ids, state.settings);
      showToast(baseMsg + ' Di Google Sheets juga terhapus (' + res.deleted + ' baris).', 'success');
    } catch (err) {
      showToast(baseMsg + ' TAPI gagal menghapus di Google Sheets: ' + err.message + ' (cek apakah skrip sudah versi v4 dan di-deploy New version)', 'warn');
    }
  }

  // ---- History & Rekap ----
  async function refreshHistory() {
    state.history = await FKT.DB.getAll();
    $('historyCountBadge').textContent = state.history.length;
    $('topExportLabel').textContent = 'Export Excel (' + state.history.length + ')';
    renderHistory();
  }

  function getFilteredHistory() {
    const q = ($('searchInput').value || '').trim().toLowerCase();
    const st = $('statusFilter').value;
    return state.history.filter(function (rec) {
      if (st !== 'all' && rec.status !== st) return false;
      if (!q) return true;
      const haystack = [
        rec.nama_tamu,
        rec.nama_perusahaan,
        rec.nama_pemohon,
        rec.departemen,
        rec.divisi,
        rec.tanggal_kedatangan,
        rec.kebutuhan_lainnya_catatan,
        rec.source_filename,
        rec.akomodasi_hotel,
      ]
        .join(' ')
        .toLowerCase();
      return haystack.indexOf(q) >= 0;
    });
  }

  function renderHistory() {
    const all = state.history;
    const verified = all.filter(function (r) {
      return r.status === 'Terverifikasi';
    }).length;
    const review = all.length - verified;
    const totalGuests = all.reduce(function (sum, r) {
      const n = parseInt(r.jumlah_tamu, 10);
      return sum + (isNaN(n) ? 0 : n);
    }, 0);

    $('statTotal').textContent = all.length;
    $('statVerified').textContent = verified;
    $('statReview').textContent = review;
    $('statGuests').textContent = totalGuests;

    const filtered = getFilteredHistory();
    const tbody = $('historyTbody');

    if (!filtered.length) {
      tbody.innerHTML =
        '<tr><td colspan="8" class="table-empty">' +
        (all.length
          ? 'Tidak ada data yang cocok dengan pencarian Anda.'
          : 'Belum ada formulir tersimpan. Unggah foto/PDF formulir di tab <strong>Upload &amp; Scan Form</strong> atau klik <strong>Muat Contoh Data</strong>.') +
        '</td></tr>';
      $('historyFooterInfo').textContent = 'Menampilkan 0 dari ' + all.length + ' formulir tersimpan.';
      updateSelectionButtons();
      return;
    }

    tbody.innerHTML = filtered
      .map(function (rec) {
        const checked = state.selectedHistoryIds.has(rec.id) ? 'checked' : '';
        const statusCls = rec.status === 'Terverifikasi' ? 'badge-ok' : 'badge-warn';

        const pills = [];
        if (rec.penjemputan_ya_tidak === 'Ya') {
          pills.push('<span class="mini-pill">Jemput' + (rec.penjemputan_lokasi ? ': ' + escapeHtml(rec.penjemputan_lokasi) : '') + '</span>');
        }
        if (rec.akomodasi_ya_tidak === 'Ya') {
          pills.push('<span class="mini-pill hotel">Akomodasi</span>');
        }
        if (rec.transportasi_ya_tidak === 'Ya') {
          pills.push('<span class="mini-pill car">Transport' + (rec.transportasi_jenis_kendaraan ? ': ' + escapeHtml(rec.transportasi_jenis_kendaraan) : '') + '</span>');
        }
        if (rec.makanan_ya_tidak === 'Ya') {
          const foods = Array.isArray(rec.makanan_jenis) && rec.makanan_jenis.length ? ': ' + rec.makanan_jenis.join(', ') : '';
          pills.push('<span class="mini-pill food">Konsumsi' + escapeHtml(foods) + '</span>');
        }

        const visitRange =
          rec.masa_kunjungan_mulai || rec.masa_kunjungan_selesai
            ? escapeHtml(rec.masa_kunjungan_mulai || '?') + ' s/d ' + escapeHtml(rec.masa_kunjungan_selesai || '?')
            : '';

        return (
          '<tr>' +
          '<td><input type="checkbox" class="row-chk" data-id="' +
          rec.id +
          '" ' +
          checked +
          ' style="accent-color: var(--primary);" /></td>' +
          '<td><span class="badge ' +
          statusCls +
          '">' +
          escapeHtml(rec.status || 'Perlu Cek') +
          '</span></td>' +
          '<td><strong>' +
          escapeHtml(rec.nama_tamu || '(Tanpa Nama)') +
          '</strong><div style="font-size:12px;color:var(--text-muted);">' +
          escapeHtml(rec.nama_perusahaan || '-') +
          (rec.jumlah_tamu ? ' &middot; ' + escapeHtml(rec.jumlah_tamu) + ' tamu' : '') +
          '</div></td>' +
          '<td><div>' +
          escapeHtml(rec.tanggal_kedatangan || '-') +
          (rec.waktu_kedatangan ? ' (' + escapeHtml(rec.waktu_kedatangan) + ')' : '') +
          '</div><div style="font-size:12px;color:var(--text-muted);">' +
          visitRange +
          '</div></td>' +
          '<td><div>' +
          escapeHtml(rec.nama_pemohon || '-') +
          '</div><div style="font-size:12px;color:var(--text-muted);">' +
          escapeHtml([rec.departemen, rec.divisi].filter(Boolean).join(' / ') || '-') +
          '</div></td>' +
          '<td><div class="needs-pills">' +
          (pills.length ? pills.join('') : '<span style="color:var(--text-muted);">-</span>') +
          '</div></td>' +
          '<td style="max-width:240px;font-size:12.5px;">' +
          escapeHtml(rec.kebutuhan_lainnya_catatan || '-') +
          '</td>' +
          '<td><div style="display:flex;gap:6px;">' +
          '<button type="button" class="btn btn-outline btn-sm" data-edit-id="' +
          rec.id +
          '">Edit</button>' +
          '<button type="button" class="btn btn-danger-outline btn-sm" data-del-id="' +
          rec.id +
          '">Hapus</button>' +
          '</div></td>' +
          '</tr>'
        );
      })
      .join('');

    $('historyFooterInfo').textContent =
      'Menampilkan ' + filtered.length + ' dari ' + all.length + ' formulir tersimpan di browser ini.';
    updateSelectionButtons();
  }

  function updateSelectionButtons() {
    const n = state.selectedHistoryIds.size;
    $('btnDeleteSelected').classList.toggle('hidden', n === 0);
    $('btnDeleteSelected').textContent = 'Hapus Terpilih (' + n + ')';
    $('btnExportSelected').textContent = n > 0 ? 'Export Excel Terpilih (' + n + ')' : 'Export Excel (.xlsx)';
  }

  function openHistoryRecordForEdit(id) {
    const rec = state.history.find(function (r) {
      return r.id === id;
    });
    if (!rec) return;

    // Check if already in queue
    let existing = state.queue.find(function (q) {
      return q.record && q.record.id === id;
    });
    if (!existing) {
      existing = {
        uid: 'edit_' + id,
        file: null,
        filename: rec.source_filename || rec.nama_tamu || 'Data Tersimpan',
        mimeType: rec.source_mime || 'image/jpeg',
        previewUrl: rec.thumbnail_data_url || '',
        thumbnailDataUrl: rec.thumbnail_data_url || '',
        status: 'saved',
        error: '',
        record: FKT.normalizeRecord(rec, rec),
        isExistingEdit: true,
      };
      state.queue.unshift(existing);
    }
    switchTab('scan');
    selectQueueItem(existing.uid);
  }

  function triggerExcelExport(records) {
    try {
      const list = records && records.length ? records : state.history;
      if (!list.length) {
        showToast('Belum ada data tersimpan untuk diekspor ke Excel.', 'warn');
        return;
      }
      // Sort chronologically by created_at ascending so row 1 = oldest, latest at bottom
      const ordered = list.slice().sort(function (a, b) {
        return (a.created_at || '').localeCompare(b.created_at || '');
      });
      const filename = FKT.Excel.downloadExcel(ordered);
      showToast('Berhasil export ' + ordered.length + ' formulir ke ' + filename, 'success');
    } catch (err) {
      showToast(err.message || 'Gagal membuat file Excel.', 'error');
    }
  }

  // ---- Event Bindings ----
  function init() {
    // Populate model selector
    $('selectModel').innerHTML = FKT.AVAILABLE_MODELS.map(function (m) {
      return '<option value="' + m.id + '">' + escapeHtml(m.label) + '</option>';
    }).join('');
    updateApiStatusUI();
    updateSheetsStatusUI();

    // Tabs
    document.querySelectorAll('.tab-btn').forEach(function (btn) {
      btn.addEventListener('click', function () {
        switchTab(btn.dataset.tab);
      });
    });

    // Topbar actions
    $('btnApiStatus').addEventListener('click', openSettingsModal);
    $('btnSheetsStatus').addEventListener('click', openSheetsModal);
    $('btnTopExport').addEventListener('click', function () {
      triggerExcelExport(state.history);
    });

    // Dropzone & file upload
    const dropzone = $('dropzone');
    const fileInput = $('fileInput');
    dropzone.addEventListener('click', function () {
      fileInput.click();
    });
    dropzone.addEventListener('keydown', function (e) {
      if (e.key === 'Enter' || e.key === ' ') {
        e.preventDefault();
        fileInput.click();
      }
    });
    $('btnPickFiles').addEventListener('click', function () {
      fileInput.click();
    });
    fileInput.addEventListener('change', function (e) {
      if (e.target.files && e.target.files.length) {
        addFilesToQueue(e.target.files);
        e.target.value = '';
      }
    });

    ['dragenter', 'dragover'].forEach(function (ev) {
      dropzone.addEventListener(ev, function (e) {
        e.preventDefault();
        dropzone.classList.add('dragover');
      });
    });
    ['dragleave', 'drop'].forEach(function (ev) {
      dropzone.addEventListener(ev, function (e) {
        e.preventDefault();
        dropzone.classList.remove('dragover');
      });
    });
    dropzone.addEventListener('drop', function (e) {
      if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length) {
        addFilesToQueue(e.dataTransfer.files);
      }
    });

    // Manual new & sample
    $('btnManualNew').addEventListener('click', function () {
      const uid = 'manual_' + Date.now();
      const item = {
        uid: uid,
        file: null,
        filename: 'Input_Manual_' + new Date().toLocaleDateString('id-ID'),
        mimeType: '',
        previewUrl: '',
        thumbnailDataUrl: '',
        status: 'review',
        error: '',
        record: FKT.createEmptyRecord({ source_filename: 'Input Manual' }),
        isExistingEdit: false,
      };
      state.queue.unshift(item);
      selectQueueItem(uid);
    });

    $('btnLoadSample').addEventListener('click', function () {
      const uid = 'sample_' + Date.now();
      const sample = FKT.createSampleRecord();
      const item = {
        uid: uid,
        file: null,
        filename: sample.source_filename,
        mimeType: '',
        previewUrl: '',
        thumbnailDataUrl: '',
        status: 'review',
        error: '',
        record: sample,
        isExistingEdit: false,
      };
      state.queue.unshift(item);
      selectQueueItem(uid);
      showToast('Data contoh (Raluca Petrovski) dimuat! Klik Simpan lalu coba Export Excel.', 'success');
    });

    // Queue actions
    $('btnScanAll').addEventListener('click', function () {
      scanItems(state.queue);
    });
    $('btnSaveAll').addEventListener('click', saveAllReadyItems);
    $('btnClearQueue').addEventListener('click', function () {
      state.queue.forEach(function (q) {
        if (q.previewUrl && q.previewUrl.startsWith('blob:')) URL.revokeObjectURL(q.previewUrl);
      });
      state.queue = [];
      state.selectedUid = null;
      renderQueue();
      renderWorkbench();
    });

    $('queueStrip').addEventListener('click', function (e) {
      const rm = e.target.closest('[data-remove-uid]');
      if (rm) {
        e.stopPropagation();
        removeQueueItem(rm.dataset.removeUid);
        return;
      }
      const card = e.target.closest('.queue-item');
      if (card) {
        selectQueueItem(card.dataset.uid);
      }
    });

    // Viewer controls
    $('btnZoomIn').addEventListener('click', function () {
      state.viewerZoom = Math.min(3, +(state.viewerZoom + 0.25).toFixed(2));
      applyViewerTransform();
    });
    $('btnZoomOut').addEventListener('click', function () {
      state.viewerZoom = Math.max(0.5, +(state.viewerZoom - 0.25).toFixed(2));
      applyViewerTransform();
    });
    $('btnZoomReset').addEventListener('click', function () {
      state.viewerZoom = 1;
      state.viewerRotate = 0;
      applyViewerTransform();
    });
    $('btnRotate').addEventListener('click', function () {
      state.viewerRotate = (state.viewerRotate + 90) % 360;
      applyViewerTransform();
    });

    // Editor Ya / Tidak toggles
    $('formEditor').addEventListener('click', function (e) {
      const btn = e.target.closest('.yn-btn');
      if (!btn) return;
      const grp = btn.closest('.yn-group');
      const field = grp.dataset.ynField;
      const val = btn.dataset.val;
      const item = getSelectedItem();
      if (item) {
        item.record[field] = val;
        item.record = readFormIntoRecord(item.record);
        populateForm(item.record);
      }
    });

    $('btnRescanItem').addEventListener('click', function () {
      const item = getSelectedItem();
      if (item) scanSingleItem(item);
    });
    $('btnSaveRecord').addEventListener('click', function () {
      saveCurrentItem(false);
    });
    $('btnSaveAndNext').addEventListener('click', function () {
      saveCurrentItem(true);
    });

    // History filters & actions
    $('searchInput').addEventListener('input', renderHistory);
    $('statusFilter').addEventListener('change', renderHistory);

    $('chkSelectAll').addEventListener('change', function (e) {
      const filtered = getFilteredHistory();
      if (e.target.checked) {
        filtered.forEach(function (r) {
          state.selectedHistoryIds.add(r.id);
        });
      } else {
        filtered.forEach(function (r) {
          state.selectedHistoryIds.delete(r.id);
        });
      }
      renderHistory();
    });

    $('historyTbody').addEventListener('change', function (e) {
      if (e.target.classList.contains('row-chk')) {
        const id = e.target.dataset.id;
        if (e.target.checked) state.selectedHistoryIds.add(id);
        else state.selectedHistoryIds.delete(id);
        updateSelectionButtons();
      }
    });

    $('historyTbody').addEventListener('click', async function (e) {
      const editBtn = e.target.closest('[data-edit-id]');
      if (editBtn) {
        openHistoryRecordForEdit(editBtn.dataset.editId);
        return;
      }
      const delBtn = e.target.closest('[data-del-id]');
      if (delBtn) {
        const id = delBtn.dataset.delId;
        if (confirm('Hapus data formulir ini dari riwayat?')) {
          await FKT.DB.delete(id);
          state.selectedHistoryIds.delete(id);
          await refreshHistory();
          await deleteFromSheets([id], 'Data formulir dihapus.');
        }
      }
    });

    $('btnExportSelected').addEventListener('click', function () {
      if (state.selectedHistoryIds.size > 0) {
        const chosen = state.history.filter(function (r) {
          return state.selectedHistoryIds.has(r.id);
        });
        triggerExcelExport(chosen);
      } else {
        triggerExcelExport(getFilteredHistory());
      }
    });

    $('btnDeleteSelected').addEventListener('click', async function () {
      const ids = Array.from(state.selectedHistoryIds);
      if (!ids.length) return;
      if (!confirm('Hapus ' + ids.length + ' formulir yang dipilih?')) return;
      await FKT.DB.deleteMany(ids);
      state.selectedHistoryIds.clear();
      $('chkSelectAll').checked = false;
      await refreshHistory();
      await deleteFromSheets(ids, ids.length + ' formulir berhasil dihapus.');
    });

    // JSON Backup & Restore
    $('btnBackupJson').addEventListener('click', function () {
      if (!state.history.length) {
        showToast('Belum ada data untuk di-backup.', 'warn');
        return;
      }
      const payload = JSON.stringify(
        { app: 'FormulirKebutuhanTamu', exported_at: new Date().toISOString(), records: state.history },
        null,
        2
      );
      const blob = new Blob([payload], { type: 'application/json' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'Backup_Formulir_Kebutuhan_Tamu_' + new Date().toISOString().slice(0, 10) + '.json';
      a.click();
      setTimeout(function () {
        URL.revokeObjectURL(url);
      }, 1000);
      showToast('File backup JSON berhasil diunduh.', 'success');
    });

    $('btnRestoreJson').addEventListener('click', function () {
      $('restoreFileInput').click();
    });

    $('restoreFileInput').addEventListener('change', function (e) {
      const file = e.target.files && e.target.files[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = async function () {
        try {
          const parsed = JSON.parse(reader.result);
          const list = Array.isArray(parsed) ? parsed : parsed.records;
          if (!Array.isArray(list) || !list.length) {
            throw new Error('Format file backup tidak valid.');
          }
          await FKT.DB.saveMany(list);
          await refreshHistory();
          showToast(list.length + ' data berhasil dipulihkan dari backup!', 'success');
        } catch (err) {
          showToast('Gagal restore backup: ' + err.message, 'error');
        }
      };
      reader.readAsText(file);
      e.target.value = '';
    });

    // Settings Modal
    $('btnCloseSettings').addEventListener('click', closeSettingsModal);
    $('settingsModal').addEventListener('click', function (e) {
      if (e.target === $('settingsModal')) closeSettingsModal();
    });

    $('btnToggleKey').addEventListener('click', function () {
      const inp = $('inputApiKey');
      if (inp.type === 'password') {
        inp.type = 'text';
        $('btnToggleKey').textContent = 'Sembunyi';
      } else {
        inp.type = 'password';
        $('btnToggleKey').textContent = 'Lihat';
      }
    });

    $('btnTestApi').addEventListener('click', async function () {
      const key = $('inputApiKey').value.trim();
      const mdl = $('selectModel').value;
      const box = $('testResultBox');
      box.style.color = 'var(--text-muted)';
      box.textContent = 'Menguji koneksi ke Gemini API...';
      try {
        // Muat daftar model asli dari akun, lalu pilih yang cocok
        try {
          const ids = await FKT.Gemini.listModels(key);
          if (ids.length) {
            const pref = ['gemini-3.5-flash-lite', 'gemini-3.5-flash', 'flash-lite', 'flash'];
            let pick = ids.indexOf(mdl) >= 0 ? mdl : null;
            for (let i = 0; !pick && i < pref.length; i++) {
              pick = ids.find(function (x) {
                return x === pref[i] || (pref[i].indexOf('gemini') < 0 && x.indexOf(pref[i]) >= 0);
              });
            }
            pick = pick || ids[0];
            $('selectModel').innerHTML = ids
              .map(function (id) {
                return '<option value="' + id + '">' + escapeHtml(id) + '</option>';
              })
              .join('');
            $('selectModel').value = pick;
          }
        } catch (e) {}
        const info = await FKT.Gemini.testConnection(key, $('selectModel').value);
        box.style.color = 'var(--emerald-text)';
        box.textContent = '✓ Koneksi berhasil! (' + (info && info.provider ? info.provider : 'Gemini AI') + ') siap membaca formulir.';
      } catch (err) {
        box.style.color = 'var(--red)';
        box.textContent = '✗ ' + (err.message || 'Gagal terhubung.');
      }
    });

    $('btnSaveSettings').addEventListener('click', function () {
      state.settings = Object.assign({}, state.settings, {
        apiKey: $('inputApiKey').value.trim(),
        model: $('selectModel').value,
      });
      FKT.DB.saveSettings(state.settings);
      updateApiStatusUI();
      closeSettingsModal();
      showToast('Pengaturan API berhasil disimpan.', 'success');
    });

    // Google Sheets Modal & Batch Sync
    $('btnCloseSheets').addEventListener('click', closeSheetsModal);
    $('sheetsModal').addEventListener('click', function (e) {
      if (e.target === $('sheetsModal')) closeSheetsModal();
    });

    $('btnCopyAppsScript').addEventListener('click', async function () {
      try {
        await navigator.clipboard.writeText(APPS_SCRIPT_CODE);
        showToast('Kode Apps Script disalin! Tempel di Extensions -> Apps Script.', 'success');
      } catch (e) {
        const ta = document.createElement('textarea');
        ta.value = APPS_SCRIPT_CODE;
        document.body.appendChild(ta);
        ta.select();
        document.execCommand('copy');
        document.body.removeChild(ta);
        showToast('Kode Apps Script disalin!', 'success');
      }
    });

    $('btnTestSheets').addEventListener('click', async function () {
      const url = $('inputSheetsUrl').value.trim();
      const box = $('sheetsTestResultBox');
      box.style.color = 'var(--text-muted)';
      box.textContent = 'Menguji koneksi ke Google Sheets...';
      try {
        const info = await FKT.Sheets.testConnection(url);
        box.style.color = 'var(--emerald-text)';
        box.textContent = '✓ ' + (info.message || 'Berhasil terhubung ke Google Sheets!');
      } catch (err) {
        box.style.color = 'var(--red)';
        box.textContent = '✗ ' + (err.message || 'Gagal terhubung.');
      }
    });

    $('btnSaveSheets').addEventListener('click', function () {
      state.settings = Object.assign({}, state.settings, {
        sheetsUrl: $('inputSheetsUrl').value.trim(),
        sheetsName: $('inputSheetsName').value.trim() || 'Kebutuhan Tamu',
        autoSyncSheets: $('chkAutoSyncSheets').checked,
      });
      FKT.DB.saveSettings(state.settings);
      updateSheetsStatusUI();
      closeSheetsModal();
      showToast('Pengaturan Google Sheets disimpan.', 'success');
    });

    $('btnSyncAllSheets').addEventListener('click', async function () {
      if (!state.settings.sheetsUrl) {
        openSheetsModal();
        showToast('Atur Web App URL Google Sheets terlebih dahulu.', 'warn');
        return;
      }
      const list = state.selectedHistoryIds.size > 0
        ? state.history.filter(function (r) { return state.selectedHistoryIds.has(r.id); })
        : getFilteredHistory();
      if (!list.length) {
        showToast('Belum ada data untuk dikirim ke Google Sheets.', 'warn');
        return;
      }
      const ordered = list.slice().sort(function (a, b) {
        return (a.created_at || '').localeCompare(b.created_at || '');
      });
      const btn = $('btnSyncAllSheets');
      btn.disabled = true;
      btn.textContent = 'Mengirim...';
      try {
        const res = await FKT.Sheets.syncBatch(ordered, state.settings);
        showToast(
          'Berhasil sync ke Google Sheets (' + res.inserted + ' baru, ' + res.updated + ' diperbarui).',
          'success'
        );
      } catch (err) {
        showToast('Gagal sync Google Sheets: ' + err.message, 'error');
      } finally {
        btn.disabled = false;
        btn.textContent = 'Sync ke Google Sheets';
      }
    });

    // Initial load
    refreshHistory();
  }

  document.addEventListener('DOMContentLoaded', init);
})(window);
