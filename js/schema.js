/**
 * Schema & field definitions for Formulir Kebutuhan Tamu (ZXI/FRM/HRG/23/02)
 * PT. Zhi Xing Indonesia (Ortholite)
 */
(function (global) {
  const FKT = (global.FKT = global.FKT || {});

  FKT.FOOD_OPTIONS = ['Makan Siang', 'Camilan', 'Buah', 'Coffee Break', 'Lainnya'];

  FKT.DEFAULT_MODEL = 'gemini-3.5-flash-lite';

  FKT.AVAILABLE_MODELS = [
    { id: 'gemini-3.5-flash-lite', label: 'gemini-3.5-flash-lite (Disarankan)' },
    { id: 'gemini-3.5-flash', label: 'gemini-3.5-flash' },
  ];

  FKT.createEmptyRecord = function (overrides) {
    const now = new Date().toISOString();
    return Object.assign(
      {
        id: 'fkt_' + Date.now() + '_' + Math.random().toString(36).slice(2, 8),
        source_filename: '',
        status: 'Perlu Cek', // 'Perlu Cek' | 'Terverifikasi'
        created_at: now,
        updated_at: now,
        thumbnail_data_url: '',
        source_mime: '',
        catatan_ai: '',

        // Identitas Pemohon
        nama_pemohon: '',
        departemen: '',
        divisi: '',
        tanggal_pengajuan: '',

        // Identitas Tamu
        nama_tamu: '',
        nama_perusahaan: '',
        jumlah_tamu: '',
        tanggal_kedatangan: '',
        waktu_kedatangan: '',
        masa_kunjungan_mulai: '',
        masa_kunjungan_selesai: '',

        // 1. Penjemputan di Bandara/Stasiun
        penjemputan_ya_tidak: '',
        penjemputan_waktu: '',
        penjemputan_lokasi: '',
        penjemputan_jenis_kendaraan: '',
        penjemputan_jumlah: '',

        // 2. Akomodasi
        akomodasi_ya_tidak: '',
        akomodasi_hotel: '',
        akomodasi_jumlah_kamar: '',
        akomodasi_checkin: '',
        akomodasi_checkout: '',
        akomodasi_catatan: '',

        // 3. Transportasi Selama Kunjungan
        transportasi_ya_tidak: '',
        transportasi_jenis_kendaraan: '',
        transportasi_jumlah: '',

        // 4. Kebutuhan Makanan/Minuman
        makanan_ya_tidak: '',
        makanan_jenis: [],
        makanan_lainnya: '',
        makanan_halal: '',

        // 5. Kebutuhan Lainnya
        kebutuhan_lainnya_catatan: '',

        // Approval / Tanda Tangan
        ttd_prepared_by: '',
        ttd_acknowledge: '',
        ttd_hrga_manager: '',
        ttd_finance_director: '',
      },
      overrides || {}
    );
  };

  FKT.normalizeRecord = function (raw, base) {
    const rec = FKT.createEmptyRecord(base || {});
    if (!raw || typeof raw !== 'object') return rec;

    const strFields = [
      'nama_pemohon',
      'departemen',
      'divisi',
      'tanggal_pengajuan',
      'nama_tamu',
      'nama_perusahaan',
      'jumlah_tamu',
      'tanggal_kedatangan',
      'waktu_kedatangan',
      'masa_kunjungan_mulai',
      'masa_kunjungan_selesai',
      'penjemputan_ya_tidak',
      'penjemputan_waktu',
      'penjemputan_lokasi',
      'penjemputan_jenis_kendaraan',
      'penjemputan_jumlah',
      'akomodasi_ya_tidak',
      'akomodasi_hotel',
      'akomodasi_jumlah_kamar',
      'akomodasi_checkin',
      'akomodasi_checkout',
      'akomodasi_catatan',
      'transportasi_ya_tidak',
      'transportasi_jenis_kendaraan',
      'transportasi_jumlah',
      'makanan_ya_tidak',
      'makanan_lainnya',
      'makanan_halal',
      'kebutuhan_lainnya_catatan',
      'ttd_prepared_by',
      'ttd_acknowledge',
      'ttd_hrga_manager',
      'ttd_finance_director',
      'catatan_ai',
    ];

    strFields.forEach(function (k) {
      if (raw[k] !== undefined && raw[k] !== null) {
        rec[k] = String(raw[k]).trim();
      }
    });

    // Normalize Ya / Tidak fields
    ['penjemputan_ya_tidak', 'akomodasi_ya_tidak', 'transportasi_ya_tidak', 'makanan_ya_tidak'].forEach(function (k) {
      const v = rec[k].toLowerCase();
      if (v === 'ya' || v === 'yes' || v === 'true') rec[k] = 'Ya';
      else if (v === 'tidak' || v === 'no' || v === 'false') rec[k] = 'Tidak';
      else if (!v || v === '-' || v === 'null') rec[k] = '';
    });

    // Normalize makanan_jenis array
    if (Array.isArray(raw.makanan_jenis)) {
      rec.makanan_jenis = raw.makanan_jenis
        .map(function (x) {
          return String(x || '').trim();
        })
        .filter(Boolean);
    } else if (typeof raw.makanan_jenis === 'string' && raw.makanan_jenis.trim()) {
      rec.makanan_jenis = raw.makanan_jenis
        .split(/[,;]+/)
        .map(function (x) {
          return x.trim();
        })
        .filter(Boolean);
    } else {
      rec.makanan_jenis = [];
    }

    // Preserve metadata if provided in raw
    if (raw.id) rec.id = raw.id;
    if (raw.source_filename) rec.source_filename = raw.source_filename;
    if (raw.status === 'Terverifikasi' || raw.status === 'Perlu Cek') rec.status = raw.status;
    if (raw.created_at) rec.created_at = raw.created_at;
    if (raw.updated_at) rec.updated_at = raw.updated_at;
    if (raw.thumbnail_data_url) rec.thumbnail_data_url = raw.thumbnail_data_url;
    if (raw.source_mime) rec.source_mime = raw.source_mime;

    return rec;
  };

  /**
   * Sample record matching the user's real form example so they can test immediately.
   */
  FKT.createSampleRecord = function () {
    return FKT.createEmptyRecord({
      source_filename: 'Contoh_Form_Raluca_Petrovski.jpg',
      status: 'Terverifikasi',
      catatan_ai: 'Data contoh dari formulir Raluca Petrovski (Coats). Bagian 5 bertuliskan tangan.',
      nama_pemohon: 'Ali Ibrahim M',
      departemen: 'PA',
      divisi: 'PA',
      tanggal_pengajuan: '4 Juni 2026',
      nama_tamu: 'Raluca Petrovski',
      nama_perusahaan: 'Coats',
      jumlah_tamu: '1',
      tanggal_kedatangan: '7 Juni 2026',
      waktu_kedatangan: '08:25',
      masa_kunjungan_mulai: '7-Jun',
      masa_kunjungan_selesai: '10-Jun',
      penjemputan_ya_tidak: 'Ya',
      penjemputan_waktu: '12:00',
      penjemputan_lokasi: 'T3',
      penjemputan_jenis_kendaraan: 'Mobil',
      penjemputan_jumlah: '',
      akomodasi_ya_tidak: 'Ya',
      akomodasi_hotel: '',
      akomodasi_jumlah_kamar: '',
      akomodasi_checkin: '',
      akomodasi_checkout: '',
      akomodasi_catatan: '',
      transportasi_ya_tidak: 'Ya',
      transportasi_jenis_kendaraan: 'Mobil',
      transportasi_jumlah: '',
      makanan_ya_tidak: 'Ya',
      makanan_jenis: ['Makan Siang'],
      makanan_lainnya: '',
      makanan_halal: '',
      kebutuhan_lainnya_catatan: 'Sekitar total 8 orang Coats + 10 OID Manager level yang ikut Meeting & Factory',
      ttd_prepared_by: 'Ali Ibrahim (Sudah TTD)',
      ttd_acknowledge: 'Sudah TTD',
      ttd_hrga_manager: 'Sudah TTD',
      ttd_finance_director: 'Sudah TTD',
    });
  };
})(window);
