/**
 * Gemini AI Vision API client for extracting structured data from
 * Formulir Kebutuhan Tamu (ZXI/FRM/HRG/23/02) images & PDFs.
 * Supports BOTH:
 *   - Google AI Studio API Keys ("AIza...") -> generativelanguage.googleapis.com
 *   - Vertex AI Express Mode API Keys ("AQ....") -> aiplatform.googleapis.com (via local proxy when opened with Jalankan_Aplikasi.bat)
 */
(function (global) {
  const FKT = (global.FKT = global.FKT || {});

  const EXTRACTION_PROMPT = [
    'Anda adalah asisten HRGA yang sangat teliti dalam membaca dokumen "FORMULIR KEBUTUHAN TAMU" (kode form ZXI/FRM/HRG/23/02, PT. Zhi Xing Indonesia / Ortholite).',
    'Tugas Anda: Ekstrak seluruh isi formulir dari gambar atau PDF yang diberikan ke dalam JSON terstruktur sesuai schema.',
    '',
    'ATURAN PENTING:',
    '1. Baca baik teks ketikan komputer MAUPUN tulisan tangan (pulpen) dengan sangat teliti.',
    '2. Untuk kotak centang (checkbox) "Ya" / "Tidak" pada bagian 1 (Penjemputan), 2 (Akomodasi), 3 (Transportasi Selama Kunjungan), dan 4 (Kebutuhan Makanan/Minuman):',
    '   - Periksa tanda centang (✓), silang (x), atau coretan pulpen di dalam/dekat kotak.',
    '   - Isi persis "Ya" jika kotak Ya dicentang, "Tidak" jika kotak Tidak dicentang, atau "" (kosong) jika tidak ada yang dicentang.',
    '3. Untuk "Jenis Makanan/Minuman" (bagian 4): masukkan semua opsi yang dicentang ke dalam array `makanan_jenis` dari pilihan: "Makan Siang", "Camilan", "Buah", "Coffee Break", "Lainnya". Jika "Lainnya" diisi teks, masukkan teksnya ke `makanan_lainnya`.',
    '4. Untuk "Masa Kunjungan" (contoh: "7-Jun s/d 10-Jun"), pisahkan tanggal awal ke `masa_kunjungan_mulai` dan tanggal akhir ke `masa_kunjungan_selesai`.',
    '5. Untuk bagian "5. Kebutuhan Lainnya (Jika ada)" / Catatan: baca tulisan tangan selengkap dan seakurat mungkin.',
    '6. Untuk kotak tanda tangan di bagian bawah (Prepared By, Acknowledge / Country Manager, Approved By HRGA Manager, Approved By Finance Director):',
    '   - Untuk `ttd_prepared_by`: tulis nama yang tertera diikuti status TTD, misal "Ali Ibrahim (Sudah TTD)" atau "Ali Ibrahim (Belum TTD)".',
    '   - Untuk `ttd_acknowledge`, `ttd_hrga_manager`, `ttd_finance_director`: isi "Sudah TTD" jika ada tanda tangan pulpen di kotaknya, atau "Belum TTD" jika kosong.',
    '7. Jika suatu kolom pada formulir kosong / tidak diisi, isi dengan string kosong "" (jangan mengarang data).',
    '8. Pada field `catatan_ai`: jika ada tulisan tangan yang agak buram, meragukan, atau foto miring/terpotong, tuliskan peringatan singkat dalam Bahasa Indonesia agar admin tahu kolom mana yang perlu dicek ulang. Jika semua terbaca jelas, kosongkan `catatan_ai`.',
  ].join('\n');

  const RESPONSE_SCHEMA = {
    type: 'OBJECT',
    properties: {
      nama_pemohon: { type: 'STRING' },
      departemen: { type: 'STRING' },
      divisi: { type: 'STRING' },
      tanggal_pengajuan: { type: 'STRING' },

      nama_tamu: { type: 'STRING' },
      nama_perusahaan: { type: 'STRING' },
      jumlah_tamu: { type: 'STRING' },
      tanggal_kedatangan: { type: 'STRING' },
      waktu_kedatangan: { type: 'STRING' },
      masa_kunjungan_mulai: { type: 'STRING' },
      masa_kunjungan_selesai: { type: 'STRING' },

      penjemputan_ya_tidak: { type: 'STRING' },
      penjemputan_waktu: { type: 'STRING' },
      penjemputan_lokasi: { type: 'STRING' },
      penjemputan_jenis_kendaraan: { type: 'STRING' },
      penjemputan_jumlah: { type: 'STRING' },

      akomodasi_ya_tidak: { type: 'STRING' },
      akomodasi_hotel: { type: 'STRING' },
      akomodasi_jumlah_kamar: { type: 'STRING' },
      akomodasi_checkin: { type: 'STRING' },
      akomodasi_checkout: { type: 'STRING' },
      akomodasi_catatan: { type: 'STRING' },

      transportasi_ya_tidak: { type: 'STRING' },
      transportasi_jenis_kendaraan: { type: 'STRING' },
      transportasi_jumlah: { type: 'STRING' },

      makanan_ya_tidak: { type: 'STRING' },
      makanan_jenis: {
        type: 'ARRAY',
        items: { type: 'STRING' },
      },
      makanan_lainnya: { type: 'STRING' },
      makanan_halal: { type: 'STRING' },

      kebutuhan_lainnya_catatan: { type: 'STRING' },

      ttd_prepared_by: { type: 'STRING' },
      ttd_acknowledge: { type: 'STRING' },
      ttd_hrga_manager: { type: 'STRING' },
      ttd_finance_director: { type: 'STRING' },

      catatan_ai: { type: 'STRING' },
    },
  };

  // Key baru AI Studio berawalan "AQ." (lama: "AIza"). Keduanya memakai endpoint generativelanguage.
  function isVertexKey() {
    return false;
  }

  function isLocalServerMode() {
    return global.location && (global.location.protocol === 'http:' || global.location.protocol === 'https:');
  }

  function buildEndpoint(apiKey, model) {
    const key = (apiKey || '').trim();
    const mdl = model || FKT.DEFAULT_MODEL;
    return (
      'https://generativelanguage.googleapis.com/v1beta/models/' +
      encodeURIComponent(mdl) +
      ':generateContent'
    );
  }

  async function postGenerateContent(apiKey, model, requestBody) {
    const targetUrl = buildEndpoint(apiKey, model);
    const vertex = isVertexKey(apiKey);

    // When running via Jalankan_Aplikasi.bat (http://localhost:8765), route through local proxy to avoid CORS on Vertex AI
    if (vertex && isLocalServerMode()) {
      const proxyRes = await fetch('/api/gemini-proxy', {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'X-Target-Url': targetUrl,
        },
        body: JSON.stringify(requestBody),
      });
      const proxyData = await proxyRes.json().catch(function () {
        return null;
      });
      return { ok: proxyRes.ok, status: proxyRes.status, statusText: proxyRes.statusText, data: proxyData };
    }

    try {
      const res = await fetch(targetUrl, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json', 'x-goog-api-key': (apiKey || '').trim() },
        body: JSON.stringify(requestBody),
      });
      const data = await res.json().catch(function () {
        return null;
      });
      return { ok: res.ok, status: res.status, statusText: res.statusText, data: data };
    } catch (err) {
      if (vertex && !isLocalServerMode()) {
        throw new Error(
          'API Key Anda diawali "AQ." (Vertex AI). Browser memblokir akses langsung dari file:// (CORS). ' +
            'Solusi: buka aplikasi dengan klik ganda file "Jalankan_Aplikasi.bat" di folder proyek, ATAU gunakan API Key Google AI Studio yang diawali "AIza..." dari aistudio.google.com/apikey.'
        );
      }
      throw err;
    }
  }

  function fileToDataUrl(file) {
    return new Promise(function (resolve, reject) {
      const reader = new FileReader();
      reader.onload = function () {
        resolve(reader.result);
      };
      reader.onerror = function () {
        reject(new Error('Gagal membaca file: ' + file.name));
      };
      reader.readAsDataURL(file);
    });
  }

  function processImageFile(file, maxDim, quality) {
    return new Promise(function (resolve, reject) {
      const url = URL.createObjectURL(file);
      const img = new Image();
      img.onload = function () {
        try {
          let w = img.naturalWidth;
          let h = img.naturalHeight;
          const scale = Math.min(1, maxDim / Math.max(w, h));
          w = Math.round(w * scale);
          h = Math.round(h * scale);

          const canvas = document.createElement('canvas');
          canvas.width = w;
          canvas.height = h;
          const ctx = canvas.getContext('2d');
          ctx.fillStyle = '#ffffff';
          ctx.fillRect(0, 0, w, h);
          ctx.drawImage(img, 0, 0, w, h);

          const dataUrl = canvas.toDataURL('image/jpeg', quality);
          URL.revokeObjectURL(url);
          resolve(dataUrl);
        } catch (err) {
          URL.revokeObjectURL(url);
          reject(err);
        }
      };
      img.onerror = function () {
        URL.revokeObjectURL(url);
        reject(new Error('Format gambar tidak dapat dibaca: ' + file.name));
      };
      img.src = url;
    });
  }

  async function prepareFilePayload(file) {
    const isPdf = file.type === 'application/pdf' || /\.pdf$/i.test(file.name);
    if (isPdf) {
      if (file.size > 19 * 1024 * 1024) {
        throw new Error('Ukuran file PDF melebihi 19 MB. Mohon kompres PDF terlebih dahulu.');
      }
      const dataUrl = await fileToDataUrl(file);
      const base64 = dataUrl.split(',')[1];
      return {
        mimeType: 'application/pdf',
        base64: base64,
        previewUrl: URL.createObjectURL(file),
        thumbnailDataUrl: '',
      };
    }

    const optimizedDataUrl = await processImageFile(file, 2048, 0.88);
    const thumbDataUrl = await processImageFile(file, 900, 0.72);
    return {
      mimeType: 'image/jpeg',
      base64: optimizedDataUrl.split(',')[1],
      previewUrl: optimizedDataUrl,
      thumbnailDataUrl: thumbDataUrl,
    };
  }

  function extractJsonFromText(text) {
    const cleaned = String(text || '').trim();
    try {
      return JSON.parse(cleaned);
    } catch (e) {
      const match = cleaned.match(/```(?:json)?\s*([\s\S]*?)```/i);
      if (match) {
        return JSON.parse(match[1].trim());
      }
      const start = cleaned.indexOf('{');
      const end = cleaned.lastIndexOf('}');
      if (start >= 0 && end > start) {
        return JSON.parse(cleaned.slice(start, end + 1));
      }
      throw new Error('Respons AI tidak berupa JSON yang valid.');
    }
  }

  function translateApiError(status, bodyJson, fallbackMsg, apiKey) {
    const apiMsg =
      (bodyJson && bodyJson.error && bodyJson.error.message) || fallbackMsg || 'Terjadi kesalahan API.';
    if (status === 400 && /API_KEY_INVALID|API key not valid/i.test(apiMsg)) {
      return 'API Key tidak valid. Pastikan salin lengkap tanpa spasi. Detail: ' + apiMsg;
    }
    if (status === 401 || status === 403) {
      return 'Akses ditolak (' + status + '). Pastikan API Key aktif dan punya izin Gemini/Vertex AI. Detail: ' + apiMsg;
    }
    if (status === 404) {
      const hint = isVertexKey(apiKey)
        ? 'Pastikan model tersedia di Vertex AI Express Mode.'
        : 'Coba ganti pilihan model di Pengaturan API.';
      return 'Model tidak ditemukan (404). ' + hint + ' Detail: ' + apiMsg;
    }
    if (status === 429) {
      return 'Batas kuota / kecepatan API sementara tercapai (429). Tunggu beberapa detik lalu coba lagi.';
    }
    return 'Error Gemini API (' + status + '): ' + apiMsg;
  }

  function sleep(ms) {
    return new Promise(function (r) {
      setTimeout(r, ms);
    });
  }

  FKT.Gemini = {
    // Ambil daftar model yang benar-benar tersedia untuk API key ini
    listModels: async function (apiKey) {
      const res = await fetch('https://generativelanguage.googleapis.com/v1beta/models?pageSize=100', {
        headers: { 'x-goog-api-key': (apiKey || '').trim() },
      });
      const data = await res.json().catch(function () {
        return null;
      });
      if (!res.ok) throw new Error(translateApiError(res.status, data, res.statusText, apiKey));
      return (data.models || [])
        .filter(function (m) {
          return (
            /^models\/gemini-/.test(m.name) &&
            (m.supportedGenerationMethods || []).indexOf('generateContent') >= 0 &&
            !/(tts|image|embedding|live|audio|robotics|computer-use)/i.test(m.name)
          );
        })
        .map(function (m) {
          return m.name.replace('models/', '');
        });
    },

    isVertexKey: isVertexKey,
    prepareFilePayload: prepareFilePayload,

    testConnection: async function (apiKey, model) {
      const key = (apiKey || '').trim();
      const mdl = model || FKT.DEFAULT_MODEL;
      if (!key) throw new Error('API Key belum diisi.');

      const result = await postGenerateContent(key, mdl, {
        contents: [{ role: 'user', parts: [{ text: 'Balas hanya dengan kata: OK' }] }],
        generationConfig: { maxOutputTokens: 16, temperature: 0 },
      });

      if (!result.ok) {
        throw new Error(translateApiError(result.status, result.data, result.statusText, key));
      }
      return {
        provider: 'Google AI Studio',
      };
    },

    extractForm: async function (payload, settings) {
      const apiKey = (settings && settings.apiKey ? settings.apiKey : '').trim();
      const model = (settings && settings.model) || FKT.DEFAULT_MODEL;

      if (!apiKey) {
        throw new Error('API Key Gemini belum diatur. Klik tombol "Pengaturan API" di kanan atas untuk memasukkan API Key.');
      }

      // Use camelCase inlineData + mimeType (accepted by BOTH AI Studio and Vertex AI!)
      const requestBody = {
        contents: [
          {
            role: 'user',
            parts: [
              { text: EXTRACTION_PROMPT },
              {
                inlineData: {
                  mimeType: payload.mimeType,
                  data: payload.base64,
                },
              },
            ],
          },
        ],
        generationConfig: {
          temperature: 0.1,
          responseMimeType: 'application/json',
          responseSchema: RESPONSE_SCHEMA,
        },
      };

      let lastErr = null;
      for (let attempt = 0; attempt < 3; attempt++) {
        try {
          const result = await postGenerateContent(apiKey, model, requestBody);

          if (result.status === 429 && attempt < 2) {
            await sleep(2500 * (attempt + 1));
            continue;
          }

          if (!result.ok) {
            throw new Error(translateApiError(result.status, result.data, result.statusText, apiKey));
          }

          const data = result.data;
          const candidate = data && data.candidates && data.candidates[0];
          const parts = candidate && candidate.content && candidate.content.parts;
          const text = parts
            ? parts
                .map(function (p) {
                  return p.text || '';
                })
                .join('')
            : '';

          if (!text) {
            throw new Error('AI tidak mengembalikan hasil pembacaan. Coba unggah foto yang lebih terang/jelas.');
          }

          return extractJsonFromText(text);
        } catch (err) {
          lastErr = err;
          if (attempt < 2 && /Failed to fetch|NetworkError/i.test(String(err.message || '')) && !isVertexKey(apiKey)) {
            await sleep(1500);
            continue;
          }
          break;
        }
      }

      throw lastErr || new Error('Gagal menghubungi Gemini API.');
    },
  };
})(window);
