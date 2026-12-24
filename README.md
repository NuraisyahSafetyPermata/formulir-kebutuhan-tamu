# Formulir Kebutuhan Tamu — AI Scanner & Rekap Excel

Aplikasi web lokal (tanpa instalasi Python/Node.js/server) untuk membaca foto/scan **Formulir Kebutuhan Tamu (`ZXI/FRM/HRG/23/02` — PT. Zhi Xing Indonesia)** secara otomatis menggunakan **Gemini AI Vision**, memverifikasi hasil bacaan, menyimpan riwayat di browser, dan mengekspornya ke file **Microsoft Excel (`.xlsx`)** yang rapi.

## Cara Menggunakan

1. **Buka Aplikasi**
   - Klik ganda file `index.html` untuk membukanya di **Google Chrome** atau **Microsoft Edge**.
2. **Atur Gemini API Key (Sekali Saja)**
   - Klik tombol **Atur API Key Gemini** di pojok kanan atas.
   - Dapatkan API Key gratis di `https://aistudio.google.com/apikey` → klik **Create API Key** → salin & tempel di aplikasi.
   - Klik **Test Koneksi** lalu **Simpan Pengaturan**.
3. **Upload & Scan Formulir**
   - Tarik & lepas (drag & drop) foto (**JPG, PNG, WebP**) atau file **PDF** formulir — bisa **banyak file sekaligus** (batch upload).
   - AI akan otomatis membaca teks ketikan, **kotak centang pulpen (Ya/Tidak & jenis konsumsi)**, **tulisan tangan di bagian Catatan**, serta **status Tanda Tangan (TTD)**.
4. **Cek Cepat & Simpan**
   - Bandingkan dokumen asli (sisi kiri, bisa di-zoom/putar) dengan form hasil bacaan (sisi kanan).
   - Klik **Simpan & Verifikasi** atau **Simpan Semua ke Rekap**.
5. **Export ke Excel (`.xlsx`)**
   - Klik tombol hijau **Export Excel** di pojok kanan atas (atau pilih baris tertentu di tab **Riwayat & Rekap Data**).
   - File `.xlsx` otomatis terunduh dengan format tabel rapi (header grup berwarna, border, freeze pane, auto-filter, dan lebar kolom otomatis).

## Fitur Tambahan

- **Muat Contoh Data**: Uji coba tampilan form & export Excel langsung tanpa perlu API Key terlebih dahulu.
- **Input Manual**: Input formulir secara manual bila diperlukan.
- **Riwayat Permanen + Pencarian**: Semua data tersimpan di IndexedDB browser dan dapat dicari atau diedit ulang kapan saja.
- **Backup & Restore (JSON)**: Unduh salinan database untuk arsip atau pindah komputer.
