PAKET VERCEL — SISTEM INFORMASI BUKU INDUK & PRESENSI SISWA SMAN 1 BANJAR

Isi paket:
- index.html: frontend asli dari ZIP yang dikirim, dengan bridge Vercel.
- Code.gs: backend asli ditambah endpoint JSON terautentikasi.
- api/guru.js: proxy Vercel ke Google Apps Script.

ARSITEKTUR
Vercel (frontend + API) -> Google Apps Script (backend) -> Google Spreadsheet aktif yang sudah terikat pada proyek Apps Script.

LANGKAH DEPLOY
1. Buka proyek Google Apps Script yang saat ini digunakan aplikasi dan TERKAIT dengan spreadsheet database sekolah.
2. Cadangkan kode lama. Ganti/masukkan isi Code.gs dari paket ini. Jangan jalankan initDatabase hanya untuk deploy.
3. Di Project Settings > Script Properties, tambahkan API_SHARED_SECRET dengan token acak panjang (minimal 32 karakter). Buat sendiri; jangan kirim token ke chat.
4. Deploy > New deployment > Web app. Execute as: Me. Set akses sesuai kebijakan akun sekolah; Vercel harus dapat mengakses URL /exec. Salin URL deployment.
5. Unggah isi folder paket ke repository GitHub, lalu import repository ke Vercel.
6. Di Vercel > Settings > Environment Variables, isi GAS_WEB_APP_URL dengan URL /exec tadi, dan API_SHARED_SECRET dengan token yang SAMA. Jangan beri tanda kutip.
7. Redeploy Vercel.
8. Uji: daftar tahun ajaran, tabel siswa, tambah/edit/hapus pada data uji, dashboard, kartu, scan QR, presensi, rekap, laporan, import/export.

PENTING
- Backend memakai SpreadsheetApp.getActiveSpreadsheet(); karena itu proyek Apps Script harus tetap terikat ke spreadsheet database yang benar. Paket ini tidak mengganti Spreadsheet ID.
- Jangan menghapus sheet, jangan jalankan initDatabase secara sembarang, dan jangan menjalankan hapusSheetAlumni. Fungsi initDatabase dalam kode lama juga memanggil hapusSheetAlumni yang dapat menghapus sheet DATABASE_SISWA_2025_2026.
- Import, hapus, presensi dan pengaturan adalah operasi tulis. Uji dahulu pada salinan/backup atau data uji.
- Shared secret melindungi endpoint GAS, tetapi tidak membatasi siapa yang dapat membuka situs Vercel publik. Jika hanya petugas sekolah boleh masuk, aktifkan Vercel Deployment Protection atau tambahkan autentikasi pengguna.
- Fitur kamera/QR memerlukan HTTPS dan izin kamera browser.
- Google Workspace sekolah mungkin membatasi akses Web App. Jika pilihan akses publik tidak tersedia, admin Workspace perlu menentukan mekanisme yang diizinkan.

CATATAN PEMERIKSAAN
Fitur backend yang dipanggil frontend dalam file ini telah dipetakan ke endpoint Vercel: getAvailableSheets, getSpreadsheetUrl, initDatabase, getDataSiswa, saveSiswa, deleteSiswa, importBatchData, getAllDataForExport, getDashboardStats, getKartuPelajarData, getPengaturan, simpanPengaturan, catatPresensi, getRekapPresensi, catatKetidakhadiran, alpaSemuaBelum, getMonitoringPresensi, getLaporanMonitoringRentang, getLaporanBulanan, getLaporanIndividu.
