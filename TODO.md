# TODO - Perbaikan Koneksi WhatsApp Baileys

- [x] Audit dependency dan versi package terkait WhatsApp (baileys, pino, qrcode-terminal)
- [x] Refactor `kirimWA.js`:
  - [x] Hilangkan ketergantungan `global.Browsers`
  - [x] Import `Browsers` langsung dari Baileys
  - [x] Perkuat handler `connection.update` untuk status code umum (401, 403, 428, 440, 500, 503, 515)
  - [x] Tambahkan retry terkontrol + backoff
  - [ ] Tambahkan timeout scan QR dan instruksi jelas
  - [ ] Pastikan alur exit code konsisten
- [ ] Sinkronkan entrypoint (`index.js`) agar tidak duplikasi logika
- [ ] Jalankan testing critical path:
  - [ ] Validasi baca Excel
  - [ ] Validasi QR tampil
  - [ ] Validasi status open
  - [ ] Validasi kirim minimal 1 pesan
- [ ] Jika critical path lolos, lanjut thorough testing (semua cabang yang punya nomor)
- [ ] Dokumentasikan langkah run final untuk report atasan
