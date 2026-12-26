# V4 — Bank laporan divisi tambahan (kandidat, belum deploy)
- Dasar: V3 produksi, commit 181c0c9485f19b01bf135987420a7dfd4c11945e.
- 39 definisi baru, 222 pertanyaan total bila produksi masih 183. Sebanyak 6 kelompok karena kompatibilitas Front Office & Konsultan.
- Manager Klinik: total revenue CG dan GP, planning besok, things to do today, suggest, other. Isi laporan gabungan satu kali per hari; revenue manajer tidak masuk KPI omzet kasir.
- Kasir: cabang memakai header laporan, total revenue dan pasien baru memakai KSR_OMZET dan KSR_PASIEN_BARU lama. Tambahan cash, transfer, Mandiri/BCA/BRI debit, QRIS, CC, nominal void, DP, komentar/suggest, pasien lama dan total. KSR_VOID lama merupakan jumlah transaksi. DP dan void tidak otomatis ditambahkan/dikurangkan dari omzet karena aturan pembukuan belum ditentukan.
- Konsultan: jumlah pasien, baru, lama, kontrol, complaint (jumlah), repeatable patient entries: kode urut, tindakan umum, skin goal umum, status anamnesis, status complaint, komentar operasional, kesan, masukan dokter. Tidak ada nama asli, kontak, diagnosis, nomor RM atau detail klinis. Entri detail hanya terlihat pelapor; atasan hanya jumlah. Legacy Front Office & Konsultan mendapat form kompatibel; jangan beri kedua divisi kepada akun yang sama kecuali benar-benar diperlukan. Pasien kontrol boleh merupakan pasien lama.
- Kebersihan: list pekerjaan, masukan, area/barang rusak, things to do, other.
- Barista: kopi terjual, things to do, planning besok, masukan pasien via BAR_KELUHAN lama.
- Semua pertanyaan lama tetap aktif; tidak ada perubahan akun, role access, link, atau laporan produksi.
- 20 tes lokal PASS, server/HTML script syntax PASS. Google Apps Script staging dan perangkat eksternal belum diuji V4.
## Rilis
1. Backup private production Sheet dan verifikasi runtime V3 cocok.
2. Uji staging terisolasi dengan data sintetis, semua role dan riwayat.
3. Setelah persetujuan rilis, deploy kandidat ke dua ID deployment lama sebelum menjalankan pasangV4_ dari editor lewat wrapper sementara target-guarded, bukan RPC web.
4. Pastikan 39 tambahan unik, idempotensi, akun dan laporan lama utuh. Hapus wrapper sementara dan verifikasi dua link.
5. Rollback: jangan delete riwayat; bila kembali V3, nonaktifkan pertanyaan V4 terlebih dahulu agar form V3 tidak memproses tipe entri baru. Restore backup belum diuji.
