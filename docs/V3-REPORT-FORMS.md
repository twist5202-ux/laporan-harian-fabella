# V3 — Form laporan per divisi (kandidat)
 
Status: kandidat terisolasi. **Jangan deploy langsung ke produksi.** Tidak ada perubahan pada Google Sheet, akun atau deployment yang sedang berjalan.

- Form tambahan Dokter, Terapis, Perawat/Suster, Customer Service, Koordinator dan Leader. Koordinator & Kepala Tim lama tetap tersedia; akun lama tidak dipindahkan otomatis.
- 51 definisi pertanyaan tambahan (termasuk jalur kompatibilitas Koordinator & Kepala Tim lama). Bank lama tetap tersimpan.
- Entri berulang sampai 30 per divisi/laporan. Gunakan nomor urut P-001, P-002, dst. Bukan nama, kontak, nomor RM atau ID pasien sebenarnya. Status anamnesis/skincare/lifestyle menunjuk catatan yang dibuat di sistem medis, tidak menyimpan rincian klinis; catatan bebas hanya untuk operasional. Jangan memasukkan identitas pasien di kolom lain. Validasi teks bukan perlindungan komprehensif terhadap data identitas.
- Rincian entri hanya ditampilkan ke pelapor. Dashboard atasan dan CSV menggunakan jumlah entri. Draf entri tidak disimpan di localStorage; refresh/logout dapat menghilangkan entri yang belum dikirim.
- Selisih = revenue - budget, dihitung server (nilai negatif diperbolehkan); hak akses baru Leader hanya laporan sendiri sampai kebijakan akses diperjelas. Koordinator tetap mengikuti lingkup yang tersedia.
- Google Review sementara berupa jumlah ulasan; status sementara Selesai/Dalam proses/Perlu tindak lanjut.
- ID kandidat tidak merombak pertanyaan lama; sebelum cutover admin dapat memilih pertanyaan legacy yang tidak lagi wajib/aktif sesuai kebutuhan. Jangan hapus pertanyaan lama.
 
## Uji lokal
Run `node tests/v3.cjs` from repository root. Tests use a mock database only. The Apps Script and embedded browser JavaScript also passed syntax checks. Browser and real Google Apps Script integration tests are still required.
 
## Gate instalasi
1. Bandingkan source runtime Apps Script dengan source commit dasar; jangan menimpa perubahan yang tidak tercatat.
2. Buat backup Sheet dan source terverifikasi; lakukan uji di Sheet salinan pribadi dengan kredensial uji terpisah.
3. Pada salinan, pasang kode kandidat. Jalankan fungsi manual `pasangV3_` dari editor; idempoten dan hanya menambahkan definisi bank + pilihan divisi.
4. Admin pilih divisi Koordinator/Leader secara eksplisit pada akun yang berwenang; jangan migrasi akun lama otomatis.
5. Uji setiap divisi pada browser desktop/HP (termasuk akses perangkat lain), submit, edit, kosong, akses antar role, pemeriksaan, ekspor, dan validasi riil. Verifikasi draft/refresh dan batas ukuran.
6. Hanya setelah lulus dan persetujuan pemilik, jalankan prosedur produksi. Jangan ubah pointer GitHub Pages atau hosting sebelum verifikasi.
