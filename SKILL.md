---
name: skill-ta-fmipa-usk-2024
description: Membuat, mengaudit, memformat, dan menyiapkan laporan Word akademik DOCX/PDF sesuai Panduan TA FMIPA Universitas Syiah Kuala 2024, termasuk proposal proyek akhir diploma dan laporan akhir. Gunakan untuk cover dengan logo USK, penamaan prodi D1–D4, Times New Roman, penomoran halaman, BAB, subbab, subsubbab, tabel, caption, daftar isi, gambar dan revisi dokumen.
---
# SKILL TA-FMIPA-USK-2024

1. Tetapkan jenis dokumen, jenjang, identitas, sumber dan ruang lingkup. Baca `references/institutional-rules.md`. Pedoman resmi mengungguli contoh proposal yang masih direvisi; jangan mengarang identitas, data atau referensi.
2. Terapkan Times New Roman pada seluruh teks dokumen termasuk cover, heading, daftar isi, footer, tabel, caption dan label diagram yang dibuat. Periksa PDF agar font tidak diganti oleh renderer. Jangan mengubah materi gambar yang sudah diberikan tanpa persetujuan.
3. Tulis program diploma dengan angka Arab: D1, D2, D3, D4 (contoh: Program Studi D3 Manajemen Informatika). Jangan gunakan D-III atau Diploma III. BAB tetap Romawi, subbab memakai angka Arab dan format halaman mengikuti pedoman. Logo hitam USK tersedia di `assets/logo-usk.png`; jangan menggambar ulang atau mendistorsi.
4. Buat laporan dengan JSON sesuai `assets/example-report.json`: `python scripts/report.py create --input input.json --output laporan.docx`. Gunakan field asli Word dan semantic heading; perbarui field di Microsoft Word sebelum ekspor. Isi halaman pengesahan dari data aktual, jangan meniru tanda tangan.
5. Audit DOCX lama dengan `python scripts/report.py audit --input laporan.docx` (read-only). Untuk revisi, buat salinan terpisah, audit elemen kompleks, lakukan perubahan terarah memakai editor Word/OOXML; gunakan edit-font hanya untuk normalisasi font, bukan revisi format menyeluruh. Pertahankan teks, gambar, tabel, sitasi, revisi dan field asli. Beri laporan perubahan.
6. Gunakan `python scripts/report.py render --input laporan.docx --output laporan.pdf` jika LibreOffice dan Times New Roman benar-benar tersedia; Word adalah pilihan utama untuk refresh field. Periksa visual semua halaman: nomor halaman, daftar isi, tabel terpotong, caption, margin, dan font PDF. Jangan nyatakan final jika render atau validasi gagal.
7. Baca `references/integrations.md` untuk Chen ERD dan Word MCP Live; gunakan hanya integrasi yang sudah dipasang dan diverifikasi. Baca `references/writing.md` untuk kualitas prosa akademik.
8. Berikan DOCX, PDF dan hasil audit. Jangan mempublikasikan proposal mahasiswa, data pribadi, pedoman PDF lengkap atau secret. Tidak ada unduhan otomatis, telemetri atau eksekusi remote dalam generator.

## Batas otomatisasi
Generator mendukung cover, halaman awal/pengesahan generik, penomoran native, tabel, gambar lokal, daftar isi dan daftar objek berbasis field. Isi pengesahan, caption, dan ERD harus dikonfirmasi, diperbarui dan diverifikasi visual. Jangan menganggap template demonstrasi sebagai laporan siap seminar.

## Alur lanjutan
- Baca `references/citations.md` sebelum menyusun sitasi; kumpulkan metadata asli dan tandai istilah asing untuk italic. Jangan menebak sumber.
- `report.py edit-font` bekerja pada salinan baru, hanya normalisasi atribut font OOXML; struktur kompleks perlu Word MCP Live/manual. Dilarang mengubah isi secara diam-diam.
- `scripts/integrations.py` menyediakan adapter Chen, review bahasa, dan konfigurasi Word MCP lokal yang opt-in. Periksa ketersediaan dan audit dependensi; jangan menjalankan instalasi otomatis. Baca `references/integrations.md`.
- Gunakan Word COM `scripts/word_finalize.py` untuk memperbarui fields, pagination dan ekspor salinan. Jalankan `scripts/verify_pdf.py` dan review visual setiap halaman. Jangan nyatakan rilis final jika pengujian gagal atau integrasi nyata belum diverifikasi.

## Profil, quality gates, dan troubleshooting
- Untuk laporan magang, praktikum, atau studi kasus, baca `references/document-profiles.md` sebelum menentukan kerangka. Ini profil panduan, bukan mode generator baru atau aturan wajib TA.
- Jalankan audit read-only `python scripts/quality_audit.py --input <input.json|laporan.docx>`; baca `references/quality-gates.md` dan tindak lanjuti WARNING secara manual. Jangan mengklaim pemeriksaan heuristik sebagai verifikasi visual.
- Jika field, font, caption, Chen, atau Word MCP bermasalah, baca `references/pitfalls.md` untuk gejala, solusi, dan bukti pengujian.

## Profil resmi yang dipisahkan (keputusan pengguna 2026-12-29)

- **Utama: `ta-proposal-tesis`**. Gunakan `references/profiles-ta-proposal-tesis.md`, SIMATA FMIPA USK 2024, dan `config/fmipa-usk-2024.json`. Generator `create` menggunakan profil ini; jangan terapkan format KKP.
- **Tambahan: `magang-kkp`**. Gunakan `references/profiles-magang-kkp.md` dan `config/magang-kkp.json`. Sumber aturan: Panduan%20KKP.doc bagian 5.1-5.3. Contoh Baysarah belum tervalidasi dan tidak menjadi aturan. Mode ini saat ini mendukung audit margin melalui `python scripts/report.py audit --input laporan-kkp.docx --profile magang-kkp`, **belum** generator otomatis KKP.
- Praktikum mengikuti `references/document-profiles.md` sebagai panduan nonresmi berdasarkan Jesenjuansa. Jangan memaksakan format TA atau KKP untuk praktikum.
- Pilih profil secara eksplisit sebelum audit/generasi. `python scripts/report.py audit --input laporan-ta.docx --profile ta-proposal-tesis`. Default tetap TA untuk kompatibilitas. Tidak ada pengubahan file sumber secara otomatis.
