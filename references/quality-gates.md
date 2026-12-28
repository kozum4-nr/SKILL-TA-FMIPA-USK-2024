# Quality gates: isi, struktur, dan tata letak

Status: [OBSERVASI] 2026-12-29. Pemeriksaan di sini merupakan *quality assurance*, bukan tambahan aturan resmi FMIPA.

## Pemeriksaan otomatis yang aman
- Input JSON: judul bab/subbab kosong, blok yang tidak berisi materi, caption kosong, tabel dengan jumlah kolom tidak konsisten, path gambar tidak ditemukan.
- DOCX: heading kosong, urutan heading yang meloncat, gambar inline tanpa indikasi caption pada paragraf berikutnya, tabel tanpa baris, dan kemungkinan rujukan silang yang tidak terjawab.
- Pengecualian: logo cover tidak memerlukan caption BAB. Gambar yang di-anchor, field Word, gambar dalam header/footer, atau caption yang dipisah oleh elemen khusus memerlukan peninjauan manual.
- Temuan yang tidak pasti harus berupa WARNING, bukan pelanggaran format yang diklaim pasti.
- Jangan menganggap semua paragraf satu kalimat sebagai kesalahan; daftar, caption, rumusan masalah, abstrak, dan teks pendek dapat sah.

## Pemeriksaan visual wajib
1. Perbarui TOC/SEQ dan pagination dengan Microsoft Word, kemudian ekspor PDF.
2. Periksa setiap halaman: font aktual, margin, judul, gambar/caption satu halaman, header tabel lanjutan, halaman kosong, nomor halaman.
3. Periksa kesesuaian daftar isi/ilustrasi dengan isi setelah field diperbarui.
4. Cek rujukan tabel/gambar dari teks, sitasi dengan daftar kepustakaan, dan ketepatan isi berdasarkan sumber.
5. Laporkan PASS/WARNING/NEEDS REVIEW secara terpisah; jangan menyatakan sempurna hanya karena skrip lulus.

## Perintah
```bash
python scripts/quality_audit.py --input assets/example-report.json
python scripts/quality_audit.py --input laporan.docx
```
Perintah read-only, menghasilkan JSON dan exit code 0 jika tidak ada error input; WARNING tidak memblokir otomatis. Audit PDF tetap melalui `scripts/verify_pdf.py` dan inspeksi visual.
