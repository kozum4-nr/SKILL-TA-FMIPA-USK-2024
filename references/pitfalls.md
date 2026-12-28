# Katalog pitfall dan solusi

Hanya catat masalah yang terbukti dari pengujian lokal atau sifat teknis yang dapat diverifikasi. Catatan ini bukan salinan pengalaman pribadi proyek lain.

## 1. Field Word belum diperbarui
- Gejala: daftar isi menampilkan placeholder atau nomor halaman lama.
- Penyebab: DOCX berisi field TOC/SEQ yang belum dievaluasi oleh Word.
- Solusi: jalankan `scripts/word_finalize.py` pada salinan atau update field di Word; ekspor ulang dan periksa PDF.
- Verifikasi: daftar isi dan nomor caption sesuai dokumen final.

## 2. Substitusi font
- Gejala: font aktual PDF bukan Times New Roman meskipun style DOCX sudah benar.
- Penyebab: renderer tidak memiliki font atau mengganti font.
- Solusi: gunakan instalasi TNR yang sah dan verifikasi span PDF melalui `scripts/verify_pdf.py`.
- Verifikasi: tidak ada font pengganti pada teks yang diperiksa.

## 3. Peringatan validator Chen untuk fontFamily
- Gejala: validator upstream melaporkan extra style key setelah adapter memaksa Times New Roman.
- Penyebab: katalog style upstream tidak mengenali `fontFamily` tambahan.
- Solusi: bedakan warning tersebut dari error model dan cek SVG/Draw.io serta bentuk relasi secara manual; jangan sembunyikan warning.
- Verifikasi: tidak ada error model, label terbaca dan kardinalitas benar. Pada pengujian terdahulu terdapat 58 warning, bukan 0 warning.

## 4. Dokumen asli tertimpa saat revisi
- Risiko: hilangnya track changes, field, gambar, atau riwayat dokumen.
- Pencegahan: audit read-only dan simpan output ke path baru. `edit-font` hanya mengubah atribut font pada salinan.
- Verifikasi: hash/isi file sumber tetap sama.

## 5. Indeks Word MCP Live berbeda
- Gejala: operasi format menyasar teks atau paragraf salah.
- Penyebab: pada pengujian Word MCP Live 1.6.22, indeks paragraf mulai 1 dan rentang karakter mulai 0.
- Solusi: ambil snapshot dan informasi dokumen sebelum perubahan; uji pada salinan.
- Verifikasi: bandingkan diff dan hasil Word COM setelah save.

## 6. Gambar dan caption terpisah halaman
- Risiko: caption berada di halaman berikutnya atau gambar melampaui margin.
- Pencegahan: gunakan keep-with-next pada paragraf gambar dan ukuran sesuai area teks; jangan menganggap atribut OOXML cukup sebagai bukti.
- Verifikasi: inspeksi PDF halaman per halaman.

## Menambah pitfall
Cantumkan tanggal, gejala, penyebab yang dibuktikan, langkah reproduksi, perbaikan, dan pengujian regresi. Tandai dugaan yang belum teruji sebagai [PERLU KONFIRMASI]. Jangan memasukkan proposal, identitas, atau data pribadi pengguna.
