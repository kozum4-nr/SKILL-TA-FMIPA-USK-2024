# Profil dokumen tambahan (opsional)

Status: [OBSERVASI] 2026-12-29. Profil ini adalah panduan perencanaan, **bukan** klaim format resmi FMIPA USK untuk setiap mata kuliah atau instansi. Template/petunjuk dosen atau prodi harus dikonfirmasi sebelum menghasilkan naskah.

## Prinsip pemilihan
1. Identifikasi jenis dokumen, mata kuliah/instansi, pedoman yang diberikan, dan keluaran yang diminta.
2. Jangan menggunakan profil TA untuk laporan praktikum/magang/studi kasus tanpa konfirmasi.
3. Gunakan kerangka berikut sebagai titik awal yang dapat disesuaikan; jangan mengisi data kegiatan, temuan, atau referensi dengan asumsi.
4. Jika sumber belum tersedia, gunakan penanda [PERLU KONFIRMASI].
5. Generator `scripts/report.py` saat ini menerima `report_kind=proposal|final`. Profil di halaman ini belum menjadi mode generator terpisah; gunakan hanya sebagai acuan penyusunan isi sampai dukungan otomatis diuji.

## Laporan magang / kerja praktik
- Bagian awal: sampul, identitas, pengesahan bila disyaratkan, kata pengantar, daftar isi.
- Isi kandidat: pendahuluan; profil instansi; pelaksanaan kegiatan berdasarkan bukti/log; hasil dan pembahasan; kesimpulan dan saran.
- Lampiran opsional: kartu kendali, dokumentasi yang diizinkan, bukti kegiatan.
- Gate: cocokkan tanggal, durasi, pembimbing, nama instansi, dan rekap kegiatan dengan sumber asli. Jangan mengungkap data internal instansi tanpa izin.

## Laporan praktikum
- Ikuti format modul praktikum atau instruksi dosen lebih dahulu.
- Kerangka kandidat: tujuan, landasan teori yang relevan, alat/bahan atau lingkungan, langkah kerja, hasil pengamatan/output, pembahasan, kesimpulan, referensi bila digunakan.
- Gate: jangan membuat screenshot, hasil eksperimen, pengukuran, atau potongan kode yang tidak benar-benar dikerjakan.

## Laporan studi kasus
- Kerangka kandidat: konteks dan batas kasus, rumusan masalah, metode pengumpulan data, temuan berbasis bukti, analisis, alternatif solusi, kesimpulan.
- Gate: pisahkan fakta kasus dari interpretasi; anonimisasi data sensitif; jelaskan keterbatasan data.

## Verifikasi
Periksa persyaratan tugas masing-masing; jalankan pemeriksaan kualitas dokumen yang relevan. Ketentuan A4/TNR/margin TA hanya diwajibkan untuk profil lain jika instruksi yang berlaku menyatakannya.

## Profil terpisah (keputusan pengguna 2026-12-29)
- `ta-proposal-tesis`: **SIMATA FMIPA USK 2024** sebagai acuan utama. Baca `profiles-ta-proposal-tesis.md`.
- `magang-kkp`: **Panduan%20KKP.doc** bagian 5.1-5.3 sebagai sumber aturan; konfirmasi keberlakuan ke prodi. Baca `profiles-magang-kkp.md`. Laporan Baysarah hanya contoh belum tervalidasi.
- `praktikum`: referensi Jesenjuansa sebagai panduan tambahan, bukan aturan resmi. Profil TA dan KKP tidak boleh dicampur.
