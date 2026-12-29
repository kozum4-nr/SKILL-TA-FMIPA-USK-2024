# Profil utama: ta-proposal-tesis

**Sumber utama yang dipilih pengguna:** SIMATA FMIPA USK, `_PANDUAN TA-TESIS 2024_Final.pdf` (152 halaman). `template TA 2024.pdf` (12 halaman) merupakan contoh halaman awal yang diperiksa. Pedoman website FMIPA (154 halaman) hanya pembanding, bukan pengganti otomatis.

## Cakupan
- Proposal penelitian, laporan Tugas Akhir/Proyek Akhir, dan tesis sesuai jenjang dan ketentuan yang berlaku.
- Generator `scripts/report.py` menerima `report_kind=proposal` atau `final`; tesis bukan mode terpisah yang telah diuji end-to-end. Jangan klaim generator khusus tesis tersedia.
- Gunakan `config/fmipa-usk-2024.json` untuk A4, Times New Roman 12, spasi 1,5, margin kiri 3,5 cm dan kanan/atas/bawah 3 cm, footer 2 cm.
- Rujuk `references/institutional-rules.md` dan `references/citations.md` untuk detail, pengecualian dan validasi.
- **Jangan** menerapkan margin kanan 2,5 cm dari panduan KKP.
- Jika ada perbedaan ketentuan SIMATA vs website, tandai [PERLU KONFIRMASI] dan jangan memilih aturan administratif dari metadata PDF saja.

## Contoh
`python scripts/report.py create --input assets/example-report.json --output laporan.docx`
Audit: `python scripts/report.py audit --input laporan.docx` (default profil utama).
