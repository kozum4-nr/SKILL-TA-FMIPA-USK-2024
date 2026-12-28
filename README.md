# SKILL TA-FMIPA-USK-2024

Skill untuk membantu AI agent membuat, mengaudit, dan merevisi laporan akademik Microsoft Word berdasarkan Panduan Tugas Akhir dan Tesis FMIPA Universitas Syiah Kuala 2024. Mendukung profil proposal proyek akhir dan laporan akhir dengan hasil DOCX yang dapat diedit serta alur ekspor PDF.

## Standar format

| Bagian | Format |
|---|---|
| Font | Times New Roman di seluruh teks, termasuk tabel, heading, caption dan nomor halaman |
| Kertas | A4 |
| Margin | Kiri 3,5 cm; atas, kanan, bawah 3 cm |
| Isi | 12 pt, 1,5 spasi, justify, inden awal 1,25 cm |
| BAB | Romawi (BAB I, BAB II), 14 pt, tebal, kapital |
| Subbab | 1.1, 1.2; 12 pt, tebal, kapital |
| Subsubbab | 1.1.1, 1.1.2; 12 pt, tebal, sentence case |
| Nama prodi diploma | D1, D2, D3, D4; misalnya Program Studi D3 Manajemen Informatika |
| Nomor halaman | Pembuka Romawi kecil, tengah bawah; isi Arab, kanan bawah; footer 2 cm |
| Cover | Logo USK hitam dari template resmi, rasio asli |

Nama jenjang diploma dengan angka Arab adalah keputusan pengguna, bukan perubahan penomoran BAB atau halaman. Pedoman resmi mengungguli contoh proposal yang masih direvisi.

## Mulai menggunakan

1. Unduh repository ini melalui GitHub (**Code → Download ZIP**) atau clone ke folder pilihan.
2. Untuk AI agent yang mendukung Agent Skills, tempatkan folder ini sesuai mekanisme instalasi agent, lalu minta agent membaca `SKILL.md`. Tidak perlu menjalankan kode dari repository lain.
3. Untuk penggunaan CLI, pastikan Python 3.10+ dan Times New Roman tersedia secara sah di perangkat. Instal dependensi secara sadar:

```bash
python -m pip install python-docx lxml
```

4. Salin `assets/example-report.json` menjadi `input.json`. Isi judul, nama, NPM, jenjang (`diploma`, `sarjana`, `magister`), program studi, departemen, fakultas, tahun, materi BAB dan tabel. Ganti semua contoh, jangan mengarang isi.

```bash
python scripts/report.py create --input input.json --output laporan.docx
python scripts/report.py audit --input laporan.docx
```

5. Buka `laporan.docx` di Microsoft Word, perbarui field (Ctrl+A lalu F9; periksa header/footer dan daftar isi secara terpisah), cek layout, simpan, lalu ekspor PDF. Alternatif jika LibreOffice dan font asli tersedia:

```bash
python scripts/report.py render --input laporan.docx --output laporan.pdf
```

6. Periksa PDF setiap halaman. Font yang diganti, nomor yang salah, field belum diperbarui, tabel terpotong, atau logo rusak adalah alasan untuk memperbaiki dokumen sebelum menyerahkan.

## Audit laporan yang sudah ada

```bash
python scripts/report.py audit --input proposal.docx
```

Perintah ini tidak mengubah file. Audit melaporkan margin, format section, heading, tabel dan rFonts yang tidak sesuai atau menggunakan theme. Perbaikan dilakukan pada salinan dengan Word/OOXML sesuai `SKILL.md`, bukan merekonstruksi dokumen asli. Pemeriksaan XML tidak menggantikan audit visual PDF.

## Struktur repository

- `SKILL.md` — instruksi utama AI agent.
- `agents/openai.yaml` — nama tampilan Skill.
- `config/` — profil institusi FMIPA USK 2024.
- `assets/` — contoh JSON dan logo USK hitam.
- `scripts/report.py` — generator, audit read-only, dan ekspor.
- `references/` — sumber aturan, batas integrasi, dan panduan bahasa.
- `tests/` — pengujian struktur DOCX.

## Status dan batasan

Generator awal bukan template resmi yang disertifikasi. Daftar isi/SEQ perlu pembaruan field; caption panjang, pengesahan rinci, daftar tabel/gambar dan gambar/ERD memerlukan pemeriksaan atau pekerjaan tambahan. Word MCP Live, Chen ERD, dan Stop Slop adalah referensi opsional, belum dibundel atau dipasang. Tidak ada klaim bahwa dokumen contoh sudah disetujui institusi. PDF akhir menuntut font asli dan verifikasi renderer.

## Pengujian lokal

```bash
python -m pip install pytest
python -m pytest -q
```

## Sumber dan privasi

Panduan FMIPA USK 2024 §5.2–5.3 dan template resmi Lampiran 7–17; audit pembanding tujuh proposal diploma yang masih direvisi dilakukan read-only. Dokumen pembanding beserta data mahasiswa tidak dimasukkan ke repo. Logo disalin dari template resmi untuk penggunaan akademik; hak atas logo tetap pada pemiliknya, bukan lisensi kode Skill. Lihat `references/institutional-rules.md` dan `references/integrations.md`.
