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

Skill bukan template resmi yang disertifikasi. Daftar isi/SEQ membutuhkan finalisasi Word; pengesahan, abstrak, dan caption harus dikonfirmasi dari data aktual. Integrasi Chen menggunakan upstream lokal, Stop Slop berupa review bahasa Indonesia, dan Word MCP Live menggunakan server terpisah. Integrasi tidak otomatis dipasang. PDF akhir menuntut font asli dan verifikasi visual.

## Pengujian lokal

```bash
python -m pip install pytest
python -m pytest -q
```

## Sumber dan privasi

Panduan FMIPA USK 2024 §5.2–5.3 dan template resmi Lampiran 7–17; audit pembanding tujuh proposal diploma yang masih direvisi dilakukan read-only. Dokumen pembanding beserta data mahasiswa tidak dimasukkan ke repo. Logo disalin dari template resmi untuk penggunaan akademik; hak atas logo tetap pada pemiliknya, bukan lisensi kode Skill. Lihat `references/institutional-rules.md` dan `references/integrations.md`.

## Fitur lanjutan
- Sitasi otomatis berbasis metadata: baca [aturan sitasi](references/citations.md). Contoh token: `[[cite:sumber1]]` dan `[[narr:sumber1]]`. Istilah asing di `foreign_terms` dan singkatan di `abbreviations`; jangan memakai sumber fiktif.
- Field daftar isi/pembuka, daftar tabel, gambar dan lampiran; dukungan gambar lokal dan daftar kepustakaan. Pengesahan masih harus diisi dari identitas dan tanda tangan sah.
- Audit dan perbaikan font pada salinan: `python scripts/report.py edit-font --input lama.docx --output revisi.docx`. Audit struktural dan visual tetap wajib.
- Finalisasi di Windows: `python scripts/word_finalize.py --input laporan.docx --docx final.docx --pdf final.pdf`, kemudian `python scripts/verify_pdf.py final.pdf` (PyMuPDF). Memerlukan pywin32 dan Microsoft Word yang sudah terpasang.
- [Integrasi lokal](references/integrations.md): adapter Chen, review Stop Slop bahasa Indonesia, konfigurasi Word MCP Live (tidak otomatis menginstal atau meluncurkan server).
- Pengujian tanpa pytest: `python tests/run_all.py`.

## Bukti pengujian

Lihat [catatan QA](references/qa.md) untuk hasil pengujian otomatis, Word Windows, Chen dan Word MCP Live. Baca [panduan sitasi](references/citations.md) untuk pengecualian format dan aturan dosen.

## Instalasi dan pembaruan di Hermes Agent (Windows)

Gunakan PowerShell. Pastikan terlebih dahulu bahwa Hermes versi Anda memakai direktori skill di bawah ini; lokasi dapat berbeda antarversi.

```powershell
$skills = Join-Path $env:LOCALAPPDATA 'hermes\skills\productivity'
New-Item -ItemType Directory -Force -Path $skills | Out-Null
git clone https://github.com/kozum4-nr/SKILL-TA-FMIPA-USK-2024.git (Join-Path $skills 'skill-ta-fmipa-usk-2024')
```

Minta agent membaca `SKILL.md` dan muat ulang daftar skill sesuai versi Hermes. Jika folder sudah ada, jangan clone ulang. Untuk memperbarui di perangkat lama atau perangkat baru:

```powershell
$repo = Join-Path $env:LOCALAPPDATA 'hermes\skills\productivity\skill-ta-fmipa-usk-2024'
Set-Location $repo
git status --short
git pull --ff-only origin main
```

Jika terdapat perubahan lokal, tinjau dan simpan terlebih dahulu; jangan reset paksa. Git clone tidak memasang dependensi Python, Microsoft Word, atau server MCP.

## Cara memperbarui isi skill

| Perubahan | Berkas |
|---|---|
| Instruksi agent | `SKILL.md` |
| Standar institusi | `references/institutional-rules.md` |
| Sitasi dan istilah asing | `references/citations.md` |
| Gaya bahasa | `references/writing.md` |
| Integrasi Chen, Stop Slop, Word MCP Live | `references/integrations.md` |
| Generator dan tes | `scripts/`, `tests/` |
| Contoh, logo dan konfigurasi | `assets/`, `config/` |
| Panduan pengguna | `README.md` |
| Catatan pengujian | `references/qa.md` |

1. Baca berkas sebelum mengubahnya, dan cocokkan aturan dengan pedoman resmi. Tandai asal keputusan sebagai `[PANDUAN]` (sertakan halaman), `[USER]` (sertakan tanggal), `[OBSERVASI]` (hasil uji), atau `[PERLU KONFIRMASI]` (belum diputuskan). Jangan mengadopsi preferensi pribadi repository lain sebagai aturan FMIPA.
2. Perbarui hanya berkas yang relevan. Jangan mengarang NIP, identitas, tanda tangan, DOI, referensi, atau data penelitian.
3. Jalankan tes, audit hasil DOCX/PDF dan periksa setiap halaman. Pertahankan Times New Roman, penulisan D1-D4, aturan BAB/halaman, serta ketentuan sitasi.
4. Periksa perubahan dan pastikan tidak ada data mahasiswa, proposal asli, token, API key, atau file rahasia yang ikut di-stage.
5. Commit dan push tanpa force, lalu cocokkan hash commit lokal dengan remote.

```powershell
python tests/run_all.py
git diff --check
git status --short
git diff --stat
# Sesuaikan daftar berkas dengan perubahan yang telah diperiksa.
git add README.md SKILL.md
git diff --cached --check
git diff --cached --stat
git commit -m 'docs: clarify skill installation and updates'
git push origin main
git rev-parse HEAD
git ls-remote origin refs/heads/main
```

Di perangkat lain jalankan `git pull --ff-only origin main`, lalu muat ulang skill. Jika tidak punya izin push, gunakan pull request.

## Checklist Validasi Akhir Dokumen

Sebelum dokumen dinyatakan siap diserahkan, lakukan pemeriksaan berikut:

- Pastikan format dokumen mengikuti Panduan Tugas Akhir FMIPA USK 2024 serta ketentuan program studi yang berlaku.
- Verifikasi konsistensi jenis huruf, ukuran, margin, spasi, heading, dan penomoran halaman.
- Pastikan tabel dan gambar memiliki nomor, judul atau caption, serta rujukan dalam teks sesuai ketentuan.
- Periksa kesesuaian daftar isi, daftar tabel, daftar gambar, dan daftar lampiran dengan isi dokumen.
- Pastikan seluruh sitasi memiliki pasangan dalam daftar kepustakaan dan tidak terdapat referensi fiktif.
- Perbarui field otomatis Microsoft Word sebelum menghasilkan PDF.
- Periksa hasil PDF secara visual untuk mendeteksi teks terpotong, gambar bergeser, halaman kosong, atau kesalahan tata letak.
- Pertahankan dokumen sumber dan simpan hasil revisi sebagai file terpisah.

**Ketentuan:** Bedakan aturan yang diwajibkan pedoman resmi dengan rekomendasi teknis untuk menjaga kualitas dokumen.

---

## Credits and Acknowledgments

SKILL-TA-FMIPA-USK-2024 dikembangkan sebagai proyek independen untuk membantu pembuatan, pemeriksaan, dan revisi dokumen akademik berdasarkan Panduan Tugas Akhir dan Tesis FMIPA Universitas Syiah Kuala 2024.

Pengembangan proyek ini memperoleh referensi dan dukungan konsep dari:

FMIPA Universitas Syiah Kuala — sumber pedoman akademik dan standar format dokumen.

db-erd-chen — xemiq — referensi dan integrasi pembuatan ERD menggunakan notasi Chen.

Stop Slop — Hardik Pandya — inspirasi pengembangan pemeriksaan kualitas penulisan.

Word MCP Live — ykarapazar — integrasi pengelolaan dokumen Microsoft Word melalui Model Context Protocol.

skill-laporan-usk — Jesenjuansa — referensi struktur dokumentasi, prosedur instalasi, serta mekanisme pembaruan dan pemeliharaan skill.

## Tiga pengembangan tambahan (hasil audit 2026-12-29)

1. **Profil dokumen non-TA (panduan, belum mode generator khusus):** [magang, praktikum, dan studi kasus](references/document-profiles.md). Instruksi dosen/prodi tetap utama; jangan otomatis memakai format TA untuk semua tugas.
2. **Quality audit read-only:** `python scripts/quality_audit.py --input input.json` atau `python scripts/quality_audit.py --input laporan.docx`. Periksa [cakupan dan batasannya](references/quality-gates.md). Warning heuristik memerlukan tinjauan manual, bukan bukti kesalahan pasti.
3. **Katalog pitfall terverifikasi:** [gejala, penyebab, perbaikan dan verifikasi](references/pitfalls.md). Tidak mengambil data pribadi atau catatan proyek milik penulis skill lain.

Pengembangan ini tidak mengubah format resmi proposal/laporan akhir dan tidak otomatis memasang dependensi baru.

## Profil TA dan KKP dipisahkan

**Fokus utama:** TA, proposal, tesis dengan pedoman SIMATA FMIPA USK 2024. Baca [profil TA](references/profiles-ta-proposal-tesis.md). Generator dan audit default tetap menggunakan konfigurasi TA (margin kanan 3 cm).

**Modul tambahan:** magang/KKP dengan sumber `Panduan%20KKP.doc`, bukan contoh Baysarah. Baca [profil KKP](references/profiles-magang-kkp.md). Audit read-only: `python scripts/report.py audit --input laporan-kkp.docx --profile magang-kkp` (margin kanan 2,5 cm, footer 1,5 cm). Generator KKP belum tersedia; sistem menolak `create --profile magang-kkp` sampai alur dokumen KKP benar-benar diuji.

Praktikum tetap panduan tambahan dari Jesenjuansa, bukan ketentuan resmi FMIPA. Tidak ada dokumen mahasiswa atau pedoman lengkap pihak ketiga yang disalin ke repository.
