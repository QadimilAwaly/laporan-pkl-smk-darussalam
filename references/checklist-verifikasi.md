# Checklist Verifikasi Akhir Laporan PKL SMK Darussalam Martapura

Gunakan daftar periksa ini sebelum menyerahkan berkas `.docx` / `.pdf` kepada pengguna atau mencetak laporan:

## A. Spesifikasi Fisik, Margin & Indentasi
- [ ] Kertas **A4** (`21,0 × 29,7 cm`), margin **Atas 3 cm, Kiri 4 cm, Bawah 3 cm, Kanan 3 cm**.
- [ ] Seluruh font adalah **`Times New Roman`** tinta hitam (`#000000`) pada slot `ascii`, `hAnsi`, dan `cs`.
- [ ] Isi paragraf (`Normal`): **`12 pt`**, Reguler, *Justify*, spasi **`1,5`**, `before=0 pt`, `after=0 pt`, **inden awal `1,25 cm` (`709 dxa`)**.
- [ ] Daftar poin/nomor (`List Paragraph`): `12 pt`, Reguler, *Justify*, spasi `1,5`, `before=0 pt`, `after=0 pt`, penomoran otomatis (`w:numPr`) tanpa angka/bullet manual.
- [ ] Ucapan terima kasih Kata Pengantar: **tanpa angka nomor urut**, `hanging indent 1,25 cm` (`left=709, hanging=709`), titimangsa `Martapura, ...`.
- [ ] Daftar Pustaka: **format APA edisi ke-7**, alfabetis, spasi `1,15`, `hanging indent 1,25 cm` (`left=709, hanging=709`), judul cetak *miring*, dan URL tanpa tanda titik di akhir.
- [ ] Tidak terjadi lonjakan spasi OpenXML (`to_twips()` terpasang pada seluruh `w:spacing` / `w:ind`).

## B. Identitas, Pengesahan & Penomoran
- [ ] Identitas Cover & Pengesahan benar: **YAYASAN PONDOK PESANTREN DARUSSALAM MARTAPURA**, **SMK DARUSSALAM MARTAPURA**, **KABUPATEN BANJAR**, **KALIMANTAN SELATAN**, logo resmi `logo_smk_darussalam.png`, Kepala Sekolah **Drs. H. M. Yuseran Ya'cub**.
- [ ] Teks tersembunyi `COVER` (`Heading 1`, `3 pt`, `#FFFFFF`) terpasang di puncak halaman sampul.
- [ ] **Halaman Pengesahan** berupa tabel tanpa garis **`8 baris × 2 kolom`** dengan **`Mengesahkan:`** dan **`Mengetahui:`** digabung (*merged*) rata tengah melintang 2 kolom (urutan Jabatan → ruang tanda tangan → Nama).
- [ ] Judul Bab (`Heading 1`, `14 pt Bold`, ALL CAPS, Center, spasi `1,5`, `before/after 6 pt`).
- [ ] Sub-bab (`Heading 2`, `12 pt Bold`, Left, spasi `1,5`, `before 10 pt, after 0 pt`) tanpa awalan huruf manual; **restart `A., B., C.`** di setiap bab (`abstractNumId` terpisah per bab).
- [ ] Penomoran halaman tengah bawah: Bagian Awal `lowerRoman` (`i` disembunyikan di sampul, `ii, iii...`), Bagian Isi s.d. Akhir `decimal` mulai ulang `1` di `BAB I`.

## C. Tabel, Gambar, TOC & Daftar Otomatis
- [ ] Judul sub-bab ringkas (`3–5 kata`), caption tabel/gambar ringkas (`3–7 kata`).
- [ ] `Caption` **`12 pt` Reguler (tanpa bold/italic)**, spasi `1,15`, **`before=0 pt, after=0 pt`**, **`Justify`** di atas Tabel dan **`Center`** di bawah Gambar dengan field `SEQ`.
- [ ] Tabel konten memakai **`Table Grid`** polos tanpa *shading* abu-abu/warna latar; hari libur diisi `-`.
- [ ] Daftar Isi memakai Automatic TOC Word (`w:sdt`); Daftar Tabel & Daftar Gambar memakai `table of figures` (`styleId="TableofFigures"`) + tab stop kanan bertitik (`7938 dxa`) + 1 baris kosong antar-bab.
- [ ] **Alamat lengkap instansi/DU/DI** tercantum utuh pada Bab I dan Bab II (jalan/nomor/RT-RW, kelurahan/desa, kecamatan, kabupaten/kota, provinsi; jika belum lengkap, wajib diminta ke pengguna).
- [ ] **Materi Bab III** dilengkapi **gambar/skema/ilustrasi pendukung** (`Gambar 3.1`, `Gambar 3.2`, dst.) sesuai topik kejuruan.
- [ ] **Foto kegiatan Bab IV** wajib tersedia (`Gambar 4.1`, `Gambar 4.2`, dst.; jika belum ada, wajib diminta ke pengguna), asli, melewati `ImageOps.exif_transpose()` (tegak lurus), diacu dengan nomor gambar di teks, dan menjaga privasi pasien (KPR).
- [ ] Bagan struktur organisasi memakai vektor **SVG** (+ PNG fallback, tanpa `<filter>`), bukan diagram ASCII.

## D. Kebersihan Naskah & PDF
- [ ] Tidak ada *placeholder* `[...]`, titik-titik kosong `......`, catatan panduan, maupun istilah internal AI/OpenXML yang bocor ke naskah siswa/guru.
- [ ] Tidak ada *backtick* (`` ` ``) atau *asterisk* (`*`) mentah di hasil render PDF.
- [ ] Ukuran file `.docx` realistis (memuat gambar/logo), ekspor PDF via LibreOffice selesai tanpa halaman kosong atau *spillover* 1–3 baris.
