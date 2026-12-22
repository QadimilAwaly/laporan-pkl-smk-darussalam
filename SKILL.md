---
name: laporan-pkl-smk-darussalam
description: >-
  Standar resmi dan alur kerja end-to-end penyusunan Laporan Praktik Kerja Lapangan (PKL)
  SMK Darussalam Martapura (TP, DKV, TSM, TKR, KPR) beserta Juknis dan otomasi python-docx.
  Gunakan skill ini saat menyusun, merevisi, memformat, atau mengompilasi laporan PKL/magang,
  template, maupun juknis untuk SMK Darussalam Martapura (kertas A4 margin 3-4-3-3, Times New Roman
  tinta hitam, penomoran sub-bab A., B., C. restart per bab, indentasi baku, Halaman Pengesahan
  8x2 dengan Mengesahkan/Mengetahui merge rata tengah, Table Grid polos, Automatic TOC w:sdt,
  Caption SEQ + TableofFigures, dan ekspor/verifikasi PDF).
---

# Laporan PKL SMK Darussalam Martapura (`/laporan-pkl-smk-darussalam`)

Skill ini menjadi rujukan tunggal penyusunan **Laporan Praktik Kerja Lapangan (PKL)** dan dokumen pedoman PKL resmi untuk **SMK Darussalam Martapura** (**Yayasan Pondok Pesantren Darussalam Martapura**). Seluruh tata letak, indentasi, penomoran, dan komponen pengesahan mengikuti **Juknis Resmi TA 2026/2027** yang tersedia di repositori proyek.

> **Penting — Batas Konteks:** Istilah teknis Word/OpenXML (`w:sdt`, `w:numPr`, `to_twips`, `python-docx`, dll.) hanya digunakan agen saat menulis skrip/XML. **Jangan pernah** menuliskan istilah teknis tersebut ke dalam isi laporan atau dokumen Juknis yang dibaca siswa dan guru.

---

## 1. Identitas Resmi Sekolah & Kurikulum

| Komponen | Nilai Baku |
|:---|:---|
| **Satuan Pendidikan** | **SMK Darussalam Martapura** *(SMKS Darussalam Martapura)* |
| **Yayasan Naungan** | **Yayasan Pondok Pesantren Darussalam Martapura** |
| **NPSN** | `30300243` |
| **Alamat Sekolah** | Jl. Tanjung Rema, Kel. Tanjung Rema, Kec. Martapura, Kab. Banjar, Kalimantan Selatan |
| **Kepala Sekolah** | **Drs. H. M. Yuseran Ya'cub** |
| **Logo Resmi** | [`./resources/logo_smk_darussalam.png`](./resources/logo_smk_darussalam.png) *(resolusi tinggi 900×900 RGBA)* |
| **5 Konsentrasi Keahlian** | **TP** (Teknik Pemesinan), **DKV** (Desain Komunikasi Visual), **TSM** (Teknik Sepeda Motor), **TKR** (Teknik Kendaraan Ringan), **KPR** (Asisten Keperawatan) |

**5 Tujuan Pembelajaran (TP) PKL Fase F** (wajib selaras pada Tujuan Bab I dan refleksi Bab IV–V):
1. **TP 1 (Disiplin & Etika Kerja)** — kedisiplinan, etika kerja, tanggung jawab, budaya kerja profesional.
2. **TP 2 (Komunikasi & Kerja Sama)** — komunikasi santun dan efektif serta kerja sama tim.
3. **TP 3 (Kompetensi Teknis, SOP & K3/PPI)** — pelaksanaan tugas teknis sesuai SOP dan K3/PPI.
4. **TP 4 (Peralatan & Teknologi Kerja)** — pengoperasian peralatan dan adaptasi teknologi/metode kerja.
5. **TP 5 (Proses Bisnis & Peluang Usaha)** — pemahaman alur kerja DU/DI dan peluang karier/wirausaha.

---

## 2. Spesifikasi Fisik, Margin, Tipografi & Indentasi Baku

### A. Kertas & Margin (`3-4-3-3` cm)
* **Kertas:** HVS putih **A4** (`21,0 cm × 29,7 cm`), `70` atau `80 gram`, cetak satu muka, **tinta hitam (`#000000`)**. Logo sekolah, foto lapangan, dan diagram pendukung boleh berwarna sesuai aslinya.
* **Margin:** **Atas `3 cm`** (`1701 dxa`), **Kiri `4 cm`** (`2268 dxa`, ruang penjilidan), **Bawah `3 cm`** (`1701 dxa`), **Kanan `3 cm`** (`1701 dxa`).
* **Lebar Area Teks Efektif:** **`14,0 cm`** (`7938 dxa`) × Tinggi **`23,7 cm`**.
* **Warna Mika Sampul:** Mengikuti arahan tertulis Panitia PKL / Ketua Program Keahlian apabila ditentukan secara khusus (jangan mematok warna dari sekolah lain).

### B. Tabel Lengkap Style, Perataan, Spasi & Indentasi

Seluruh slot font (`w:ascii`, `w:hAnsi`, `w:cs`) **wajib** disetel ke **`Times New Roman`**, warna **`#000000`**.

| Elemen Naskah | Style Word | Ukuran & Gaya | Perataan | Line Spacing | Before / After | Left Indent | First Line / Hanging |
|:---|:---|:---|:---:|:---:|:---:|:---:|:---:|
| **Anchor Cover (TOC)** | `Heading 1` | `3 pt`, `#FFFFFF`, teks `"COVER"` | Left | `1,0` (`240`) | `0 / 0 pt` | `0` | `0` |
| **Judul Cover & BAB** | `Heading 1` | `14 pt`, **Bold**, ALL CAPS | Center | `1,5` (`360`) | `6 / 6 pt` (`120/120 dxa`) | `0` | `0` |
| **Sub-bab Level 2 (`A., B.`)** | `Heading 2` | `12 pt`, **Bold**, Title Case | Left | `1,5` (`360`) | `10 / 0 pt` (`200/0 dxa`) | `0` *(via `w:lvl`: `425 dxa`)* | `hanging 425 dxa` (`0,75 cm`) |
| **Anak Sub-bab Level 3** | `Heading 3` | `12 pt`, **Bold**, Title Case | Left | `1,5` (`360`) | `6 / 0 pt` (`120/0 dxa`) | `0` | `0` |
| **Isi Paragraf** | `Normal` | `12 pt`, Reguler | Justify | `1,5` (`360`) | `0 / 0 pt` | `0` | **`firstLine 1,25 cm` (`709 dxa`)** |
| **Daftar Berbutir / Nomor** | `List Paragraph` | `12 pt`, Reguler (`w:numPr`) | Justify | `1,5` (`360`) | `0 / 0 pt` | `0,75–1,25 cm` (`425–709 dxa`) | `hanging 0,45–0,75 cm` (`255–425 dxa`) |
| **Ucapan Terima Kasih** | `Normal` / `List Paragraph` | `12 pt`, Reguler (**tanpa angka**) | Justify | `1,5` (`360`) | `0 / 0 pt` *(opsional `after 3 pt`)* | `1,25 cm` (`709 dxa`) | **`hanging 1,25 cm` (`709 dxa`)** |
| **Keterangan Tabel** | `Caption` | `12 pt`, **Reguler (tanpa B/I)** | **Justify** | `1,15` (`276`) | **`0 / 0 pt`** | `0` | `0` |
| **Keterangan Gambar** | `Caption` | `12 pt`, **Reguler (tanpa B/I)** | **Center** | `1,15` (`276`) | **`0 / 0 pt`** | `0` | `0` |
| **Baris Daftar Tabel/Gambar** | `table of figures` | `10–11 pt`, Reguler + *right tab dot* | Left + `\t` | `1,15–1,3` | `0 / 0–2 pt` | `0` | Right tab `7938 dxa` (`14,0 cm`) |
| **Daftar Pustaka (APA)** | `Normal` | `12 pt`, Reguler (alfabetis, **APA edisi ke-7**) | Justify | `1,15` (`276`) | `0 / 0–4 pt` | `1,25 cm` (`709 dxa`) | **`hanging 1,25 cm` (`709 dxa`)** |
| **Isi Tabel Konten** | `Table Grid` | `12 pt` *(Header Bold)* | **Center** | `1,15` (`276`) | `0 / 0 pt` | `0` | `0` *(polos, tanpa shading)* |

### C. Aturan Penomoran (Standar Tunggal `A., B., C.`)
1. **Judul Bab (`Heading 1`):** Angka Romawi besar kapital (`BAB I\nPENDAHULUAN` ... `BAB V\nPENUTUP`).
2. **Judul Sub-bab (`Heading 2`):** **Huruf kapital berurutan (`A., B., C., ...`)** dan **wajib dimulai ulang dari `A.` di setiap bab**. Tulis teks heading **tanpa awalan huruf manual** (`Latar Belakang`, bukan `A. Latar Belakang`), lalu pasang `setup_chapter_heading2_numbering(doc, num_chapters=5, base_id=901)` dari [`./scripts/template_builder.py`](./scripts/template_builder.py).
3. **Rincian Dalam Sub-bab:** Angka Arab (`1., 2., 3.`), dilanjutkan huruf kecil (`a., b., c.`) bila perlu. Jangan mengetik bullet/nomor manual pada paragraf yang sudah memakai `w:numPr`.
4. **Penomoran Halaman (`Pagination`):**
   * **Bagian Awal** (Sampul s.d. Daftar Lampiran): Romawi kecil (`i, ii, iii...`), tengah bawah. Sampul dihitung `i`, **nomor disembunyikan** (`different_first_page_header_footer = True`).
   * **Bagian Isi & Akhir** (`BAB I` s.d. `LAMPIRAN`): Angka Arab (`1, 2, 3...`), tengah bawah, **mulai ulang dari `1` pada `BAB I`** (`Section Break Next Page`).
5. **Batas Panjang Judul & Caption:** Judul sub-bab **3–5 kata**, keterangan tabel & gambar **3–7 kata**. Acu gambar dengan nomornya (*lihat Gambar 4.1*), bukan *"gambar di atas/bawah"*.

---

## 3. Alur Kerja Penyusunan Laporan (8 Langkah)

1. **Analisis Bahan Masukan *(Wajib Cek Kelengkapan)*:** Ekstrak nama siswa, NIS/NISN, jurusan (`TP/DKV/TSM/TKR/KPR`), nama & **alamat lengkap DU/DI/instansi** (jalan/nomor/RT-RW, kelurahan/desa, kecamatan, kabupaten/kota, provinsi), pembimbing sekolah & DU/DI, jadwal kerja, spesifikasi alat/bahan, dan **foto kegiatan lapangan Bab IV**. **Jika alamat lengkap instansi atau foto kegiatan Bab IV belum tersedia/belum lengkap, WAJIB berhenti dan memintanya kepada pengguna** sebelum melanjutkan ke kompilasi final `.docx`/`.pdf` (dilarang mengarang alamat, memakai foto palsu, atau menyisakan placeholder).
2. **Kerangka Laporan (`DRAFT_KERANGKA_LAPORAN.md`):** Buat folder kerja siswa dan petakan Bagian Awal, BAB I–V, Daftar Pustaka, dan Lampiran.
3. **Tulis BAB III Lebih Dahulu (`BAB_III_LANDASAN_TEORI.md`):** 4–5 sub-bab teori kejuruan yang relevan langsung dengan topik Bab IV (min. 3–4 paragraf panjang per sub-bab) dan **WAJIB menambahkan gambar/skema/ilustrasi pendukung** (`Gambar 3.1`, `Gambar 3.2`, dst.) pada materi Bab III.
4. **Tulis BAB IV (`BAB_IV_PEMBAHASAN.md`):** Unit/objek, alat & bahan (terpisah), APD K3/PPI, serta prosedur kronologis sampai pemeriksaan akhir & 5R. **WAJIB menyertakan foto kegiatan asli** (`Gambar 4.1`, `Gambar 4.2`, dst.); bila belum tersedia, **minta kepada pengguna terlebih dahulu**.
5. **Tulis BAB I (`BAB_I_PENDAHULUAN.md`):** Latar belakang (5 paragraf segitiga terbalik), rumusan masalah (**maks 3 butir sederhana & umum kejuruan**), tujuan 1-ke-1 selaras 5 TP + manfaat (Siswa, Sekolah, DU/DI), waktu/tempat (**alamat lengkap instansi**) + `Tabel 1.1`, dan sistematika penulisan.
6. **Tulis BAB V (`BAB_V_PENUTUP.md`):** Kesimpulan faktual menjawab 3 rumusan masalah + saran tripartit (Siswa/Adik Kelas, DU/DI, SMK Darussalam Martapura).
7. **Tulis/Siapkan Draft BAB II (`BAB_II_TINJAUAN_UMUM_PERUSAHAAN.md`):** Sejarah, Visi & Misi, **Lokasi & alamat lengkap instansi/DU/DI** (+ `Gambar 2.1`; wajib minta pengguna jika alamat belum lengkap), Struktur Organisasi vektor SVG (+ `Gambar 2.2`, tanpa ASCII & tanpa `<filter>`), dan Jenis Produksi/Layanan. *(Untuk KPR di faskes: `BAB II TINJAUAN UMUM INSTANSI`.)*
8. **Kompilasi `.docx` & Verifikasi PDF:** Susun skrip kompilasi memakai [`./scripts/template_builder.py`](./scripts/template_builder.py), lakukan pengecekan sesuai [`./references/checklist-verifikasi.md`](./references/checklist-verifikasi.md), lalu ekspor dan periksa halaman PDF via LibreOffice (`soffice -env:UserInstallation=file:///tmp/lo_headless --headless --convert-to pdf`) + `pdftoppm`.

Lihat rincian template tiap halaman (Cover, **Halaman Pengesahan `8×2` dengan `Mengesahkan:` & `Mengetahui:` merge rata tengah**, Kata Pengantar, `Tabel 1.1`, contoh judul per jurusan, dan aturan privasi pasien KPR) di [`./references/sistematika-dan-template.md`](./references/sistematika-dan-template.md).

---

## 4. Aturan Teknis Kompilasi `python-docx`

Gunakan helper dari [`./scripts/template_builder.py`](./scripts/template_builder.py):
* **`to_twips(val)`** — **WAJIB** pada setiap atribut `w:spacing` dan `w:ind` (dilarang mengoper objek `Pt()`/`Cm()` mentah dalam EMU karena memaksa halaman melompat ratusan halaman).
* **`set_section_margins(section)`** — setel A4 + margin `3-4-3-3 cm`.
* **`configure_document_styles(doc)`** — setel `Normal`, `Heading 1/2/3`, `Caption` (`12 pt` reguler, `0/0 pt`), `table of figures` (`styleId="TableofFigures"`), dan `toc 1/2/3`.
* **`setup_chapter_heading2_numbering(doc, num_chapters=5, base_id=901)`** — penomoran huruf `A., B., C.` restart per bab.
* **`add_cover_anchor(doc)`** — teks putih `3 pt` `"COVER"` agar halaman sampul masuk TOC otomatis.
* **`build_pengesahan_table(doc, ...)`** — tabel tanpa garis `8×2` dengan **baris `Mengesahkan:` dan `Mengetahui:` di-merge rata tengah**, urutan Jabatan → ruang tanda tangan → Nama, dan Kepala Sekolah **Drs. H. M. Yuseran Ya'cub**.
* **`add_centered_page_footer(section, num_format=..., start_at=..., hide_first_page=...)`** — `lowerRoman` (Bagian Awal) & `decimal` mulai `1` (Bagian Isi).
* **`add_toc_field(paragraph)`**, **`add_seq_caption(...)`**, **`add_tof_field(doc, seq_label)`** — TOC & Daftar Tabel/Gambar otomatis Word.
* **`apply_plain_table_grid(table)`** — `Table Grid` polos tanpa shading abu-abu.
* **`normalize_image(src, out)`** — normalisasi orientasi EXIF kamera ponsel + konversi RGB.
* **`insert_svg_with_png_fallback(...)`** — diagram vektor SVG tanpa `<filter>` (`feDropShadow`).
* **`find_para_index()` / `find_table_containing()`** — locator dinamis saat memperbarui `.docx` yang sudah diedit manual pengguna.

---

## 5. Tone of Voice, Privasi & Verifikasi

* **Gaya Bahasa:** Bahasa Indonesia baku (EYD/PUEBI), lugas, rendah hati setingkat siswa SMK, sudut pandang *"penulis"* / *"siswa"* (hindari *"saya/aku"*), istilah teknis/asing cetak *miring*.
* **Tanpa *Placeholder* Sisa:** Dokumen final `.docx`/`.pdf` **dilarang** menyisakan `[...]`, `......`, atau catatan panduan.
* **Privasi KPR:** Dilarang mencantumkan nama lengkap pasien, nomor rekam medis, alamat pribadi, atau foto wajah pasien tanpa izin tertulis (gunakan inisial, mis. *Ny. S*).
* **Daftar Pustaka (APA 7th Edition):** Wajib mengikuti format **APA edisi ke-7** (*hanging indent* `1,25 cm`, spasi `1,15`, urut abjad, judul buku/halaman cetak *miring*, URL aktif tanpa tanda titik di akhir). Lihat contoh lengkap per jenis sumber di [`./references/sistematika-dan-template.md`](./references/sistematika-dan-template.md).
* **Verifikasi Akhir:** Pastikan semua butir pada [`./references/checklist-verifikasi.md`](./references/checklist-verifikasi.md) terpenuhi, ukuran `.docx` realistis bila memuat foto, dan tidak ada halaman kosong/tumpahan pada hasil ekspor PDF.
