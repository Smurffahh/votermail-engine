<p align="center">
  <img src="app/assets/mailcraft.png" width="96" height="96" alt="Logo MailCraft">
</p>

# MailCraft

Aplikasi desktop Windows berbasis Python dengan dua mode kerja dalam satu layar: pencetak **Label Nama Undangan** (Stiker No. 103 ukuran `137 × 205 mm` via ReportLab tanpa Microsoft Word) dan generator **Surat Massal** dari Word serta Excel menjadi PDF terkelompok. MailCraft merupakan pengembangan lanjutan dari **VoterMail Engine** (`v1.x`) untuk kebutuhan panitia pernikahan/hajatan, kantor desa, panitia pemilu, hingga percetakan rumahan.

[![Version](https://img.shields.io/badge/version-2.0.0-10b981?style=flat-square)](https://github.com/Smurffahh/mailcraft/releases/latest)
[![Build & Release](https://img.shields.io/github/actions/workflow/status/Smurffahh/mailcraft/ci_release.yml?branch=main&style=flat-square)](https://github.com/Smurffahh/mailcraft/actions/workflow/status/Smurffahh/mailcraft/actions/workflows/ci_release.yml)
![Platform](https://img.shields.io/badge/platform-Windows%2010%2F11%20%E2%80%A2%20Direct%20PDF%20%2B%20Word%20COM-334155?style=flat-square)
[![License: MIT](https://img.shields.io/badge/license-MIT-64748b?style=flat-square)](LICENSE)

---

## Dua mode kerja utama

Pengguna dapat berpindah secara langsung lewat pengalih mode di bagian atas jendela utama.

### 1. Mode Label Undangan (`137 × 205 mm` / Stiker No. 103)

Dirancang khusus untuk stiker undangan fisik isi 12 kotak (`32 × 64 mm` per label) tanpa memerlukan Microsoft Word:

- **Direct PDF vektor via ReportLab.** Merender ribuan label tamu dalam waktu di bawah 1 detik dengan ukuran kertas persis `137 × 205 mm` (margin samping `1,5 mm`, margin ujung `4,5 mm`, dan jarak antar-label `2,0 mm`).
- **Orientasi Landscape dan Portrait putar 90 derajat.** Mode **Landscape (`205 × 137 mm`, 3×4)** mencetak teks mendatar langsung, sedangkan mode **Portrait (`137 × 205 mm`, 4×3)** memutar teks tiap label 90 derajat agar tarikan rol printer Epson/Canon tetap mulus dan hasil stiker tetap terbaca mendatar saat ditempel.
- **Format teks fleksibel dengan auto-shrink.** Format bawaan menampilkan `{Nama}` (tebal), `"di"`, dan `{Tempat}`. Nama panjang dan gelar akademik otomatis diperkecil bertahap hingga `7,0 pt` atau dibungkus maksimal 2 baris agar tidak keluar dari batas label. Sel alamat yang kosong otomatis terisi `"Tempat"` (dapat diganti), ditambah opsi opsional `Kapital Semua` dan `Tampilkan 'Kepada Yth.'`.
- **Hemat lembar sisa dan kalibrasi rol printer.** Fitur **Mulai Kotak (`1`–`12`)** melompati kotak yang sudah terpakai pada lembar sebelumnya. Tersedia pula pengaturan **Geser X/Y (`-10` hingga `+10 mm`)** serta tombol **Cetak Uji Garis (HVS)** untuk mencetak bingkai potong pada kertas HVS biasa sebelum mencetak di kertas stiker.
- **Pemindai Excel tamu fleksibel.** Mendukung file 1 sheet, multi-sheet (misalnya `Keluarga`, `Rekan Kerja`, `VIP`), hingga tabel sederhana 1–2 kolom tanpa header.

### 2. Mode Surat Massal (`.doc`/`.docx` + Excel)

Seluruh kemampuan stabil dari **VoterMail Engine v1.13.0** tetap dipertahankan untuk mencetak surat panggilan atau surat resmi per wilayah:

- **Mesin rakit $O(N)$ dan Batch PDF.** Kloning XML `lxml` langsung menggantikan penggabungan ulang lambat, ekspor dipecah per 50 lembar lalu digabung instan memakai `pypdf`, dan Word COM didaur ulang otomatis tiap 400 lembar agar lancar di laptop RAM 4 GB.
- **Scanner kolom pintar dan pemetaan manual.** Mengenali sinonim kolom (`Nama Pemilih`, `L/P`, `Usia`, `Domisili`) serta kolom tambahan menjadi tag `{{...}}`. Format dokumen Word dapat berupa 2 surat per lembar (2-Up), 1 surat per lembar (1-Up), atau tag manual.
- **Cetak ulang selektif.** Menyaring data berdasarkan nomor urut (`15, 42, 100-115`), nomor RT, atau pencarian nama tanpa menimpa file PDF utama.

---

## Keamanan, privasi, dan auto-updater

- **Pemrosesan 100% lokal offline.** Tidak ada data tamu maupun data warga yang dikirim ke server luar.
- **Zero PII Leak.** Kolom sensitif (`NIK`, `No. KK`, `KTP`) diblokir otomatis dari pemetaan, memori tabel pratinjau, maupun file PDF keluaran.
- **Verifikasi keakuratan PDF otomatis.** Memeriksa kecocokan jumlah halaman/lembar stiker dan teks nama pada PDF hasil cetak serta menyimpan laporan ke `data/output/Laporan_Cek_PDF.xlsx`.
- **Auto-updater in-place dengan SHA-256.** Mengunduh paket Patch ringan atau paket penuh dari repositori `Smurffahh/mailcraft`, memverifikasi checksum SHA-256 dan proteksi Zip-Slip, memakai `Copy-Item -LiteralPath -Force` yang aman untuk pemakaian di flashdisk lintas drive, serta menjaga seluruh berkas di folder `data/` tetap utuh.

---

## Panduan cepat pengguna (Portable `.EXE`)

Panduan ini ditujukan bagi operator di lapangan tanpa perlu menginstal Python:

1. **Unduh paket rilis.** Buka halaman [Releases Terbaru](https://github.com/Smurffahh/mailcraft/releases/latest) dan unduh `MailCraft_v2.0.0_Windows_x64_Portable.zip`.
2. **Ekstrak arsip.** Ekstrak seluruh isi ZIP ke folder di komputer atau flashdisk Anda.
3. **Jalankan aplikasi.** Klik dua kali **`MailCraft.exe`**.
4. **Pilih mode di header atas.**
   - Pilih **Label Undangan** untuk langsung mencetak stiker 103 dari Excel daftar tamu (tersedia tombol **Buat Contoh Excel** jika ingin mencoba langsung tanpa menyiapkan file).
   - Pilih **Surat Massal** untuk menggabungkan template Word dan Excel DPT (membutuhkan Microsoft Word terinstal pada Windows).

---

## Panduan developer dan struktur proyek

<details>
<summary><strong>Menjalankan dari kode sumber (Python) dan pengujian</strong></summary>

### Prasyarat
- Windows 10 atau Windows 11 (64-bit).
- Python 3.10 hingga 3.13.
- Microsoft Word lokal hanya diperlukan untuk mode **Surat Massal**; mode **Label Undangan** berjalan mandiri via `reportlab`.

### Menjalankan aplikasi dari source
```bash
git clone https://github.com/Smurffahh/mailcraft.git
cd mailcraft
python scripts/generate_sample_data.py
python main.py
```
Pengguna Windows juga dapat mengklik dua kali `Jalankan_MailCraft.bat`.

### Menjalankan pengujian otomatis
```bash
python -m pytest tests/test_mailmerge.py -v
```

### Merakit paket `.EXE` portabel secara lokal
```bash
# Lewat skrip batch Windows
Build_EXE_Lokal.bat

# Atau langsung via terminal
python scripts/build_exe.py
```
Hasil build beserta `MailCraft_v2.0.0_Windows_x64_Portable.zip`, paket patch, dan `update_manifest.json` tersimpan di folder `dist/`.

</details>

<details>
<summary><strong>Struktur direktori proyek</strong></summary>

```text
mailcraft/
├── app/
│   ├── assets/          # Ikon aplikasi, metadata build, dan font statis Inter + Space Mono
│   ├── config/          # Pengaturan path, preset stiker 103, tema dual-tuple, & registri versi
│   ├── core/            # Label scanner/generator (ReportLab), Word COM merger, verifier, & updater
│   └── ui/              # MainWindow Dual-Mode, komponen pratinjau lembar, & modal dialog
├── data/
│   ├── output/          # Hasil PDF surat massal, PDF label undangan, dan laporan cek PDF
│   ├── templates/       # File contoh dummy DPT, surat Word, dan daftar tamu undangan
│   └── temp/            # Folder kerja sementara saat perakitan dokumen
├── design-system/       # Dokumentasi token warna dan tata letak UI
├── scripts/             # Skrip build .exe, generator data dummy, ikon, & bump version
└── tests/               # Test suite otomatis berbasis pytest
```

### Menaikkan versi rilis (CI/CD)
```bash
python scripts/bump_version.py --bump patch --title "Judul Rilis" --desc "Rincian perubahan"
git add .
git commit -m "feat(release): bump version to v2.0.1"
git push origin main
```

</details>

---

## Kredit dan lisensi

- **Dikembangkan oleh:** **Danang Satria** ([@Smurffahh](https://github.com/Smurffahh))
- **Repositori:** [github.com/Smurffahh/mailcraft](https://github.com/Smurffahh/mailcraft)
- **Lisensi:** [MIT License](LICENSE)
