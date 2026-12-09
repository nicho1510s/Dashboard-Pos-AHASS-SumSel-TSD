# Monitoring POS AHASS

Website monitoring **Unit Entry (UE)** dan **Sales Ability (SA)** setiap POS AHASS per bulan.
Data dibaca **langsung dari Google Spreadsheet**, jadi cukup ubah / tambah data di spreadsheet. Website ikut berubah sendiri.

## Cara kerja
- Setiap kali website dibuka, semua tab bernama `UE POS <BULAN>` (mis. `UE POS JUN` … `UE POS NOV`) dibaca otomatis.
- Halaman yang sedang terbuka mengecek perubahan setiap 5 menit. Tombol **↻ Muat ulang** untuk ambil saat itu juga.
- Bulan baru: tambahkan tab baru di spreadsheet, mis. `UE POS DES` (format kolom sama). Tidak perlu ubah kode.
- Cadangan: kalau spreadsheet tidak bisa dibaca langsung dari browser, website memakai file
  `data/UE_POS_AHASS.xlsx` yang diisi otomatis oleh GitHub Actions (`.github/workflows/sync-data.yml`).

## Pemasangan
1. Ekstrak zip. Di GitHub: **Add file → Upload files**, lalu seret **semua isi** folder hasil ekstrak
   (bukan foldernya) → **Commit changes**. `index.html` lama akan tertimpa.
2. (Opsional, merapikan) hapus file lama yang tidak dipakai lagi: `script.js`, `style.css`, `sales-ability.html`,
   `SALES-ABILITY-README.md`, folder `assets/sales-ability`, `data/README.md`.
3. Pastikan **Settings → Pages** → *Deploy from a branch* → `main` / `(root)`.
4. Spreadsheet dibagikan: **Share → General access → Anyone with the link → Viewer**.
5. Buka `https://nicho1510s.github.io/TES-POS-AHASS/` (tunggu 1–3 menit setelah upload, lalu refresh).

### Cadangan sinkron GitHub (hanya jika diperlukan)
Kalau di website muncul banner "data contoh" dengan alasan *Baca langsung: …*, aktifkan cadangan:
1. Upload juga folder `.github` (di Mac tersembunyi: `Cmd + Shift + .` di Finder), atau buat lewat
   **Add file → Create new file** dengan nama `.github/workflows/sync-data.yml` dan tempel isinya.
2. **Settings → Actions → General → Workflow permissions → Read and write permissions**.
3. Tab **Actions** → *Sinkron data dari Google Spreadsheet* → **Run workflow** (lalu otomatis tiap ±30 menit).

## Format spreadsheet
Kolom dicari dari judulnya: `RANK, No AHASS, GROUP (dealer), Jenis Kelas (High/Middle/Low), Nama Pos Service,
kolom tanggal 1–31, Total, Target Fix, ACV, PENGUMPULAN SIP, Revenue`.
Nama tab harus diawali `UE POS ` lalu singkatan bulan (JAN, FEB, MAR, APR, MEI, JUN, JUL, AUG/AGU, SEP, OKT, NOV, DES).
Nama tab lain? Isi daftar `tabs` di `config.json`, mis. `"tabs": ["UE POS JUNI", "UE POS JULI"]`.

## Rumus
- **Unit Entry** = kolom Total
- **Sales Ability** = Revenue ÷ Unit Entry
- **ACV** = Unit Entry ÷ Target Fix
- Total kelas/dealer: SA = total revenue ÷ total UE (tertimbang)
- **Proyeksi akhir bulan** (bulan berjalan) = UE s/d hari terakhir ÷ jumlah hari data × jumlah hari dalam bulan
- Bulan berjalan dibandingkan dengan periode yang sama bulan lalu (mis. tgl 1–8 vs tgl 1–8)

## Masalah umum
| Gejala | Solusi |
|---|---|
| Website 404 | `index.html` belum di halaman depan repo, atau Pages belum aktif. |
| Banner "data contoh" | Lihat alasan di banner. Biasanya akses spreadsheet belum "Anyone with the link". Bila tetap, aktifkan cadangan sinkron GitHub. |
| Satu bulan tidak muncul | Cek nama tab (`UE POS ` + singkatan bulan) atau isi `tabs` di `config.json`. |
