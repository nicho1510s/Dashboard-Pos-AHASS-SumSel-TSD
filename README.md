# Monitoring POS AHASS

Website monitoring **Unit Entry (UE)** dan **Sales Ability (SA)** setiap POS AHASS per bulan.
Data diambil otomatis dari Google Spreadsheet, jadi **cukup update spreadsheet**. Website ikut berubah sendiri.

## Cara kerja
```
Google Spreadsheet ──(tiap ±30 menit, GitHub Actions)──► data/UE_POS_AHASS.xlsx ──► website (index.html)
```
Workflow `.github/workflows/sync-data.yml` mengunduh spreadsheet, dan hanya menyimpan ke repo kalau isinya berubah.
Website juga memeriksa data baru setiap 5 menit selama halaman terbuka.

## Pemasangan (sekali saja)
1. **Kosongkan repo** (atau buat repo baru), lalu upload **semua isi** zip ke root repo:
   `index.html`, `config.json`, `.nojekyll`, `README.md`, folder `assets`, `data`, dan `.github`.
   - `index.html` harus langsung di halaman depan repo, **bukan di dalam folder lain**.
   - Folder `.github` tersembunyi di Mac (tekan `Cmd + Shift + .` di Finder supaya terlihat).
     Kalau tetap tidak bisa diupload: di GitHub klik **Add file → Create new file**, ketik nama
     `.github/workflows/sync-data.yml`, lalu tempel isi file tersebut.
2. **Settings → Pages** → Source: *Deploy from a branch* → Branch: `main`, folder `/ (root)` → Save.
3. **Settings → Actions → General → Workflow permissions** → *Read and write permissions* → Save.
4. **Tab Actions** → *Sinkron data dari Google Spreadsheet* → **Run workflow**. Tunggu sampai ✅.
5. Buka `https://<username>.github.io/<nama-repo>/` (tunggu 1–5 menit setelah langkah 4).

Spreadsheet harus dibagikan: **Share → General access → Anyone with the link → Viewer**.

## Update data sehari-hari
- Edit/ tambah angka di spreadsheet (tombol **✎ Update Data** di website langsung membukanya).
- Bulan baru: tambahkan tab baru dengan format yang sama, nama tab mengandung nama bulan,
  mis. `UE POS DES` (atau `UE POS JAN 2027` untuk tahun berikutnya).
- Butuh segera? Tab Actions → Run workflow.

## Format spreadsheet yang dibaca
Judul kolom dicari otomatis (urutan kolom boleh berubah, asal judulnya sama):
`RANK, No AHASS, GROUP (dealer), Jenis Kelas (High/Middle/Low), Nama Pos Service, kolom tanggal 1–31, Total, Target Fix, PENGUMPULAN SIP, Revenue`.

## Rumus
- **Unit Entry** = kolom Total
- **Sales Ability** = Revenue ÷ Unit Entry
- **ACV** = Unit Entry ÷ Target Fix
- Total kelas/dealer: SA = total revenue ÷ total UE (tertimbang)
- **Proyeksi akhir bulan** (bulan berjalan) = UE s/d hari terakhir ÷ jumlah hari data × jumlah hari dalam bulan

## Ganti spreadsheet
Ubah `sheetId` di `config.json` (bagian di antara `/d/` dan `/edit` pada link spreadsheet).

## Masalah umum
| Gejala | Solusi |
|---|---|
| Website 404 | `index.html` belum di root repo, atau Pages belum aktif (langkah 2). |
| Banner "data contoh" | Workflow belum pernah sukses — jalankan langkah 4 dan cek pesan error di tab Actions. |
| Workflow ❌ "tidak bisa diunduh" | Akses spreadsheet belum "Anyone with the link". |
| Workflow ❌ saat push | Langkah 3 belum diatur. |
| Sinkron otomatis berhenti | GitHub mematikan jadwal jika repo tidak ada aktivitas 60 hari — buka tab Actions dan aktifkan lagi. |
