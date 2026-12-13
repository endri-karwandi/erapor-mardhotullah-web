# E-Rapor PP Mardhotullah Al Islamy — versi web (Vercel + Supabase)

Versi ini menjalankan aplikasi yang sama dengan versi Google Apps Script (v4.2). Tampilan dan logikanya tetap sama. Perbedaannya hanya di tempat penyimpanan: data disimpan di database **Supabase**, dan aplikasinya berjalan di **Vercel**.

```
Browser ──► public/index.html (tampilan, sama dengan Index.html)
             │  google.script.run  ──►  public/gas-shim.js  ──►  POST /api/rpc
             ▼
Vercel     api/rpc.js ──► lib/gas.js menjalankan lib/Code.gs (sama dengan Code.gs Apps Script)
             │
             ▼
Supabase   erapor_kepala · erapor_baris · erapor_kv  (lewat fungsi erapor_muat / erapor_simpan / erapor_impor)
```

## Isi folder

| File | Fungsi |
| --- | --- |
| `public/index.html` | Tampilan aplikasi (Index.html + 3 baris tambahan) |
| `public/gas-shim.js` | Pengganti `google.script.run` → memanggil `/api/rpc` |
| `public/migrasi.html` | Halaman untuk memindahkan data dari file .xlsx spreadsheet |
| `api/rpc.js` | Satu pintu API di Vercel |
| `lib/Code.gs` | Kode server Apps Script, **tanpa perubahan** |
| `lib/gas.js` | Pengganti SpreadsheetApp, CacheService, dll. di Node.js |
| `lib/db.js` | Penghubung ke Supabase (tanpa pustaka tambahan) |
| `supabase/schema.sql` | Struktur database: jalankan sekali di Supabase |
| `vercel.json`, `package.json` | Pengaturan Vercel |

---

## Langkah 1 — Buat project Supabase

1. Buka **supabase.com**, lalu **Sign in with GitHub**.
2. Klik **New project**.
   - Name: `erapor-mardhotullah`
   - Database password: buat password kuat dan simpan di tempat aman.
   - Region: **Southeast Asia (Singapore)**, karena paling dekat dengan Indonesia.
3. Tunggu sekitar 2 menit sampai project siap.
4. Buka **SQL Editor → New query**. Tempel seluruh isi `supabase/schema.sql`, lalu klik **Run**. Hasil yang benar: *Success. No rows returned*.
5. Buka **Project Settings → API Keys**. Catat dua nilai berikut:
   - **Project URL**, misalnya `https://abcdefghijk.supabase.co` (ada di **Project Settings → Data API**, atau di tombol **Connect**).
   - **Secret key** (`sb_secret_…`). Kalau project memakai kunci lama, pakai **service_role** (`eyJ…`).

> ⚠️ Secret key memberi akses penuh ke database. Jangan ditaruh di file, di GitHub, atau dibagikan ke siapa pun. Kunci ini cukup diisikan di pengaturan Vercel.

## Langkah 2 — Unggah kode ke GitHub

1. Di GitHub, buat repository baru: **New repository**.
   - Nama: `erapor-mardhotullah-web`
   - Visibility: **Private**
2. Klik **uploading an existing file**. Seret **isi** folder ini (`api`, `lib`, `public`, `supabase`, `package.json`, `vercel.json`, `README.md`, `.gitignore`) ke halaman itu, lalu **Commit changes**.
   - Susunan foldernya harus tetap sama: `api/rpc.js`, `lib/Code.gs`, dan seterusnya.

## Langkah 3 — Deploy ke Vercel

1. Di vercel.com, pilih **Add New… → Project**, lalu **Import** repository `erapor-mardhotullah-web`.
2. Framework Preset: **Other**. Jangan ubah Build Command dan Output Directory.
3. Buka **Environment Variables** dan tambahkan dua variabel:
   - `SUPABASE_URL` = Project URL dari langkah 1
   - `SUPABASE_SECRET_KEY` = Secret key dari langkah 1
4. Klik **Deploy**. Setelah selesai, Anda mendapat alamat seperti `https://erapor-mardhotullah-web.vercel.app`.

## Langkah 4 — Pindahkan data dari spreadsheet

1. Di spreadsheet E-Rapor (Google Sheets), pilih **File → Download → Microsoft Excel (.xlsx)**.
2. Buka `https://<alamat-vercel-anda>/migrasi.html`.
3. Login sebagai **admin / admin123**. Akun ini dibuat otomatis saat database masih kosong.
4. Pilih file .xlsx, lalu klik **Mulai impor**. Tunggu sampai muncul *Selesai*.
5. Buka alamat utama dan login dengan **akun dan password lama** dari aplikasi Apps Script.

## Masa uji coba (berdampingan dengan Apps Script)

- Aplikasi Apps Script tetap dipakai seperti biasa. Versi web hanya untuk mencoba.
- Data yang diketik di versi web **tidak** masuk ke spreadsheet, dan sebaliknya.
- **Saat pindah resmi:** unduh lagi .xlsx terbaru, lalu jalankan `migrasi.html` sekali lagi. Setiap sheet di database akan diganti dengan isi terbaru dari spreadsheet, termasuk menghapus data uji coba yang pernah diketik di versi web. Setelah itu, minta semua pengguna beralih ke alamat Vercel.

## Memperbarui aplikasi di kemudian hari

Kalau ada versi baru Code.gs dan Index.html dari Apps Script:

1. Ganti `lib/Code.gs` dengan Code.gs yang baru, tanpa perubahan apa pun.
2. Untuk `public/index.html`, salin Index.html yang baru, lalu ganti baris `<base target="_top">` dengan:
   ```html
   <meta name="viewport" content="width=device-width, initial-scale=1">
   ```
   lalu tambahkan tepat setelah baris `<title>…</title>`:
   ```html
   <link rel="icon" href="data:,">
   <script src="/gas-shim.js"></script>
   ```
3. Unggah kedua file itu ke GitHub. Vercel akan deploy ulang otomatis.

## Melihat data di Supabase

Buka **Table Editor**. Data asli ada di tabel `erapor_baris` (kolom `data` berisi isi satu baris sheet). Untuk dibaca dengan mudah, tersedia tampilan berikut:

- `v_jumlah_data`: jumlah baris tiap sheet dan waktu terakhir diubah
- `v_santri`, `v_users`, `v_kelas`, `v_nilai_diniyah`

Jangan mengubah data langsung di sini. Lakukan perubahan lewat aplikasi.

## Cadangan

Supabase paket gratis **tidak** menyimpan cadangan otomatis yang bisa diunduh. Sebaiknya Anda rutin menyimpan cadangan sendiri dengan salah satu cara berikut:

- **SQL Editor:** jalankan `select sheet, data from erapor_baris order by sheet, urut;`, lalu **Export → CSV**.
- **Command line:** `pg_dump` dengan connection string dari tombol **Connect**.

## Catatan teknis

- Satu permintaan memuat semua data sekaligus (sekitar 600 baris saat ini, sangat ringan). Foto santri hanya dimuat saat dibutuhkan.
- Perubahan dari satu permintaan disimpan dalam satu transaksi database.
- Sesi login tersimpan di `erapor_kv` selama 6 jam, sama dengan versi Apps Script.
- Batas Vercel paket Hobby: durasi 30 detik dan ukuran kiriman 4,5 MB per permintaan. Ini cukup untuk semua fitur, termasuk import Excel dan foto.
