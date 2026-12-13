# Pembaruan E-Rapor Mardhotullah (versi web): detak harian + unduh cadangan

Pembaruan ini **tidak mengubah dan tidak memindahkan data**. Data di Supabase tetap utuh.

## File di paket ini

| File | Tindakan di GitHub |
| --- | --- |
| `api/detak.js` | **Tambah** (baru) |
| `public/cadangan.html` | **Tambah** (baru) |
| `api/rpc.js` | Ganti |
| `lib/db.js` | Ganti |
| `lib/gas.js` | Ganti |
| `vercel.json` | Ganti |
| `supabase/schema.sql` | Ganti, lalu jalankan ulang di Supabase |
| `README.md` | Ganti |

`lib/Code.gs` dan `public/index.html` **tidak berubah**.

## Langkah

1. **Supabase (lakukan dulu):** di project **erapor-mardhotullah**, buka **SQL Editor → New query**. Tempel seluruh isi `supabase/schema.sql` yang baru, lalu klik **Run**. Hasil yang benar: *Success*. Perintah ini hanya menambah fungsi baru dan aman untuk data yang sudah ada.
2. **GitHub:** buka repository `erapor-mardhotullah-web`, klik **Add file → Upload files**, lalu seret **isi** folder paket ini (folder `api`, `lib`, `public`, `supabase`, file `vercel.json`, dan `README.md`). GitHub akan mengganti file yang namanya sama dan menambah file yang baru. Klik **Commit changes**.
3. **Vercel:** deploy berjalan otomatis setelah commit. Tunggu sampai statusnya **Ready**.
4. **Cek:**
   - Buka `https://erapor-mardhotullah-web-base.vercel.app/api/detak`. Hasilnya harus `{"ok":true,"waktu":"…"}`.
   - Di Vercel, buka project **erapor-mardhotullah-web-base → Settings → Cron Jobs**. Harus ada `/api/detak`.
   - Buka `https://erapor-mardhotullah-web-base.vercel.app/cadangan.html`, login sebagai Admin, lalu klik **Unduh cadangan (.xlsx)**.

Kalau `/api/detak` menampilkan *Could not find the function public.erapor_detak*, berarti langkah 1 belum dijalankan.
