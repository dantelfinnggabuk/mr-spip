# MR SPIP Manggarai Barat (Supabase + GitHub Pages)

`web/` tampilan, `supabase/functions/api/` backend, `supabase/migrations/` tabel.

## Langkah deploy
1. Buat proyek di supabase.com. Catat **Project ID** (Settings → General).
2. SQL Editor: jalankan `supabase/migrations/20261229000000_init.sql`.
3. SQL Editor: jalankan `supabase/seed.sql` setelah mengganti `GANTI_PASSWORD_AWAL`.
4. Pindahkan data lama (opsional): jalankan `tools/ExportKeSupabase.gs` di proyek Apps Script lama, lalu jalankan SQL hasilnya. Akun hasil seed akan diganti akun lama.
5. Edge Functions → Secrets: tambah `SESSION_SECRET` (teks acak minimal 32 karakter) dan `ALLOWED_ORIGIN` (`https://USERNAME.github.io`).
6. supabase.com/dashboard/account/tokens: buat access token.
7. GitHub: buat repo, unggah **isi** folder ini (termasuk `.github`) ke branch `main`.
8. Settings → Secrets and variables → Actions: `SUPABASE_PROJECT_ID`, `SUPABASE_ACCESS_TOKEN`.
9. Settings → Pages → Source: **GitHub Actions**. Lalu tab Actions → Deploy → Run workflow.

## Yang berbeda dari versi lama
- Password disimpan terenkripsi (bcrypt); server memeriksa sesi dan hak akses.
- Laporan Word dibuat langsung oleh server; tata letaknya bisa sedikit berbeda dari Google Docs.
- Fungsi sekali pakai `initDatabase` dan migrasi struktur lama tidak dibawa.
