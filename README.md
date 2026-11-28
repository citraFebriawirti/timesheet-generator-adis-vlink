# Timesheet Generator (Clockify CSV → Excel)
<img width="1920" height="2082" alt="image" src="https://github.com/user-attachments/assets/31cc1a54-085e-40b9-a06a-952ff33c85dd" />


Aplikasi Next.js untuk mengubah export CSV Clockify menjadi timesheet Excel dengan format
"Timesheet Report - <Nama> - Vlink - <Bulan>.xlsx" (Summary, Daily Work Status, Working Time,
Daily Activity Description, Project, Remarks, dan footer tanda tangan).

Tanpa database. Semua proses (baca CSV, bikin Excel) jalan di browser. Server hanya dipakai untuk
`/api/holidays`, yang mengambil data hari libur nasional.

## Fitur

- Upload CSV Clockify (Reports → Detailed → Export → CSV). Kolom `Start`/`End` atau
  `Start Date`/`Start Time`/`End Date`/`End Time` keduanya didukung, begitu juga format tanggal
  `yyyy-mm-dd`, `dd/mm/yyyy`, `mm/dd/yyyy`, dan jam AM/PM.
- Periode otomatis diisi satu bulan penuh dari tanggal entry pertama, dan tetap bisa diubah.
- Libur nasional dan cuti bersama Indonesia diambil dari API publik dengan urutan fallback:
  1. `https://api-hari-libur.pages.dev/api?year=YYYY`
  2. `https://dayoffapi.vercel.app/api?year=YYYY`
  3. `https://date.nager.at/api/v3/PublicHolidays/YYYY/ID`
  Hasilnya di-cache 1 hari. Kalau semua sumber gagal, libur bisa ditambah manual di panel Review.
- Status harian:
  - Ada entry → **Present** (hijau)
  - Sabtu/Minggu → **Day-off**, remark `Weekend`
  - Libur nasional → **Day-off**, remark berisi nama liburnya
  - Hari kerja kosong sebelum entry terakhir → **Cuti**
  - Hari kerja setelah entry terakhir (bulan belum selesai) → dikosongkan
  - Semua status bisa diubah (Present / Day-off / Cuti / Izin / Sakit / kosong)
- Summary dihitung otomatis: Present, Sakit, Izin/Cuti, dan Hari kerja kalender (hari kerja
  dikurangi libur nasional).
- Footer berisi Prepared By (bisa pakai gambar tanda tangan), beberapa Reviewed By, Acknowledged by,
  dan tanggal tanda tangan.
- Logo opsional di kiri atas.
- Export **Excel** (.xlsx via ExcelJS) dan **PDF** (lewat dialog print browser → "Save as PDF").
- Data consultant dan footer disimpan di localStorage setelah export. Periode dan gambar tidak disimpan.

## Menjalankan lokal

```bash
npm install
npm run dev
# buka http://localhost:3000
```

## Deploy ke Vercel

1. Push folder ini ke GitHub.
2. Di Vercel: **Add New → Project → Import** repo tersebut. Framework akan terdeteksi otomatis
   sebagai Next.js, jadi tidak perlu environment variable.
3. Klik **Deploy**.

Atau lewat CLI:

```bash
npm i -g vercel
vercel        # preview
vercel --prod # production
```

## Struktur

```
app/
  api/holidays/route.ts   # proxy + normalisasi API libur nasional (fallback 3 sumber)
  layout.tsx, page.tsx, globals.css
components/
  TimesheetApp.tsx        # UI: form, upload, review, preview (juga dipakai untuk print PDF)
lib/
  csv.ts                  # parser CSV (RFC 4180)
  clockify.ts             # mapping kolom Clockify → TimeEntry
  timesheet.ts            # logika hari, status, summary
  sheetSpec.ts            # layout sheet (cell, merge, style), terpisah dari library Excel
  excel.ts                # render SheetSpec → .xlsx dengan ExcelJS
```

Untuk mengubah layout Excel (lebar kolom, warna status, posisi footer), edit `lib/sheetSpec.ts`.
Warna status ada di `STATUS_FILL` di `lib/timesheet.ts`.
