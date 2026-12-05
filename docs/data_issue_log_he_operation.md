# Catatan data mentah: he_operation_2025.xlsx (FIKTIF)

## Isi file
- 12 sheet bulanan (Jan 2025 ... Dec 2025), 3 baris judul, header 2 level di baris 5-6, data mulai baris 7
- Alat: BD-01, BD-02 (Bulldozer), WL-01, WL-02 (Wheel Loader), EX-01 (Excavator); 3 kolom per alat
- Kolom per alat: Working Hours (h), Breakdown Hours (h), Fuel Consumption (L); kolom terakhir Remarks
- Tipe alat tidak ada di file; turunkan dari kode alat (Dim_Equipment)

## Isu yang sengaja ada
- Header dua level (kode alat digabung di atas 3 sub-kolom), harus dipecah per alat lalu di-unpivot
- Sheet Sep 2025: urutan sub-kolom berbeda (Breakdown, Working, Fuel); sheet lain (Working, Breakdown, Fuel)
- 36 angka jam bertipe teks dengan koma desimal (3 per sheet)
- 148 sel '-' pada Working Hours / Fuel saat alat tidak jalan seharian (harus jadi 0); Breakdown selalu angka
- Baris TOTAL berisi rumus SUM yang melewatkan sel teks, lalu baris tanda tangan di bawah data
- Remarks bahasa Inggris; satu catatan per hari (bukan per alat), banyak yang kosong

## Hubungan antar angka (kunci jawaban: clean/fact_he_operation.csv)
- Working Hours + Breakdown Hours <= 24 jam; sisanya standby/non-produktif
- Fuel = Working Hours x L/jam per tipe (Bulldozer ~21, Wheel Loader ~14,5, Excavator ~19); jam 0 -> fuel 0
- Bulldozer mengikuti Coal Received, Wheel Loader mengikuti Coal Transfer

## Ukuran yang bisa dibuat
- Running Hours, Breakdown Hours, Fuel (L), Fuel per Jam (L/h) = sum fuel / sum jam kerja
- Utilization = Working Hours / 24 jam per alat per hari; Standby = 24 - Working - Breakdown
- Fuel per Coal Received (L/ton) = sum fuel semua HE / sum Coal Received