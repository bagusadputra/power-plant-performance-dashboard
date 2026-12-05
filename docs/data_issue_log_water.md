# Data issue log - water production (data sintetis)

Seluruh data FIKTIF, dibuat dengan `scripts/generate_water_production.py` (seed 2225).

## water_volume_2025.xlsx: volume harian (m³/hari)
- 12 sheet bulanan; tiga baris judul, header di baris 5, data mulai baris 6, baris `TOTAL` (rumus), blok tanda tangan
- Kolom: Date, Raw Water Consumption, Pretreatment Production, Transfer to Forebay, Potable Water Production,
  Demin Water Production, Demin Transfer, Transfer Industrial Waste Water, Transfer Coal Contained,
  Reused Water Transfer, Remarks (Inggris, sesekali)
- Masalah: 4 angka per sheet bertipe teks dengan koma desimal (total 48). Tidak ada sel kosong.
- Baris `TOTAL` mengabaikan sel teks, jadi totalnya bisa lebih kecil dari total sebenarnya.

Dihitung sendiri (tidak ada di file mentah):
- Sludge dan backwash GVF = Raw Water - Pretreatment Production
- Others = Pretreatment Production - Transfer to Forebay - Potable - Demin Production
- Demin Others = Demin Production - Demin Transfer
- Total Transfer to Equalizing Pond = Transfer IWWT + Transfer Coal Contained
- Additional IWWT = Total Transfer to Equalizing Pond - Reused Water Transfer (bisa negatif)

## water_cost_2025.xlsx: biaya bulanan (USD), format lebar
- Satu sheet `Cost Report`; baris 4 header bulan (Jan-Dec) + TOTAL + AVR, baris 5 satuan, baris 6 kurs
- Tiga blok produk bertumpuk (CLEAN WATER, DEMIN WATER, REUSED WATER), tiap blok punya baris `TOTAL ... COST`
- Nama item diawali dua spasi (indentasi), seperti laporan asli
- Masalah: 8 angka bertipe teks dengan koma desimal (total 8). Kolom TOTAL, AVR, dan baris subtotal
  mengabaikan sel teks.

Biaya per m³ dihitung sendiri = biaya bulanan / volume bulanan dari file volume, dengan volume dasar:
- Clean water = Pretreatment Production
- Demin water = Demin Water Production
- Reused water = Total Transfer to Equalizing Pond
Biaya Clean Water Consumed pada blok demin = volume demin x biaya produksi clean water per m³ bulan itu.

## Kunci jawaban
- `clean/fact_water_volume.csv`: volume harian + kolom turunan
- `clean/fact_water_cost.csv`: biaya per produk, komponen, bulan (format panjang)
- `clean/water_cost_per_m3.csv`: biaya per m³ per produk per bulan. Rata-rata tahunan (USD/m³): Clean Water 0.195, Demin Water 0.587, Reused Water 0.200
- Lokasi sel bertipe teks: `docs/data_issue_register_water.csv`