# Data issue log - generation_log (data sintetis)

Seluruh data FIKTIF dan dibuat dengan `scripts/generate_generation_log.py` (seed 2025).

## Kolom di file mentah (per unit)
Gross Generation (MWh), Net Generation (MWh), Coal Consumption (ton), Steam Production (ton),
Operating Hours (h), Remarks.

Yang **tidak** ada di file mentah dan dihitung sendiri:
- Auxiliary Power = Gross - Net
- Average Load (MW) = Gross / Operating Hours
- Steam Ratio = Steam Production / Gross Generation (rentang 3,0 - 3,3 ton/MWh)
- Net heat rate, specific coal consumption, capacity factor

## Struktur laporan
- 12 file, satu per bulan, sheet `Daily Report`
- 4 baris judul/metadata di atas tabel, lalu baris kosong
- Header dua tingkat (baris 6-7) dengan sel merge `Unit 1` / `Unit 2`
- Baris `TOTAL` dan `RATA-RATA` (rumus) di bawah tabel, lalu blok tanda tangan
- Bulan Juli: urutan kolom `Coal Consumption` dan `Steam Production` tertukar

## Isi sel
- Pada hari operasi, Gross, Net, Coal Consumption, Steam Production, dan Operating Hours **selalu terisi**.
- Saat shutdown atau trip sehari penuh (22 baris unit-hari), keempat kolom produksi ditulis `-`
  dan Operating Hours = 0.
- Angka bertipe teks dengan koma desimal (mis. `2145,6`): 3 sel per file, total 36 sel.
  Daftar lokasinya ada di `docs/data_issue_register.csv`.
- Baris `TOTAL` dan `RATA-RATA` mengabaikan sel teks dan `-`, jadi total laporan bisa lebih kecil
  daripada total sebenarnya.

## Kunci jawaban (`clean/fact_generation.csv`)
- 730 baris (365 hari x 2 unit)
- Kolom turunan (Aux, Aux %, Average Load, Steam Ratio, Net Heat Rate) disertakan untuk mencocokkan hasil hitunganmu
- Steam ratio: 3.008 - 3.295 ton/MWh (rata-rata 3.170)
- Shutdown terjadwal: Unit 1 = 8 hari, Unit 2 = 9 hari; gangguan acak: 6 kejadian per unit