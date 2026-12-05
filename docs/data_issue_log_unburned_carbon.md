# Catatan data mentah: unburned_carbon_2025.xlsx (FIKTIF)

## Isi file
- Satu sheet setahun, header di baris 5, data mulai baris 6 (314 baris unik + duplikat)
- Sampel Senin, Rabu, Jumat per unit: 157 hari x 2 unit = 314 baris unik
- Kolom: Sample ID, Sample Date, Unit, Fly Ash UBC (%), Bottom Ash UBC (%), Remarks
- Cub di rumus Metode-3 adalah satu angka rata-rata; pembagian fly ash / bottom ash ditentukan sendiri (asumsi, bukan dari pedoman)

## Isu yang sengaja ada
- 3 baris duplikat (Sample ID ganda, isi sama)
- Penulisan Unit tidak seragam (90 baris): 'Unit 1', 'Unit-1', 'U1', 'unit 1 ' (spasi di akhir)
- 10 angka bertipe teks dengan koma desimal
- 11 baris jadwal sampel saat unit shutdown: kedua nilai '-' (teks), Remarks 'Unit shutdown - no sample'
- 4 baris dengan catatan 'Repeat analysis - suspected contamination' (nilai tetap dipakai)
- Baris tanda tangan di bawah data

## Hubungan antar angka (kunci jawaban: clean/fact_unburned_carbon.csv)
- Fly ash UBC naik saat beban unit rendah dan GCV batubara turun; bottom ash UBC sekitar 2,4 kali fly ash
- Bottom ash UBC selalu lebih tinggi dari fly ash

## Pemakaian di Metode-3 (Pedoman IGRK Pembangkit 2018, hlm. 32)
- E_CO2 = F_BB x {Car - (Aar x Cub)} x 44/12
- Car = Carbon (% ar), Aar = Ash (% ar) dari Fact_CoalQuality (As Fired), F_BB dari Fact_Generation
- Cub: pilih fly ash saja, atau gabungan fly ash dan bottom ash dengan pembagian sebagai parameter