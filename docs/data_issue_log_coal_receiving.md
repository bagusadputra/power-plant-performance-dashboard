# Catatan data mentah: coal_receiving_2025.xlsx (FIKTIF)

## Isi file
- Satu sheet setahun, header di baris 5, data mulai baris 6, 365 baris harian
- Kolom: Date, Coal Received (ton), Coal Transfer to Bunker (ton), Coal Handling Electricity (kWh), Closing Stock (ton), Remarks
- Coal Consumption tidak ada di file ini; ambil dari Fact_Generation (jumlahkan Unit 1 + Unit 2 per tanggal)

## Isu yang sengaja ada
- Baris subtotal bulanan ('TOTAL Jan 2025', dst) di tengah data: 12 baris, harus dibuang (filter kolom Date)
- Baris 'TOTAL 2025', baris kosong, dan tanda tangan di bagian bawah
- 21 sel angka bertipe teks dengan koma desimal (Received, Transfer, Closing Stock)
- 9 hari tanpa penerimaan ditulis '-' pada Coal Received (harus jadi 0)
- Angka subtotal di Excel melewatkan sel teks, jadi nilainya lebih kecil dari total sebenarnya
- Remarks bahasa Inggris, banyak yang kosong

## Hubungan antar angka (kunci jawaban: clean/fact_coal_receiving.csv)
- Closing Stock = stok kemarin + Received - Transfer + Stock Adjustment (adj kecil, rata-rata 0)
- Transfer mendekati Coal Consumption harian (selisih = perubahan level bunker)
- kWh per ton transfer sekitar 1,2 - 1,4 pada hari normal; lebih tinggi saat transfer rendah (shutdown unit)

## Ukuran yang bisa dibuat
- Coal Received, Coal Transfer, Closing Stock (nilai akhir periode), Days of Stock = Closing Stock / rata-rata Coal Consumption harian
- Stock Adjustment = Closing - (Opening + Received - Transfer)
- Electricity per Coal Transfer (kWh/ton) = sum kWh / sum Transfer (jumlah dibagi jumlah, bukan rata-rata harian)