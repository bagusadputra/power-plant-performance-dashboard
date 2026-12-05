# Catatan data mentah: emissions_cems_2025.xlsx (FIKTIF)

## Isi file
- 2 sheet (Unit 1, Unit 2), 365 baris harian per sheet, header di baris 5, data mulai baris 6
- Kolom: Date, SO2, NOx, Particulate (mg/Nm3), O2 (%), Flue Gas Flow (Nm3/h), Remarks
- Tidak ada kolom Unit di dalam sheet; unit ada di nama sheet dan judul
- CEMS tidak dipakai untuk CO2 (CO2 dihitung lewat Metode-3 dari data batubara dan unburned carbon)

## Isu yang sengaja ada
- 22 baris unit shutdown seharian: semua kolom '-' (teks)
- 6 hari kalibrasi CEMS (3 per unit): semua kolom 'N/A' (teks), Remarks 'CEMS calibration'
- 8 angka bertipe teks dengan koma desimal (4 per sheet)
- Baris 'RATA-RATA' (rumus AVERAGE, mengabaikan teks) dan baris 'Baku mutu' di bawah data, lalu tanda tangan
- Hari unit trip sebagian: rata-rata jam operasi, Remarks 'Unit tripped - partial day average'

## Hubungan antar angka (kunci jawaban: clean/fact_emissions_cems.csv)
- SO2 mengikuti Total Sulfur (% ar) batubara as fired pada tanggal itu, dikurangi efisiensi desulfurisasi
- NOx naik dengan beban unit; O2 naik saat beban rendah
- Flue gas flow dari pemakaian batubara per jam operasi, GCV as fired, dan O2
- Hari melewati baku mutu: SO2 12, NOx 1, Particulate 5 hari-unit

## Ukuran yang bisa dibuat
- Rata-rata konsentrasi ditimbang jam operasi, hari melewati baku mutu, persentase kepatuhan
- Beban emisi (ton) = konsentrasi x flue gas flow x jam operasi / 10^9; intensitas (kg per MWh gross)