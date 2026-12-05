# Data issue log - coal_lab_analysis (data sintetis)

Seluruh data FIKTIF dan dibuat dengan `scripts/generate_coal_lab.py` (seed 2125).

## Isi workbook
- `coal_lab_analysis_2025.xlsx`, 12 sheet bulanan (`Jan 2025` ... `Des 2025`), basis **as received (ar)**
- Tiga baris judul di atas tabel, baris kosong, lalu header satu tingkat di baris 5; blok tanda tangan di bawah tabel
- **As Received**: 170 sampel, satu per kedatangan tongkang
- **As Fired**: 365 sampel, satu komposit per hari; GCV dan Total Moisture
  sama dengan nilai yang dipakai untuk menghitung konsumsi batubara di generation_log

Kolom: Sample ID, Sample Date, Sample Type, Total Moisture, Ash, Volatile Matter, Fixed Carbon,
Total Sulfur, Carbon (semua % ar), GCV (kcal/kg, ar).

## Rentang nilai (kunci jawaban)
| Parameter | As Received | As Fired |
|---|---|---|
| GCV (kcal/kg) | 3380 - 3500 (rata-rata 3423) | 3300 - 3450 (rata-rata 3372) |
| Total Moisture (%) | 37.0 - 42.8 (rata-rata 39.5) | 37.0 - 43.0 (rata-rata 40.2) |
| Ash (%) | 3.16 - 6.00 | 3.00 - 6.00 |
| Total Sulfur (%) | 0.10 - 0.32 | 0.10 - 0.35 |
| Carbon (%) | 39.27 - 42.00 | 38.00 - 41.74 |

Total Moisture + Ash + Volatile Matter + Fixed Carbon = 100% pada setiap sampel.
Tidak ada sel kosong atau `N/A` pada parameter analisis.

## Masalah yang ditanam
| Masalah | Jumlah per sheet | Total |
|---|---|---|
| Tanggal tersimpan sebagai teks `dd-mm-yyyy` | 3 | 36 |
| Angka tersimpan sebagai teks dengan koma desimal | 4 | 48 |
| Sample Type ditulis tidak konsisten (`AR`, `as received`, `As-Fired`, dst.) | sekitar 10% baris | 50 |
| Baris ganda (salinan persis) | 1 | 12 |

Lokasi sel ada di `docs/data_issue_register_coal_lab.csv`. Semua masalah bisa dipulihkan tanpa menebak:
konversi dengan locale Indonesia, penyeragaman teks, dan hapus duplikat.

## File pendukung
- `clean/fact_coal_quality.csv`: kunci jawaban (535 sampel unik)