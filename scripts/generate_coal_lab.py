"""
Generator data sintetis: coal_lab_analysis (hasil laboratorium batubara PLTU fiktif).

Syarat: jalankan generate_generation_log.py lebih dulu (skrip ini membaca clean/fact_generation.csv
dan clean/daily_coal_quality_driver.csv supaya GCV & moisture as fired nyambung dengan generation log).

Isi workbook mentah (basis as received / ar), 12 sheet bulanan:
  - As Received : satu sampel per kedatangan tongkang (barge)
  - As Fired    : satu sampel komposit harian (pembangkit), GCV dan Total Moisture = driver generation_log

Output:
  raw/coal_lab/coal_lab_analysis_2025.xlsx
  clean/fact_coal_quality.csv       -> kunci jawaban
  clean/barge_schedule.csv          -> jadwal kedatangan tongkang (internal; menentukan tanggal sampel As Received)
  docs/data_issue_log_coal_lab.md, docs/data_issue_register_coal_lab.csv

Semua data FIKTIF.
"""
from pathlib import Path
from datetime import date
import calendar

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill

# ======================= PARAMETER =======================
SEED = 2125
YEAR = 2025
LAB = "LABORATORIUM BATUBARA PLTU CONTOH (fiktif)"

GCV_BARGE = (3380, 3500)          # kcal/kg ar
GCV_FIRED = (3300, 3450)          # kcal/kg ar (sama dengan driver generation_log)
TM_RANGE = (37.0, 43.0)           # % ar
BARGE_TM_OFFSET = -0.8            # moisture tongkang sedikit lebih rendah dari as fired (stockpile menyerap air)
BARGE_GCV_OFFSET = 35             # GCV tongkang sedikit lebih tinggi dari as fired

# Jadwal tongkang (dipakai juga oleh coal_receiving nanti)
START_STOCK_TON = 55000
REORDER_BELOW_TON = 40000
BARGE_SIZES = [7000, 7500, 8000, 8500, 9000]

# Masalah data per sheet (per bulan)
N_TEXT_DATE = 3                   # tanggal tersimpan sebagai teks dd-mm-yyyy
N_COMMA = 4                       # angka tersimpan sebagai teks dengan koma desimal
TYPE_VARIANT_SHARE = 0.10         # porsi baris dengan penulisan Sample Type tidak konsisten
N_DUPLICATE = 1                   # baris ganda (salin persis) per sheet

# ======================= PATH =======================
ROOT = Path(__file__).resolve().parent.parent
RAW_DIR = ROOT / "raw" / "coal_lab"
CLEAN_DIR = ROOT / "clean"
DOCS_DIR = ROOT / "docs"
for p in (RAW_DIR, CLEAN_DIR, DOCS_DIR):
    p.mkdir(parents=True, exist_ok=True)

rng = np.random.default_rng(SEED)
fact = pd.read_csv(CLEAN_DIR / "fact_generation.csv")
drv = pd.read_csv(CLEAN_DIR / "daily_coal_quality_driver.csv")
cons = fact.groupby("Date").Coal_Ton.sum()                # konsumsi batubara harian (2 unit)
dates = [date.fromisoformat(d) for d in drv.Date]

# ======================= 1. JADWAL TONGKANG =======================
stock, barges, stock_track = float(START_STOCK_TON), [], []
for d in dates:
    stock -= float(cons[d.isoformat()])
    wet = d.month in (11, 12, 1, 2, 3, 4)
    arrivals = 1 if (stock < REORDER_BELOW_TON and rng.random() < (0.75 if wet else 0.92)) else 0
    if stock < 22000:
        arrivals = max(arrivals, 1) + (1 if rng.random() < 0.5 else 0)
    for _ in range(arrivals):
        qty = int(rng.choice(BARGE_SIZES))
        barges.append((d, qty))
        stock += qty
    stock_track.append(stock)
assert min(stock_track) > 0, "stok batubara negatif; ubah parameter jadwal tongkang"
sched = pd.DataFrame([(f"BRG-{YEAR}-{i + 1:03d}", d.isoformat(), q) for i, (d, q) in enumerate(barges)],
                     columns=["Barge_ID", "Arrival_Date", "Quantity_Ton"])
sched.to_csv(CLEAN_DIR / "barge_schedule.csv", index=False)


# ======================= 2. KUALITAS BATUBARA =======================
def composition(tm, gcv):
    ash = round(float(np.clip(rng.normal(4.5, 0.6), 3.0, 6.0)), 2)
    sulfur = round(float(np.clip(rng.normal(0.20, 0.05), 0.10, 0.35)), 2)
    carbon = round(float(np.clip(38.2 + (gcv - 3300) * 0.02 + rng.normal(0, 0.35), 38.0, 42.0)), 2)
    combustible = 100 - tm - ash
    vm = round(float(rng.normal(0.55, 0.012)) * combustible, 2)
    fc = round(100 - tm - ash - vm, 2)               # proximate selalu berjumlah 100
    return ash, vm, fc, sulfur, carbon


samples = []
for i, (d, _q) in enumerate(barges):
    doy = d.timetuple().tm_yday
    tm_mean = 40.2 + 1.9 * np.cos(2 * np.pi * (doy - 20) / 365) + BARGE_TM_OFFSET
    tm = round(float(np.clip(tm_mean + rng.normal(0, 0.7), *TM_RANGE)), 1)
    gcv = int(round(float(np.clip(3375 - 22 * (tm - 40) + BARGE_GCV_OFFSET + rng.normal(0, 12), *GCV_BARGE))))
    ash, vm, fc, s, c = composition(tm, gcv)
    samples.append(dict(Sample_ID=f"AR-{YEAR}-{i + 1:03d}", Sample_Date=d, Sample_Type="As Received",
                        TM=tm, Ash=ash, VM=vm, FC=fc, Sulfur=s, Carbon=c, GCV=gcv))
for r in drv.itertuples():
    d = date.fromisoformat(r.Date)
    tm, gcv = float(r.Total_Moisture_pct_ar), int(r.GCV_ar_as_fired_kcal_kg)
    ash, vm, fc, s, c = composition(tm, gcv)
    samples.append(dict(Sample_ID=f"AF-{d:%Y%m%d}", Sample_Date=d, Sample_Type="As Fired",
                        TM=tm, Ash=ash, VM=vm, FC=fc, Sulfur=s, Carbon=c, GCV=gcv))

clean = pd.DataFrame(samples)
clean["_o"] = clean.Sample_Type.map({"As Received": 0, "As Fired": 1})
clean = clean.sort_values(["Sample_Date", "_o", "Sample_ID"]).drop(columns="_o").reset_index(drop=True)
out = clean.rename(columns={"TM": "Total_Moisture_pct_ar", "Ash": "Ash_pct_ar", "VM": "Volatile_Matter_pct_ar",
                            "FC": "Fixed_Carbon_pct_ar", "Sulfur": "Total_Sulfur_pct_ar",
                            "Carbon": "Carbon_pct_ar", "GCV": "GCV_kcal_kg_ar"}).copy()
out["Sample_Date"] = out.Sample_Date.map(lambda x: x.isoformat())
out.to_csv(CLEAN_DIR / "fact_coal_quality.csv", index=False)

# ======================= 3. WORKBOOK MENTAH =======================
F = "Arial"
f_base, f_bold = Font(name=F, size=10), Font(name=F, size=10, bold=True)
f_title = Font(name=F, size=12, bold=True)
f_hdr = Font(name=F, size=10, bold=True, color="FFFFFF")
fill_hdr = PatternFill("solid", start_color="1F3864")
thin = Side(style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
center = Alignment(horizontal="center", vertical="center", wrap_text=True)

HEADERS = ["Sample ID", "Sample Date", "Sample Type", "Total Moisture (% ar)", "Ash (% ar)",
           "Volatile Matter (% ar)", "Fixed Carbon (% ar)", "Total Sulfur (% ar)", "Carbon (% ar)",
           "GCV (kcal/kg, ar)"]
NUM_KEYS = ["TM", "Ash", "VM", "FC", "Sulfur", "Carbon"]          # kolom 4-9
KEY_COL = {"TM": 4, "Ash": 5, "VM": 6, "FC": 7, "Sulfur": 8, "Carbon": 9, "GCV": 10}
KEY_HEAD = {k: HEADERS[v - 1] for k, v in KEY_COL.items()}
FMT = {"TM": "0.0", "Ash": "0.00", "VM": "0.00", "FC": "0.00", "Sulfur": "0.00", "Carbon": "0.00", "GCV": "0"}
TYPE_VARIANTS = {"As Received": ["AR", "as received", "As-Received"], "As Fired": ["AF", "as fired", "As-Fired"]}
MONTH_ID = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus",
            "September", "Oktober", "November", "Desember"]
MONTH_SHORT = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"]
FILE = f"coal_lab_analysis_{YEAR}.xlsx"
register = []

wb = Workbook()
wb.remove(wb.active)
clean["Month"] = clean.Sample_Date.map(lambda x: x.month)

for m in range(1, 13):
    sub = clean[clean.Month == m].reset_index(drop=True)
    n = len(sub)
    rows = [dict(rec, flags={}) for rec in sub.to_dict("records")]

    for i in rng.choice(n, size=N_TEXT_DATE, replace=False):
        rows[int(i)]["flags"]["date"] = "text_date"
    used = set()
    while len(used) < N_COMMA:
        used.add((int(rng.integers(n)), NUM_KEYS[int(rng.integers(len(NUM_KEYS)))]))
    for i, k in used:
        rows[i]["flags"][k] = "comma"
    for i in rng.choice(n, size=int(round(TYPE_VARIANT_SHARE * n)), replace=False):
        rows[int(i)]["flags"]["type"] = "type_variant"
        rows[int(i)]["type_written"] = TYPE_VARIANTS[rows[int(i)]["Sample_Type"]][int(rng.integers(3))]

    # baris ganda (salinan persis) ditaruh di posisi acak setelah baris aslinya
    dup_src = [int(i) for i in rng.choice(n, size=N_DUPLICATE, replace=False)]
    final = [dict(r, is_dup=False) for r in rows]
    for src in dup_src:
        pos = int(rng.integers(src + 1, len(final) + 1))
        final.insert(pos, dict(rows[src], is_dup=True))

    ws = wb.create_sheet(f"{MONTH_SHORT[m - 1]} {YEAR}")
    ws["A1"] = LAB
    ws["A1"].font = f_title
    ws["A2"] = f"HASIL ANALISIS BATUBARA - Periode: {MONTH_ID[m - 1]} {YEAR}"
    ws["A2"].font = f_bold
    ws["A3"] = "Basis analisis: as received (ar)"
    ws["A3"].font = Font(name=F, size=9, italic=True)
    for r in (1, 2, 3):
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(HEADERS))
    for c, h in enumerate(HEADERS, 1):
        cell = ws.cell(row=5, column=c, value=h)
        cell.font, cell.fill, cell.border, cell.alignment = f_hdr, fill_hdr, border, center
    ws.row_dimensions[5].height = 32

    for k, rec in enumerate(final):
        r = 6 + k
        fl = rec["flags"]
        written = {}
        stype = rec["Sample_Type"]
        if "type" in fl:
            stype = rec["type_written"]
        written[3] = stype
        written[1] = rec["Sample_ID"]
        written[2] = rec["Sample_Date"].strftime("%d-%m-%Y") if "date" in fl else rec["Sample_Date"]
        for key in NUM_KEYS + ["GCV"]:
            v = rec[key]
            if fl.get(key) == "comma":
                written[KEY_COL[key]] = f"{float(v):.{1 if key == 'TM' else 2}f}".replace(".", ",")
            else:
                written[KEY_COL[key]] = int(v) if key == "GCV" else float(v)
        for c in range(1, len(HEADERS) + 1):
            cell = ws.cell(row=r, column=c, value=written.get(c))
            cell.font, cell.border = f_base, border
            if c == 2 and not isinstance(written[2], str):
                cell.number_format = "dd-mmm-yy"
                cell.alignment = Alignment(horizontal="center")
            elif c >= 4:
                cell.alignment = Alignment(horizontal="right")
        for key in NUM_KEYS + ["GCV"]:
            if not isinstance(written[KEY_COL[key]], str):
                ws.cell(row=r, column=KEY_COL[key]).number_format = FMT[key]

        if rec["is_dup"]:
            register.append(dict(File=FILE, Sheet=ws.title, Cell=f"A{r}", Sample_ID=rec["Sample_ID"],
                                 Column="(seluruh baris)", Issue="Baris ganda (salinan persis)",
                                 Clean_Value="", Recovery="Hapus duplikat"))
            continue
        for key, kind in fl.items():
            if kind == "comma":
                register.append(dict(File=FILE, Sheet=ws.title, Cell=f"{chr(64 + KEY_COL[key])}{r}",
                                     Sample_ID=rec["Sample_ID"], Column=KEY_HEAD[key],
                                     Issue="Angka tersimpan sebagai teks (koma desimal)", Clean_Value=rec[key],
                                     Recovery="Ganti koma dengan titik / Change Type Using Locale Indonesian"))
            elif kind == "text_date":
                register.append(dict(File=FILE, Sheet=ws.title, Cell=f"B{r}", Sample_ID=rec["Sample_ID"],
                                     Column="Sample Date", Issue="Tanggal tersimpan sebagai teks (dd-mm-yyyy)",
                                     Clean_Value=rec["Sample_Date"].isoformat(),
                                     Recovery="Change Type Using Locale Indonesian ke Date"))
            elif kind == "type_variant":
                register.append(dict(File=FILE, Sheet=ws.title, Cell=f"C{r}", Sample_ID=rec["Sample_ID"],
                                     Column="Sample Type", Issue="Penulisan Sample Type tidak konsisten",
                                     Clean_Value=rec["Sample_Type"], Recovery='Replace Values ke "As Received" / "As Fired"'))

    last = 6 + len(final) - 1
    ws.cell(row=last + 2, column=1, value="Dianalisis oleh: Analis Laboratorium").font = f_base
    ws.cell(row=last + 3, column=1, value="Disetujui oleh: Kepala Laboratorium").font = f_base
    widths = [16, 13, 14, 14, 11, 14, 14, 14, 12, 14]
    for c, w in enumerate(widths, 1):
        ws.column_dimensions[chr(64 + c)].width = w
    ws.freeze_panes = "A6"

wb.save(RAW_DIR / FILE)
reg = pd.DataFrame(register)
reg.to_csv(DOCS_DIR / "data_issue_register_coal_lab.csv", index=False)

# ======================= 4. DOKUMEN =======================
ar, af = clean[clean.Sample_Type == "As Received"], clean[clean.Sample_Type == "As Fired"]
counts = reg.groupby("Issue").size()
lines = [
    "# Data issue log - coal_lab_analysis (data sintetis)",
    "",
    f"Seluruh data FIKTIF dan dibuat dengan `scripts/generate_coal_lab.py` (seed {SEED}).",
    "",
    "## Isi workbook",
    f"- `{FILE}`, 12 sheet bulanan (`Jan {YEAR}` ... `Des {YEAR}`), basis **as received (ar)**",
    "- Tiga baris judul di atas tabel, baris kosong, lalu header satu tingkat di baris 5; blok tanda tangan di bawah tabel",
    f"- **As Received**: {len(ar)} sampel, satu per kedatangan tongkang",
    f"- **As Fired**: {len(af)} sampel, satu komposit per hari; GCV dan Total Moisture",
    "  sama dengan nilai yang dipakai untuk menghitung konsumsi batubara di generation_log",
    "",
    "Kolom: Sample ID, Sample Date, Sample Type, Total Moisture, Ash, Volatile Matter, Fixed Carbon,",
    "Total Sulfur, Carbon (semua % ar), GCV (kcal/kg, ar).",
    "",
    "## Rentang nilai (kunci jawaban)",
    "| Parameter | As Received | As Fired |",
    "|---|---|---|",
    f"| GCV (kcal/kg) | {ar.GCV.min()} - {ar.GCV.max()} (rata-rata {ar.GCV.mean():.0f}) | {af.GCV.min()} - {af.GCV.max()} (rata-rata {af.GCV.mean():.0f}) |",
    f"| Total Moisture (%) | {ar.TM.min():.1f} - {ar.TM.max():.1f} (rata-rata {ar.TM.mean():.1f}) | {af.TM.min():.1f} - {af.TM.max():.1f} (rata-rata {af.TM.mean():.1f}) |",
    f"| Ash (%) | {ar.Ash.min():.2f} - {ar.Ash.max():.2f} | {af.Ash.min():.2f} - {af.Ash.max():.2f} |",
    f"| Total Sulfur (%) | {ar.Sulfur.min():.2f} - {ar.Sulfur.max():.2f} | {af.Sulfur.min():.2f} - {af.Sulfur.max():.2f} |",
    f"| Carbon (%) | {ar.Carbon.min():.2f} - {ar.Carbon.max():.2f} | {af.Carbon.min():.2f} - {af.Carbon.max():.2f} |",
    "",
    "Total Moisture + Ash + Volatile Matter + Fixed Carbon = 100% pada setiap sampel.",
    "Tidak ada sel kosong atau `N/A` pada parameter analisis.",
    "",
    "## Masalah yang ditanam",
    f"| Masalah | Jumlah per sheet | Total |",
    f"|---|---|---|",
    f"| Tanggal tersimpan sebagai teks `dd-mm-yyyy` | {N_TEXT_DATE} | {int(counts.get('Tanggal tersimpan sebagai teks (dd-mm-yyyy)', 0))} |",
    f"| Angka tersimpan sebagai teks dengan koma desimal | {N_COMMA} | {int(counts.get('Angka tersimpan sebagai teks (koma desimal)', 0))} |",
    f"| Sample Type ditulis tidak konsisten (`AR`, `as received`, `As-Fired`, dst.) | sekitar {int(TYPE_VARIANT_SHARE * 100)}% baris | {int(counts.get('Penulisan Sample Type tidak konsisten', 0))} |",
    f"| Baris ganda (salinan persis) | {N_DUPLICATE} | {int(counts.get('Baris ganda (salinan persis)', 0))} |",
    "",
    "Lokasi sel ada di `docs/data_issue_register_coal_lab.csv`. Semua masalah bisa dipulihkan tanpa menebak:",
    "konversi dengan locale Indonesia, penyeragaman teks, dan hapus duplikat.",
    "",
    "## File pendukung",
    f"- `clean/fact_coal_quality.csv`: kunci jawaban ({len(clean)} sampel unik)",
]
(DOCS_DIR / "data_issue_log_coal_lab.md").write_text("\n".join(lines), encoding="utf-8")
print(f"Selesai: {len(clean)} sampel ({len(ar)} AR, {len(af)} AF), {len(sched)} tongkang, {len(reg)} sel bermasalah")
