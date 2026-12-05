"""
Generator data sintetis: hasil analisa unburned carbon (UBC) di abu PLTU fiktif 2 x 100 MW.

Syarat: jalankan generate_generation_log.py dan generate_coal_lab.py lebih dulu
(UBC dibuat mengikuti beban unit dan GCV batubara pada tanggal sampel).

File mentah:
  raw/unburned_carbon/unburned_carbon_2025.xlsx -> satu sheet setahun, sampel 3x seminggu (Sen, Rab, Jum) per unit

Kolom: Sample ID | Sample Date | Unit | Fly Ash UBC (%) | Bottom Ash UBC (%) | Remarks

Kegunaan: Cub pada rumus Metode-3 Pedoman IGRK Pembangkit 2018:
  E_CO2 = F_BB x {Car - (Aar x Cub)} x 44/12
(Cub = unburned carbon rata-rata, %; Car dan Aar dari coal lab as received.)

Aturan data:
  - Fly ash UBC sekitar 1 - 4,5 %, bottom ash UBC sekitar 3 - 11 % (bottom ash selalu lebih tinggi)
  - UBC naik saat beban unit rendah dan saat GCV batubara turun
  - Hari jadwal sampel saat unit shutdown seharian: nilai '-', Remarks 'Unit shutdown - no sample'

Output kunci jawaban:
  clean/fact_unburned_carbon.csv
  docs/data_issue_log_unburned_carbon.md, docs/data_issue_register_unburned_carbon.csv

Semua data FIKTIF.
"""
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

# ======================= PARAMETER =======================
SEED = 2625
YEAR = 2025
PLANT = "PLTU CONTOH 2 x 100 MW (fiktif)"
SAMPLE_WEEKDAYS = (0, 2, 4)     # Senin, Rabu, Jumat
FLY_BASE, FLY_LOAD_SLOPE, FLY_GCV_SLOPE, FLY_SD = 1.9, 6.0, 0.010, 0.35
FLY_RANGE = (0.8, 4.8)
BOT_RATIO, BOT_SD, BOT_RANGE = 2.4, 0.8, (3.0, 11.0)
N_COMMA = 10                    # angka bertipe teks (koma desimal)
N_DUP = 3                       # baris duplikat
N_REPEAT = 4                    # sampel dengan catatan analisa ulang
UNIT_VARIANTS = [("Unit 1", "Unit 2"), ("Unit-1", "Unit-2"), ("U1", "U2"), ("unit 1 ", "unit 2 ")]
UNIT_PROB = [0.70, 0.10, 0.10, 0.10]

ROOT = Path(__file__).resolve().parent.parent
RAW_DIR = ROOT / "raw" / "unburned_carbon"
CLEAN_DIR = ROOT / "clean"
DOCS_DIR = ROOT / "docs"
for p in (RAW_DIR, CLEAN_DIR, DOCS_DIR):
    p.mkdir(parents=True, exist_ok=True)

rng = np.random.default_rng(SEED)

# ======================= 1. DRIVER (generation_log + coal lab) =======================
gen = pd.read_csv(CLEAN_DIR / "fact_generation.csv")
cq = pd.read_csv(CLEAN_DIR / "fact_coal_quality.csv", keep_default_na=False)
gcv = cq[cq.Sample_Type == "As Fired"].set_index("Sample_Date").GCV_kcal_kg_ar

# ======================= 2. SAMPEL =======================
rows = []
dates = pd.date_range(f"{YEAR}-01-01", f"{YEAR}-12-31")
for d in dates:
    if d.weekday() not in SAMPLE_WEEKDAYS:
        continue
    ds = d.date().isoformat()
    for u in (1, 2):
        g = gen[(gen.Date == ds) & (gen.Unit == f"Unit {u}")].iloc[0]
        rec = dict(Sample_ID=f"UBC-{d:%Y%m%d}-U{u}", Sample_Date=ds, Unit=f"Unit {u}",
                   Avg_Load_MW=float(g.Avg_Load_MW), GCV_AF=float(gcv[ds]))
        if g.Operating_Hours == 0:
            rec.update(Status="Shutdown", Fly_Ash_UBC_pct=np.nan, Bottom_Ash_UBC_pct=np.nan,
                       Remarks="Unit shutdown - no sample")
        else:
            lf = float(g.Avg_Load_MW) / 100.0
            fly = FLY_BASE + FLY_LOAD_SLOPE * (0.90 - lf) + FLY_GCV_SLOPE * (3375 - rec["GCV_AF"]) + rng.normal(0, FLY_SD)
            fly = round(float(np.clip(fly, *FLY_RANGE)), 2)
            bot = round(float(np.clip(fly * BOT_RATIO + rng.normal(0, BOT_SD), *BOT_RANGE)), 2)
            rec.update(Status="Sampled", Fly_Ash_UBC_pct=fly, Bottom_Ash_UBC_pct=bot, Remarks="")
        rows.append(rec)
key = pd.DataFrame(rows)
samp_idx = key.index[key.Status == "Sampled"].to_numpy()
for i in rng.choice(samp_idx, size=N_REPEAT, replace=False):
    key.loc[i, "Remarks"] = "Repeat analysis - suspected contamination"
key.drop(columns=["GCV_AF"]).to_csv(CLEAN_DIR / "fact_unburned_carbon.csv", index=False)

# ======================= 3. FILE EXCEL MENTAH =======================
F = "Calibri"
f_base, f_bold = Font(name=F, size=10), Font(name=F, size=10, bold=True)
f_title = Font(name=F, size=12, bold=True)
f_hdr = Font(name=F, size=10, bold=True, color="FFFFFF")
fill_hdr = PatternFill("solid", fgColor="1F4E78")
side = Side(style="thin", color="999999")
border = Border(left=side, right=side, top=side, bottom=side)
center = Alignment(horizontal="center", vertical="center", wrap_text=True)

HEAD = ["Sample ID", "Sample Date", "Unit", "Fly Ash UBC (%)", "Bottom Ash UBC (%)", "Remarks"]
FILE = f"unburned_carbon_{YEAR}.xlsx"

# susunan baris mentah: duplikat disisipkan tepat setelah baris aslinya
order = list(key.index)
dup_src = rng.choice(samp_idx, size=N_DUP, replace=False)
raw_rows = []
for i in order:
    raw_rows.append((i, False))
    if i in dup_src:
        raw_rows.append((i, True))

cand = [(k, c) for k, (i, is_dup) in enumerate(raw_rows) if not is_dup and key.loc[i, "Status"] == "Sampled" for c in (4, 5)]
pick = rng.choice(len(cand), size=N_COMMA, replace=False)
comma = {cand[int(p)] for p in pick}
var_idx = rng.choice(len(UNIT_VARIANTS), size=len(key), p=UNIT_PROB)
register = []

wb = Workbook()
ws = wb.active
ws.title = f"UBC Analysis {YEAR}"
ws["A1"] = f"LAPORAN ANALISA UNBURNED CARBON ABU BATUBARA - {PLANT}"
ws["A1"].font = f_title
ws["A2"] = f"Laboratorium Batubara & Abu | Periode: Januari - Desember {YEAR} | Satuan: % (basis kering)"
ws["A2"].font = f_bold
ws["A3"] = "Metode uji: loss on ignition (LOI) | Jadwal sampel: Senin, Rabu, Jumat per unit"
ws["A3"].font = Font(name=F, size=9, italic=True)
for r in (1, 2, 3):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(HEAD))
for c, h in enumerate(HEAD, 1):
    cell = ws.cell(row=5, column=c, value=h)
    cell.font, cell.fill, cell.border, cell.alignment = f_hdr, fill_hdr, border, center
ws.row_dimensions[5].height = 32

r = 6
for k, (i, is_dup) in enumerate(raw_rows):
    rec = key.loc[i]
    u = int(rec.Unit[-1])
    ulabel = UNIT_VARIANTS[var_idx[i]][u - 1]
    d = pd.Timestamp(rec.Sample_Date).date()
    vals = [rec.Sample_ID, d, ulabel]
    for c in (4, 5):
        v = rec.Fly_Ash_UBC_pct if c == 4 else rec.Bottom_Ash_UBC_pct
        if rec.Status == "Shutdown":
            vals.append("-")
            if not is_dup:
                register.append(dict(File=FILE, Sheet=ws.title, Cell=f"{get_column_letter(c)}{r}", Context=rec.Sample_ID,
                                     Item=HEAD[c - 1], Issue="Unit shutdown, tidak ada sampel: '-' (teks)", Clean_Value=""))
        elif (k, c) in comma:
            vals.append(f"{v:.2f}".replace(".", ","))
            register.append(dict(File=FILE, Sheet=ws.title, Cell=f"{get_column_letter(c)}{r}", Context=rec.Sample_ID,
                                 Item=HEAD[c - 1], Issue="Angka tersimpan sebagai teks (koma desimal)", Clean_Value=v))
        else:
            vals.append(float(v))
    vals.append(rec.Remarks if rec.Remarks else None)
    for c, v in enumerate(vals, 1):
        cell = ws.cell(row=r, column=c, value=v)
        cell.font, cell.border = f_base, border
        if c == 2:
            cell.number_format, cell.alignment = "dd-mmm-yy", Alignment(horizontal="center")
        elif c in (4, 5):
            cell.number_format, cell.alignment = "0.00", Alignment(horizontal="right")
    if is_dup:
        register.append(dict(File=FILE, Sheet=ws.title, Cell=f"A{r}", Context=rec.Sample_ID, Item="Sample ID",
                             Issue="Baris duplikat (Sample ID ganda)", Clean_Value=""))
    if ulabel != f"Unit {u}" and not is_dup:
        register.append(dict(File=FILE, Sheet=ws.title, Cell=f"C{r}", Context=rec.Sample_ID, Item="Unit",
                             Issue=f"Penulisan unit tidak seragam: '{ulabel}'", Clean_Value=f"Unit {u}"))
    r += 1
ws.cell(row=r + 1, column=1, value="Dibuat oleh: Analis Laboratorium").font = f_base
ws.cell(row=r + 2, column=1, value="Disetujui oleh: Kepala Laboratorium").font = f_base
for col, w in enumerate([22, 14, 12, 18, 20, 42], 1):
    ws.column_dimensions[get_column_letter(col)].width = w
ws.freeze_panes = "A6"
wb.save(RAW_DIR / FILE)

reg = pd.DataFrame(register)
reg.to_csv(DOCS_DIR / "data_issue_register_unburned_carbon.csv", index=False)

# ======================= 4. DOKUMEN ISU DATA =======================
n_unit_var = int(reg.Issue.str.startswith("Penulisan unit").sum())
n_cm = int(reg.Issue.str.contains("koma").sum())
n_sd = int((key.Status == "Shutdown").sum())
lines = [
    f"# Catatan data mentah: unburned_carbon_{YEAR}.xlsx (FIKTIF)",
    "",
    "## Isi file",
    "- Satu sheet setahun, header di baris 5, data mulai baris 6 (314 baris unik + duplikat)",
    f"- Sampel Senin, Rabu, Jumat per unit: {len(key) // 2} hari x 2 unit = {len(key)} baris unik",
    "- Kolom: Sample ID, Sample Date, Unit, Fly Ash UBC (%), Bottom Ash UBC (%), Remarks",
    "- Cub di rumus Metode-3 adalah satu angka rata-rata; pembagian fly ash / bottom ash ditentukan sendiri (asumsi, bukan dari pedoman)",
    "",
    "## Isu yang sengaja ada",
    f"- {N_DUP} baris duplikat (Sample ID ganda, isi sama)",
    f"- Penulisan Unit tidak seragam ({n_unit_var} baris): 'Unit 1', 'Unit-1', 'U1', 'unit 1 ' (spasi di akhir)",
    f"- {n_cm} angka bertipe teks dengan koma desimal",
    f"- {n_sd} baris jadwal sampel saat unit shutdown: kedua nilai '-' (teks), Remarks 'Unit shutdown - no sample'",
    f"- {N_REPEAT} baris dengan catatan 'Repeat analysis - suspected contamination' (nilai tetap dipakai)",
    "- Baris tanda tangan di bawah data",
    "",
    "## Hubungan antar angka (kunci jawaban: clean/fact_unburned_carbon.csv)",
    "- Fly ash UBC naik saat beban unit rendah dan GCV batubara turun; bottom ash UBC sekitar 2,4 kali fly ash",
    "- Bottom ash UBC selalu lebih tinggi dari fly ash",
    "",
    "## Pemakaian di Metode-3 (Pedoman IGRK Pembangkit 2018, hlm. 32)",
    "- E_CO2 = F_BB x {Car - (Aar x Cub)} x 44/12",
    "- Car = Carbon (% ar), Aar = Ash (% ar) dari Fact_CoalQuality (As Fired), F_BB dari Fact_Generation",
    "- Cub: pilih fly ash saja, atau gabungan fly ash dan bottom ash dengan pembagian sebagai parameter",
]
(DOCS_DIR / "data_issue_log_unburned_carbon.md").write_text("\n".join(lines), encoding="utf-8")

ok = key[key.Status == "Sampled"]
print(f"OK: {RAW_DIR / FILE}")
print(f"Baris unik: {len(key)} | sampel: {len(ok)} | shutdown: {n_sd} | duplikat: {N_DUP} | teks koma: {n_cm} | variasi unit: {n_unit_var}")
print(f"Fly ash UBC: rata-rata {ok.Fly_Ash_UBC_pct.mean():.2f} | min {ok.Fly_Ash_UBC_pct.min():.2f} | maks {ok.Fly_Ash_UBC_pct.max():.2f}")
print(f"Bottom ash UBC: rata-rata {ok.Bottom_Ash_UBC_pct.mean():.2f} | min {ok.Bottom_Ash_UBC_pct.min():.2f} | maks {ok.Bottom_Ash_UBC_pct.max():.2f}")
print(f"Korelasi fly ash UBC dengan beban: {ok.Fly_Ash_UBC_pct.corr(ok.Avg_Load_MW):.2f}")
