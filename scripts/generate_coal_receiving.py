"""
Generator data sintetis: coal receiving & coal handling PLTU mulut tambang fiktif 2 x 100 MW.

Syarat: jalankan generate_generation_log.py lebih dulu (skrip ini membaca clean/fact_generation.csv
supaya pemakaian batubara harian nyambung dengan stok dan transfer).

File mentah:
  raw/coal_receiving/coal_receiving_2025.xlsx  -> log harian, SATU sheet setahun, subtotal bulanan di tengah data

Kolom log:
  Date | Coal Received (ton) | Coal Transfer to Bunker (ton) | Coal Handling Electricity (kWh) |
  Closing Stock (ton) | Remarks

Hubungan antar angka (kunci jawaban):
  Batubara datang dari tambang sebelah (hauling) -> stockpile -> coal handling (conveyor) -> bunker -> boiler
  Closing stock = stok kemarin + Coal Received - Coal Transfer + Stock Adjustment (selisih survei stok, kecil)
  Coal Transfer ~ Coal Consumption (Fact_Generation) +/- perubahan level bunker
  Listrik coal handling sebanding dengan tonase transfer (kWh per ton ~ 1,2 - 1,4)

Output kunci jawaban:
  clean/fact_coal_receiving.csv
  docs/data_issue_log_coal_receiving.md, docs/data_issue_register_coal_receiving.csv

Semua data FIKTIF.
"""
from pathlib import Path
import calendar

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

# ======================= PARAMETER =======================
SEED = 2425
YEAR = 2025
PLANT = "PLTU CONTOH 2 x 100 MW (fiktif)"
WET_MONTHS = {1, 2, 3, 4, 5, 11, 12}
TARGET_DAYS = 10.0              # target stok (hari pemakaian)
LOW_DAYS, HIGH_DAYS = 5.0, 14.5
YARD_NEAR_FULL = 36000.0        # stok (ton) yang dianggap hampir penuh untuk catatan Remarks
HAUL_MAX = 6300.0               # kapasitas hauling maksimum (ton/hari)
BUNKER_MID = 5500.0             # level bunker acuan (ton)
BUNKER_LO, BUNKER_HI = 3500.0, 7500.0
ELEC_BASE, ELEC_PER_TON = 850.0, 1.08   # kWh/hari tetap + kWh per ton transfer
N_COMMA = 12                    # angka bertipe teks (koma desimal) di seluruh sheet
N_MINE_MAINT = 7                # hari suplai rendah karena perawatan tambang

MONTH_EN = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
MONTH_ID = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September",
            "Oktober", "November", "Desember"]

ROOT = Path(__file__).resolve().parent.parent
RAW_DIR = ROOT / "raw" / "coal_receiving"
CLEAN_DIR = ROOT / "clean"
DOCS_DIR = ROOT / "docs"
for p in (RAW_DIR, CLEAN_DIR, DOCS_DIR):
    p.mkdir(parents=True, exist_ok=True)

rng = np.random.default_rng(SEED)

# ======================= 1. PEMAKAIAN HARIAN (dari generation_log) =======================
gen = pd.read_csv(CLEAN_DIR / "fact_generation.csv")
cons = gen.groupby("Date").Coal_Ton.sum().round(1)
dates = pd.to_datetime(cons.index)
n = len(cons)
months = dates.month.values

# ======================= 2. GANGGUAN PENERIMAAN (faktor 1 = normal) =======================
dis_factor = np.ones(n)
dis_remark = [""] * n
i = 0
while i < n:
    p = 0.075 if months[i] in WET_MONTHS else 0.012
    if rng.random() < p:
        span = int(rng.integers(1, 4 if months[i] in WET_MONTHS else 2))
        for k in range(i, min(n, i + span)):
            f = float(rng.uniform(0.0, 0.5))
            if f < 0.18:
                f = 0.0                  # jalan hauling ditutup total
            dis_factor[k] = f
            dis_remark[k] = "Heavy rain - hauling road closed" if f == 0 else "Heavy rain - hauling slowed"
        i += span + 2
    else:
        i += 1
# perbaikan jalan hauling 2 hari (musim kemarau)
dry_days = [k for k in range(20, n - 5) if months[k] not in WET_MONTHS and dis_factor[k] == 1 and dis_factor[k + 1] == 1]
k0 = int(rng.choice(dry_days))
for k in (k0, k0 + 1):
    dis_factor[k], dis_remark[k] = 0.0, "Hauling road repair"
# suplai rendah karena perawatan tambang
free = [k for k in range(n) if dis_factor[k] == 1]
for k in rng.choice(free, size=N_MINE_MAINT, replace=False):
    dis_factor[int(k)] = float(rng.uniform(0.35, 0.65))
    dis_remark[int(k)] = "Mine maintenance - low supply"

# ======================= 3. SIMULASI HARIAN =======================
stock = round(TARGET_DAYS * float(cons.iloc[0]), 1)
bunker = BUNKER_MID
rec = []
for t in range(n):
    c = float(cons.iloc[t])
    dos_prev = stock / c
    base = c * float(np.clip(1 + 0.05 * (TARGET_DAYS - dos_prev), 0.75, 1.45))
    remark = dis_remark[t]
    recv = base * dis_factor[t] * float(rng.normal(1.0, 0.05))
    if dis_factor[t] == 1 and dos_prev > HIGH_DAYS:
        recv *= 0.7
        if stock > YARD_NEAR_FULL:
            remark = "Stockpile near full - hauling reduced"
    if dis_factor[t] == 1 and dos_prev < LOW_DAYS:
        recv *= 1.3
    recv = round(min(recv, HAUL_MAX), 1)
    if recv < 30:
        recv = 0.0

    tr = c - 0.3 * (bunker - BUNKER_MID) + float(rng.normal(0, 130))
    tr = float(np.clip(bunker + tr - c, BUNKER_LO, BUNKER_HI) - bunker + c)
    tr = round(min(tr, stock + recv), 1)
    bunker = bunker + tr - c

    adj = round(float(rng.normal(0, 70)), 1)
    stock = round(stock + recv - tr + adj, 1)
    elec = int(round(ELEC_BASE + ELEC_PER_TON * tr + float(rng.normal(0, 140))))
    rec.append(dict(Date=cons.index[t], Coal_Received_Ton=recv, Coal_Transfer_Ton=tr, CHS_Electricity_kWh=elec,
                    Closing_Stock_Ton=stock, Remarks=remark, Coal_Consumption_Ton=c, Stock_Adjustment_Ton=adj,
                    Bunker_Level_Ton=round(bunker, 1)))
key = pd.DataFrame(rec)
key["Days_of_Stock"] = (key.Closing_Stock_Ton / key.Coal_Consumption_Ton).round(2)
key["kWh_per_Ton_Transfer"] = (key.CHS_Electricity_kWh / key.Coal_Transfer_Ton).round(3)
key.to_csv(CLEAN_DIR / "fact_coal_receiving.csv", index=False)

# ======================= 4. FILE EXCEL MENTAH =======================
F = "Calibri"
f_base, f_bold = Font(name=F, size=10), Font(name=F, size=10, bold=True)
f_title = Font(name=F, size=12, bold=True)
f_hdr = Font(name=F, size=10, bold=True, color="FFFFFF")
fill_hdr = PatternFill("solid", fgColor="1F4E78")
fill_sub = PatternFill("solid", fgColor="DDEBF7")
side = Side(style="thin", color="999999")
border = Border(left=side, right=side, top=side, bottom=side)
center = Alignment(horizontal="center", vertical="center", wrap_text=True)

HEAD = ["Date", "Coal Received (ton)", "Coal Transfer to Bunker (ton)", "Coal Handling Electricity (kWh)",
        "Closing Stock (ton)", "Remarks"]
FILE = f"coal_receiving_{YEAR}.xlsx"
NUMCOLS = {2: "Coal_Received_Ton", 3: "Coal_Transfer_Ton", 4: "CHS_Electricity_kWh", 5: "Closing_Stock_Ton"}

# sel bertipe teks (koma desimal) hanya di kolom desimal: Received, Transfer, Closing Stock
cand = [(t, c) for t in range(n) for c in (2, 3, 5) if key.iloc[t][NUMCOLS[c]] > 0]
pick = rng.choice(len(cand), size=N_COMMA, replace=False)
comma = {cand[int(p)] for p in pick}
register = []

wb = Workbook()
ws = wb.active
ws.title = f"Coal Receiving {YEAR}"
ws["A1"] = f"LOG PENERIMAAN & PENYALURAN BATUBARA - {PLANT}"
ws["A1"].font = f_title
ws["A2"] = f"Departemen Coal Handling | Periode: Januari - Desember {YEAR} | Satuan: ton, kWh"
ws["A2"].font = f_bold
ws["A3"] = "Sumber: timbangan hauling, flow meter conveyor, kWh meter coal handling, survei stockpile"
ws["A3"].font = Font(name=F, size=9, italic=True)
for r in (1, 2, 3):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(HEAD))
for c, h in enumerate(HEAD, 1):
    cell = ws.cell(row=5, column=c, value=h)
    cell.font, cell.fill, cell.border, cell.alignment = f_hdr, fill_hdr, border, center
ws.row_dimensions[5].height = 36

row = 6
sub_rows = []
for m in range(1, 13):
    idx = [t for t in range(n) if months[t] == m]
    first = row
    for t in idx:
        rec_t = key.iloc[t]
        d = dates[t].date()
        c = ws.cell(row=row, column=1, value=d)
        c.number_format, c.font, c.border = "dd-mmm-yy", f_base, border
        c.alignment = Alignment(horizontal="center")
        for col, k in NUMCOLS.items():
            v = float(rec_t[k])
            if col == 2 and v == 0:
                val = "-"
                register.append(dict(File=FILE, Sheet=ws.title, Cell=f"{get_column_letter(col)}{row}",
                                     Context=d.isoformat(), Item=HEAD[col - 1],
                                     Issue="Hari tanpa penerimaan ditulis '-' (teks), bukan 0", Clean_Value=0.0))
            elif (t, col) in comma:
                val = f"{v:.1f}".replace(".", ",")
                register.append(dict(File=FILE, Sheet=ws.title, Cell=f"{get_column_letter(col)}{row}",
                                     Context=d.isoformat(), Item=HEAD[col - 1],
                                     Issue="Angka tersimpan sebagai teks (koma desimal)", Clean_Value=v))
            else:
                val = int(v) if col == 4 else v
            cell = ws.cell(row=row, column=col, value=val)
            cell.font, cell.border = f_base, border
            cell.number_format = "#,##0" if col == 4 else "#,##0.0"
            cell.alignment = Alignment(horizontal="right")
        rm = ws.cell(row=row, column=6, value=(rec_t.Remarks if rec_t.Remarks else None))
        rm.font, rm.border = f_base, border
        row += 1
    last = row - 1
    # baris subtotal bulanan (SUM mengabaikan sel teks)
    ws.cell(row=row, column=1, value=f"TOTAL {MONTH_EN[m - 1]} {YEAR}")
    for col in (2, 3, 4):
        L = get_column_letter(col)
        ws.cell(row=row, column=col, value=f"=SUM({L}{first}:{L}{last})")
    ws.cell(row=row, column=5, value=f"=E{last}")
    for col in range(1, 7):
        cell = ws.cell(row=row, column=col)
        cell.font, cell.fill, cell.border = f_bold, fill_sub, border
        if 2 <= col <= 5:
            cell.number_format = "#,##0" if col == 4 else "#,##0.0"
    sub_rows.append(row)
    row += 1

ws.cell(row=row + 1, column=1, value=f"TOTAL {YEAR}").font = f_bold
for col in (2, 3, 4):
    L = get_column_letter(col)
    cell = ws.cell(row=row + 1, column=col, value="=" + "+".join(f"{L}{r}" for r in sub_rows))
    cell.number_format, cell.font = ("#,##0" if col == 4 else "#,##0.0"), f_bold
ws.cell(row=row + 3, column=1, value="Dibuat oleh: Operator Coal Handling").font = f_base
ws.cell(row=row + 4, column=1, value="Diperiksa oleh: Supervisor Coal Handling").font = f_base
for col, w in enumerate([16, 16, 18, 18, 16, 40], 1):
    ws.column_dimensions[get_column_letter(col)].width = w
ws.freeze_panes = "B6"
wb.save(RAW_DIR / FILE)

reg = pd.DataFrame(register)
reg.to_csv(DOCS_DIR / "data_issue_register_coal_receiving.csv", index=False)

# ======================= 5. DOKUMEN ISU DATA =======================
n_dash = int((key.Coal_Received_Ton == 0).sum())
lines = [
    f"# Catatan data mentah: coal_receiving_{YEAR}.xlsx (FIKTIF)",
    "",
    "## Isi file",
    "- Satu sheet setahun, header di baris 5, data mulai baris 6, 365 baris harian",
    "- Kolom: Date, Coal Received (ton), Coal Transfer to Bunker (ton), Coal Handling Electricity (kWh), Closing Stock (ton), Remarks",
    "- Coal Consumption tidak ada di file ini; ambil dari Fact_Generation (jumlahkan Unit 1 + Unit 2 per tanggal)",
    "",
    "## Isu yang sengaja ada",
    f"- Baris subtotal bulanan ('TOTAL Jan 2025', dst) di tengah data: 12 baris, harus dibuang (filter kolom Date)",
    "- Baris 'TOTAL 2025', baris kosong, dan tanda tangan di bagian bawah",
    f"- {len(reg[reg.Issue.str.contains('teks')]) if len(reg) else 0} sel angka bertipe teks dengan koma desimal (Received, Transfer, Closing Stock)",
    f"- {n_dash} hari tanpa penerimaan ditulis '-' pada Coal Received (harus jadi 0)",
    "- Angka subtotal di Excel melewatkan sel teks, jadi nilainya lebih kecil dari total sebenarnya",
    "- Remarks bahasa Inggris, banyak yang kosong",
    "",
    "## Hubungan antar angka (kunci jawaban: clean/fact_coal_receiving.csv)",
    "- Closing Stock = stok kemarin + Received - Transfer + Stock Adjustment (adj kecil, rata-rata 0)",
    "- Transfer mendekati Coal Consumption harian (selisih = perubahan level bunker)",
    "- kWh per ton transfer sekitar 1,2 - 1,4 pada hari normal; lebih tinggi saat transfer rendah (shutdown unit)",
    "",
    "## Ukuran yang bisa dibuat",
    "- Coal Received, Coal Transfer, Closing Stock (nilai akhir periode), Days of Stock = Closing Stock / rata-rata Coal Consumption harian",
    "- Stock Adjustment = Closing - (Opening + Received - Transfer)",
    "- Electricity per Coal Transfer (kWh/ton) = sum kWh / sum Transfer (jumlah dibagi jumlah, bukan rata-rata harian)",
]
(DOCS_DIR / "data_issue_log_coal_receiving.md").write_text("\n".join(lines), encoding="utf-8")

print(f"OK: {RAW_DIR / FILE}")
print(f"Received total {key.Coal_Received_Ton.sum():,.1f} | Transfer {key.Coal_Transfer_Ton.sum():,.1f} | "
      f"Konsumsi {key.Coal_Consumption_Ton.sum():,.1f}")
print(f"Hari tanpa penerimaan: {n_dash} | stok min/maks {key.Closing_Stock_Ton.min():,.0f}/{key.Closing_Stock_Ton.max():,.0f} "
      f"| days of stock min/maks {key.Days_of_Stock.min():.1f}/{key.Days_of_Stock.max():.1f}")
print(f"kWh/ton: {key.kWh_per_Ton_Transfer.min():.2f} - {key.kWh_per_Ton_Transfer.max():.2f}")
