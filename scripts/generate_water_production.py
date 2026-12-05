"""
Generator data sintetis: produksi air (water production) PLTU fiktif 2 x 100 MW.

Syarat: jalankan generate_generation_log.py lebih dulu (skrip ini membaca clean/fact_generation.csv
supaya volume air nyambung dengan generation dan steam production).

Dua file mentah:
  raw/water/water_volume_2025.xlsx  -> volume harian (m3/hari), 12 sheet bulanan
  raw/water/water_cost_2025.xlsx    -> biaya bulanan (USD), format lebar (bulan = kolom), 3 produk air

Definisi volume dasar biaya per m3 (mengikuti laporan bulanan plant):
  Clean water  = Pretreatment Production
  Demin water  = Demin Water Production
  Reused water = Total Transfer to Equalizing Pond (= Industrial Waste Water + Coal Contained)

Output kunci jawaban:
  clean/fact_water_volume.csv, clean/fact_water_cost.csv, clean/water_cost_per_m3.csv
  docs/data_issue_log_water.md, docs/data_issue_register_water.csv

Semua data FIKTIF; skala dan hubungan antar angka mengikuti struktur laporan plant, nilainya diacak.
"""
from pathlib import Path
import calendar

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

# ======================= PARAMETER =======================
SEED = 2225
YEAR = 2025
COMPANY = "PT CONTOH LISTRIK NUSANTARA (fiktif)"
PLANT = "PLTU CONTOH 2 x 100 MW (fiktif)"

# --- Volume harian (m3/hari) ---
FOREBAY_PER_MWH = 0.72          # m3 make-up cooling tower per MWh gross
FOREBAY_DRY_EXTRA = 0.07        # tambahan saat musim kemarau (penguapan lebih besar)
POTABLE_MEAN, POTABLE_SD = 110, 10
DEMIN_STEAM_RATIO = (0.0175, 0.0025, 0.011, 0.024)   # rata-rata, sd, min, maks (demin transfer / steam)
SLUDGE_SHARE = 0.024            # sludge sebagai porsi pretreatment production
N_COMMA_VOLUME = 4              # angka bertipe teks (koma desimal) per sheet volume

# --- Biaya (USD) ---
USD_IDR = 15000
RAW_PRICE = 0.020               # USD per m3 air baku
CLEAN_CHEM_PER_M3, CLEAN_ELEC_PER_M3 = 0.083, 0.0021
DEMIN_CHEM_PER_M3, DEMIN_ELEC_PER_M3 = 0.27, 0.0038
REUSED_CHEM_PER_M3, REUSED_ELEC_PER_M3 = 0.065, 0.060
MANPOWER_TOTAL = 9200           # USD per bulan, dialokasikan 90% / 5% / 5%
MANPOWER_SPLIT = {"Clean": 0.90, "Demin": 0.05, "Reused": 0.05}
N_COMMA_COST = 8                # angka bertipe teks (koma desimal) di laporan biaya

# ======================= PATH =======================
ROOT = Path(__file__).resolve().parent.parent
RAW_DIR = ROOT / "raw" / "water"
CLEAN_DIR = ROOT / "clean"
DOCS_DIR = ROOT / "docs"
for p in (RAW_DIR, CLEAN_DIR, DOCS_DIR):
    p.mkdir(parents=True, exist_ok=True)

rng = np.random.default_rng(SEED)
MONTH_ID = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus",
            "September", "Oktober", "November", "Desember"]
MONTH_SHORT = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"]
MONTH_EN = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]

# ======================= 1. VOLUME HARIAN =======================
fact = pd.read_csv(CLEAN_DIR / "fact_generation.csv")
day = fact.groupby("Date").agg(Gross=("Gross_MWh", "sum"), Steam=("Steam_Ton", "sum")).reset_index()
dates = pd.to_datetime(day.Date)
n = len(day)
doy = dates.dt.dayofyear.values
month = dates.dt.month.values
wet = np.cos(2 * np.pi * (doy - 20) / 365)          # +1 puncak musim hujan (Januari), -1 puncak kemarau (Juli)
wet01 = (wet + 1) / 2
dry01 = 1 - wet01

# Hari khusus
heavy = rng.random(n) < (0.02 + 0.06 * wet01)       # hujan deras -> sungai keruh, air limbah batubara naik
clarifier = np.zeros(n, bool)
clarifier[rng.choice(n, 5, replace=False)] = True
regen = np.zeros(n, bool)
regen[rng.choice(n, 6, replace=False)] = True

k = FOREBAY_PER_MWH + FOREBAY_DRY_EXTRA * (-wet) + rng.normal(0, 0.02, n)
forebay = np.round(day.Gross.values * k, 1)
potable = np.round(rng.normal(POTABLE_MEAN, POTABLE_SD, n), 1)

mu, sd, lo, hi = DEMIN_STEAM_RATIO
demin_transfer = np.round(day.Steam.values * np.clip(rng.normal(mu, sd, n), lo, hi), 1)
e = np.zeros(n)
for i in range(1, n):
    e[i] = 0.5 * e[i - 1] + rng.normal(0, 22)
demin_prod = np.maximum(np.round(demin_transfer + e, 1), 0)

others_mu = rng.uniform(-15, 220, 12)[month - 1]
others = np.round(others_mu + rng.normal(0, 70, n), 1)
pretreat = np.round(forebay + potable + demin_prod + others, 1)

sludge = pretreat * SLUDGE_SHARE * (1 + 0.25 * wet) * (1 + 0.2 * heavy) * (1 + 0.8 * clarifier) + rng.normal(0, 6, n)
sludge = np.round(np.maximum(sludge, 0), 1)
bw_gvf = np.where(rng.random(n) < 0.12, rng.uniform(10, 45, n), 0.0).round(1)
raw = np.round(pretreat + sludge + bw_gvf, 1)

iwwt = (80 + 0.45 * demin_prod) * (1 + 0.30 * wet) + rng.normal(0, 12, n) + 40 * regen
iwwt = np.round(np.maximum(iwwt, 0), 1)
coal_cont = np.maximum(0, 25 + 130 * wet01 + rng.normal(0, 22, n)) + np.where(heavy, rng.uniform(60, 220, n), 0)
coal_cont = np.round(coal_cont, 1)
reused = np.round(150 + 100 * dry01 + rng.normal(0, 18, n), 1)

remarks = np.where(heavy, "Heavy rain - high turbidity",
                   np.where(clarifier, "Clarifier cleaning",
                            np.where(regen, "Demin regeneration - extended", "")))

vol = pd.DataFrame({
    "Date": day.Date,
    "Raw_Water_m3": raw, "Pretreatment_Production_m3": pretreat, "Transfer_to_Forebay_m3": forebay,
    "Potable_Water_m3": potable, "Demin_Production_m3": demin_prod, "Demin_Transfer_m3": demin_transfer,
    "Transfer_IWWT_m3": iwwt, "Transfer_Coal_Contained_m3": coal_cont, "Reused_Water_Transfer_m3": reused,
    "Remarks": remarks,
})
# kolom turunan (tidak ada di file mentah)
vol["Sludge_Backwash_GVF_m3"] = (vol.Raw_Water_m3 - vol.Pretreatment_Production_m3).round(1)
vol["Others_m3"] = (vol.Pretreatment_Production_m3 - vol.Transfer_to_Forebay_m3 - vol.Potable_Water_m3
                    - vol.Demin_Production_m3).round(1)
vol["Demin_Others_m3"] = (vol.Demin_Production_m3 - vol.Demin_Transfer_m3).round(1)
vol["Total_Transfer_Equalizing_m3"] = (vol.Transfer_IWWT_m3 + vol.Transfer_Coal_Contained_m3).round(1)
vol["Additional_IWWT_m3"] = (vol.Total_Transfer_Equalizing_m3 - vol.Reused_Water_Transfer_m3).round(1)
vol.to_csv(CLEAN_DIR / "fact_water_volume.csv", index=False)

# ======================= 2. BIAYA BULANAN =======================
vol["Month"] = pd.to_datetime(vol.Date).dt.month
vm = vol.groupby("Month").agg(raw=("Raw_Water_m3", "sum"), clean=("Pretreatment_Production_m3", "sum"),
                              demin=("Demin_Production_m3", "sum"), reused=("Total_Transfer_Equalizing_m3", "sum"))
wet_m = pd.Series(wet).groupby(month).mean().values


def jitter(sd):
    return 1 + rng.normal(0, sd, 12)


raw_cost = vm.raw.values * RAW_PRICE * jitter(0.03)
clean_chem = vm.clean.values * CLEAN_CHEM_PER_M3 * (1 + 0.15 * wet_m) * jitter(0.05)
clean_elec = vm.clean.values * CLEAN_ELEC_PER_M3 * jitter(0.05)
mp = MANPOWER_TOTAL * jitter(0.02)
clean_maint = rng.uniform(800, 1800, 12)
demin_chem = vm.demin.values * DEMIN_CHEM_PER_M3 * jitter(0.06)
demin_elec = vm.demin.values * DEMIN_ELEC_PER_M3 * jitter(0.06)
demin_maint = rng.uniform(200, 450, 12)
reused_chem = vm.reused.values * REUSED_CHEM_PER_M3 * jitter(0.08)
reused_elec = vm.reused.values * REUSED_ELEC_PER_M3 * jitter(0.06)
reused_maint = rng.uniform(40, 150, 12)
rate = (USD_IDR + rng.integers(-150, 151, 12)).astype(int)

cost = {
    "Clean": {"Raw Water": raw_cost, "Chemicals": clean_chem, "Electricity": clean_elec,
              "Manpower": mp * MANPOWER_SPLIT["Clean"], "Maintenance": clean_maint},
    "Demin": {"Chemicals": demin_chem, "Electricity": demin_elec,
              "Manpower": mp * MANPOWER_SPLIT["Demin"], "Maintenance": demin_maint},
    "Reused": {"Chemicals": reused_chem, "Electricity": reused_elec,
               "Manpower": mp * MANPOWER_SPLIT["Reused"], "Maintenance": reused_maint},
}
for prod in cost:
    for item in cost[prod]:
        cost[prod][item] = np.round(cost[prod][item], 2)
clean_total = sum(cost["Clean"].values())
clean_cpm = clean_total / vm.clean.values                    # biaya produksi clean water per m3
cost["Demin"] = {"Clean Water Consumed": np.round(vm.demin.values * clean_cpm, 2), **cost["Demin"]}

PRODUCT_LABEL = {"Clean": "CLEAN WATER", "Demin": "DEMIN WATER", "Reused": "REUSED WATER"}
rows_long = []
for prod, items in cost.items():
    for item, vals in items.items():
        for m in range(12):
            rows_long.append(dict(Month=f"{YEAR}-{m + 1:02d}-01", Product=PRODUCT_LABEL[prod].title(),
                                  Cost_Component=item, USD=float(vals[m]), Exchange_Rate_Rp_per_USD=int(rate[m])))
cost_long = pd.DataFrame(rows_long)
cost_long.to_csv(CLEAN_DIR / "fact_water_cost.csv", index=False)

vol_map = {"Clean": vm.clean.values, "Demin": vm.demin.values, "Reused": vm.reused.values}
cpm_rows = []
for prod in cost:
    total = sum(cost[prod].values())
    for m in range(12):
        cpm_rows.append(dict(Month=f"{YEAR}-{m + 1:02d}-01", Product=PRODUCT_LABEL[prod].title(),
                             Volume_m3=round(float(vol_map[prod][m]), 1), Total_Cost_USD=round(float(total[m]), 2),
                             Cost_USD_per_m3=round(float(total[m] / vol_map[prod][m]), 4),
                             Cost_Rp_per_m3=round(float(total[m] / vol_map[prod][m] * rate[m]), 0)))
cpm = pd.DataFrame(cpm_rows)
cpm.to_csv(CLEAN_DIR / "water_cost_per_m3.csv", index=False)

# ======================= 3. WORKBOOK MENTAH =======================
F = "Arial"
f_base, f_bold = Font(name=F, size=10), Font(name=F, size=10, bold=True)
f_title = Font(name=F, size=12, bold=True)
f_hdr = Font(name=F, size=10, bold=True, color="FFFFFF")
fill_hdr = PatternFill("solid", start_color="1F3864")
fill_prod = PatternFill("solid", start_color="FFC000")
fill_sub = PatternFill("solid", start_color="F2F2F2")
thin = Side(style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
center = Alignment(horizontal="center", vertical="center", wrap_text=True)
register = []

# ---------- 3a. water_volume_2025.xlsx ----------
VHEAD = ["Date", "Raw Water Consumption (m³)", "Pretreatment Production (m³)", "Transfer to Forebay (m³)",
         "Potable Water Production (m³)", "Demin Water Production (m³)", "Demin Transfer (m³)",
         "Transfer Industrial Waste Water (m³)", "Transfer Coal Contained (m³)", "Reused Water Transfer (m³)",
         "Remarks"]
VKEYS = ["Raw_Water_m3", "Pretreatment_Production_m3", "Transfer_to_Forebay_m3", "Potable_Water_m3",
         "Demin_Production_m3", "Demin_Transfer_m3", "Transfer_IWWT_m3", "Transfer_Coal_Contained_m3",
         "Reused_Water_Transfer_m3"]
VFILE = f"water_volume_{YEAR}.xlsx"
wb = Workbook()
wb.remove(wb.active)
vol["D"] = pd.to_datetime(vol.Date).dt.date

for m in range(1, 13):
    sub = vol[vol.Month == m].reset_index(drop=True)
    nd = len(sub)
    cand = [(i, j) for i in range(nd) for j in range(len(VKEYS))]
    pick = rng.choice(len(cand), size=N_COMMA_VOLUME, replace=False)
    comma = {cand[int(p)] for p in pick}

    ws = wb.create_sheet(f"{MONTH_SHORT[m - 1]} {YEAR}")
    ws["A1"] = f"LAPORAN HARIAN PRODUKSI AIR - {PLANT}"
    ws["A1"].font = f_title
    ws["A2"] = f"Departemen Water Treatment | Periode: {MONTH_ID[m - 1]} {YEAR} | Satuan: m³/hari"
    ws["A2"].font = f_bold
    ws["A3"] = "Sumber: pembacaan totalizer harian"
    ws["A3"].font = Font(name=F, size=9, italic=True)
    for r in (1, 2, 3):
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(VHEAD))
    for c, h in enumerate(VHEAD, 1):
        cell = ws.cell(row=5, column=c, value=h)
        cell.font, cell.fill, cell.border, cell.alignment = f_hdr, fill_hdr, border, center
    ws.row_dimensions[5].height = 44

    for i, rec in sub.iterrows():
        r = 6 + i
        c = ws.cell(row=r, column=1, value=rec.D)
        c.number_format, c.font, c.border = "dd-mmm-yy", f_base, border
        c.alignment = Alignment(horizontal="center")
        for j, key in enumerate(VKEYS):
            col = 2 + j
            v = float(rec[key])
            if (i, j) in comma:
                val = f"{v:.1f}".replace(".", ",")
                register.append(dict(File=VFILE, Sheet=ws.title, Cell=f"{get_column_letter(col)}{r}",
                                     Context=rec.D.isoformat(), Item=VHEAD[col - 1],
                                     Issue="Angka tersimpan sebagai teks (koma desimal)", Clean_Value=v))
            else:
                val = v
            cell = ws.cell(row=r, column=col, value=val)
            cell.font, cell.border = f_base, border
            cell.number_format = "#,##0.0"
            cell.alignment = Alignment(horizontal="right")
        rm = ws.cell(row=r, column=len(VHEAD), value=(rec.Remarks if rec.Remarks else None))
        rm.font, rm.border = f_base, border

    last = 6 + nd - 1
    tot = last + 2
    ws.cell(row=tot, column=1, value="TOTAL").font = f_bold
    for col in range(2, 11):
        L = get_column_letter(col)
        t = ws.cell(row=tot, column=col, value=f"=SUM({L}6:{L}{last})")
        t.number_format, t.font = "#,##0.0", f_bold
    ws.cell(row=tot + 2, column=1, value="Dibuat oleh: Operator Water Treatment").font = f_base
    ws.cell(row=tot + 3, column=1, value="Diperiksa oleh: Supervisor Water Treatment").font = f_base
    for col, w in enumerate([13, 17, 17, 15, 17, 17, 14, 19, 16, 17, 30], 1):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "B6"
wb.save(RAW_DIR / VFILE)

# ---------- 3b. water_cost_2025.xlsx ----------
CFILE = f"water_cost_{YEAR}.xlsx"
wb = Workbook()
ws = wb.active
ws.title = "Cost Report"
ws["A1"] = f"LAPORAN BIAYA PRODUKSI AIR - {PLANT}"
ws["A1"].font = f_title
ws["A2"] = f"Tahun: {YEAR} | Satuan: USD"
ws["A2"].font = f_bold
ws.merge_cells("A1:O1")
ws.merge_cells("A2:O2")

hdr = ["ITEM"] + MONTH_EN + ["TOTAL", "AVR"]
for c, h in enumerate(hdr, 1):
    cell = ws.cell(row=4, column=c, value=h)
    cell.font, cell.fill, cell.border, cell.alignment = f_hdr, fill_hdr, border, center
units = [""] + ["USD"] * 12 + ["USD", "USD/month"]
for c, u in enumerate(units, 1):
    cell = ws.cell(row=5, column=c, value=u or None)
    cell.font, cell.border, cell.alignment = Font(name=F, size=9, italic=True), border, center

ws.cell(row=6, column=1, value="Exchange rate (Rp/USD)").font = f_bold
for m in range(12):
    cell = ws.cell(row=6, column=2 + m, value=int(rate[m]))
    cell.number_format, cell.font, cell.border = "#,##0", f_base, border
a = ws.cell(row=6, column=15, value="=AVERAGE(B6:M6)")
a.number_format, a.font = "#,##0", f_bold

item_cells = []     # (row, month_idx, product, item)
r = 8
for prod, items in cost.items():
    c = ws.cell(row=r, column=1, value=PRODUCT_LABEL[prod])
    for col in range(1, 16):
        ws.cell(row=r, column=col).fill = fill_prod
        ws.cell(row=r, column=col).border = border
    c.font = f_bold
    first = r + 1
    for item, vals in items.items():
        r += 1
        ws.cell(row=r, column=1, value=f"  {item}").font = f_base      # indentasi dengan spasi, seperti laporan asli
        ws.cell(row=r, column=1).border = border
        for m in range(12):
            item_cells.append((r, m, PRODUCT_LABEL[prod].title(), item))
    lastitem = r
    r += 1
    sub_label = f"TOTAL {PRODUCT_LABEL[prod]} COST"
    ws.cell(row=r, column=1, value=sub_label).font = f_bold
    for col in range(1, 16):
        ws.cell(row=r, column=col).fill = fill_sub
        ws.cell(row=r, column=col).border = border
    for m in range(12):
        L = get_column_letter(2 + m)
        cell = ws.cell(row=r, column=2 + m, value=f"=SUM({L}{first}:{L}{lastitem})")
        cell.number_format, cell.font = "#,##0.00", f_bold
    for col, fn in ((14, "SUM"), (15, "AVERAGE")):
        cell = ws.cell(row=r, column=col, value=f"={fn}(B{r}:M{r})")
        cell.number_format, cell.font = "#,##0.00", f_bold
    r += 2
sig_row = r

pick = rng.choice(len(item_cells), size=N_COMMA_COST, replace=False)
comma_cost = {item_cells[int(p)][:2] for p in pick}
for (row, m, prod_t, item) in item_cells:
    v = float(cost_long[(cost_long.Month == f"{YEAR}-{m + 1:02d}-01") & (cost_long.Product == prod_t)
                        & (cost_long.Cost_Component == item)].USD.iloc[0])
    if (row, m) in comma_cost:
        val = f"{v:.2f}".replace(".", ",")
        register.append(dict(File=CFILE, Sheet="Cost Report", Cell=f"{get_column_letter(2 + m)}{row}",
                             Context=f"{prod_t} - {MONTH_EN[m]}", Item=item,
                             Issue="Angka tersimpan sebagai teks (koma desimal)", Clean_Value=v))
    else:
        val = v
    cell = ws.cell(row=row, column=2 + m, value=val)
    cell.number_format, cell.font, cell.border = "#,##0.00", f_base, border
    cell.alignment = Alignment(horizontal="right")
    if m == 0:
        for col, fn in ((14, "SUM"), (15, "AVERAGE")):
            cc = ws.cell(row=row, column=col, value=f"={fn}(B{row}:M{row})")
            cc.number_format, cc.font, cc.border = "#,##0.00", f_base, border

ws.cell(row=sig_row, column=1, value="Dibuat oleh: Staf Keuangan Operasi").font = f_base
ws.cell(row=sig_row + 1, column=1, value="Disetujui oleh: Manajer Plant").font = f_base
ws.column_dimensions["A"].width = 32
for col in range(2, 14):
    ws.column_dimensions[get_column_letter(col)].width = 12
ws.column_dimensions["N"].width = 14
ws.column_dimensions["O"].width = 14
ws.freeze_panes = "B6"
wb.save(RAW_DIR / CFILE)

reg = pd.DataFrame(register)
reg.to_csv(DOCS_DIR / "data_issue_register_water.csv", index=False)

# ======================= 4. DOKUMEN =======================
nv = int((reg.File == VFILE).sum())
nc = int((reg.File == CFILE).sum())
cpm_avg = cpm.groupby("Product").Cost_USD_per_m3.mean()
lines = [
    "# Data issue log - water production (data sintetis)",
    "",
    f"Seluruh data FIKTIF, dibuat dengan `scripts/generate_water_production.py` (seed {SEED}).",
    "",
    f"## {VFILE}: volume harian (m³/hari)",
    "- 12 sheet bulanan; tiga baris judul, header di baris 5, data mulai baris 6, baris `TOTAL` (rumus), blok tanda tangan",
    "- Kolom: Date, Raw Water Consumption, Pretreatment Production, Transfer to Forebay, Potable Water Production,",
    "  Demin Water Production, Demin Transfer, Transfer Industrial Waste Water, Transfer Coal Contained,",
    "  Reused Water Transfer, Remarks (Inggris, sesekali)",
    f"- Masalah: {N_COMMA_VOLUME} angka per sheet bertipe teks dengan koma desimal (total {nv}). Tidak ada sel kosong.",
    "- Baris `TOTAL` mengabaikan sel teks, jadi totalnya bisa lebih kecil dari total sebenarnya.",
    "",
    "Dihitung sendiri (tidak ada di file mentah):",
    "- Sludge dan backwash GVF = Raw Water - Pretreatment Production",
    "- Others = Pretreatment Production - Transfer to Forebay - Potable - Demin Production",
    "- Demin Others = Demin Production - Demin Transfer",
    "- Total Transfer to Equalizing Pond = Transfer IWWT + Transfer Coal Contained",
    "- Additional IWWT = Total Transfer to Equalizing Pond - Reused Water Transfer (bisa negatif)",
    "",
    f"## {CFILE}: biaya bulanan (USD), format lebar",
    "- Satu sheet `Cost Report`; baris 4 header bulan (Jan-Dec) + TOTAL + AVR, baris 5 satuan, baris 6 kurs",
    "- Tiga blok produk bertumpuk (CLEAN WATER, DEMIN WATER, REUSED WATER), tiap blok punya baris `TOTAL ... COST`",
    "- Nama item diawali dua spasi (indentasi), seperti laporan asli",
    f"- Masalah: {N_COMMA_COST} angka bertipe teks dengan koma desimal (total {nc}). Kolom TOTAL, AVR, dan baris subtotal",
    "  mengabaikan sel teks.",
    "",
    "Biaya per m³ dihitung sendiri = biaya bulanan / volume bulanan dari file volume, dengan volume dasar:",
    "- Clean water = Pretreatment Production",
    "- Demin water = Demin Water Production",
    "- Reused water = Total Transfer to Equalizing Pond",
    "Biaya Clean Water Consumed pada blok demin = volume demin x biaya produksi clean water per m³ bulan itu.",
    "",
    "## Kunci jawaban",
    "- `clean/fact_water_volume.csv`: volume harian + kolom turunan",
    "- `clean/fact_water_cost.csv`: biaya per produk, komponen, bulan (format panjang)",
    f"- `clean/water_cost_per_m3.csv`: biaya per m³ per produk per bulan. Rata-rata tahunan (USD/m³): "
    + ", ".join(f"{k} {v:.3f}" for k, v in cpm_avg.items()),
    f"- Lokasi sel bertipe teks: `docs/data_issue_register_water.csv`",
]
(DOCS_DIR / "data_issue_log_water.md").write_text("\n".join(lines), encoding="utf-8")
print(f"Selesai: {len(vol)} hari volume, {len(cost_long)} baris biaya, {len(reg)} sel bertipe teks ({nv} volume, {nc} biaya)")
