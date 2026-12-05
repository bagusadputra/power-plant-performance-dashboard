"""
Generator data sintetis: emisi CEMS rata-rata harian PLTU fiktif 2 x 100 MW.

Syarat: jalankan generate_generation_log.py dan generate_coal_lab.py lebih dulu
(SO2 mengikuti sulfur batubara, NOx mengikuti beban unit, flue gas flow mengikuti pemakaian batubara dan GCV).

File mentah:
  raw/emissions/emissions_cems_2025.xlsx -> 2 sheet (Unit 1, Unit 2), setahun penuh, 1 baris per hari

Kolom: Date | SO2 (mg/Nm3) | NOx (mg/Nm3) | Particulate (mg/Nm3) | O2 (%) | Flue Gas Flow (Nm3/h) | Remarks
CEMS tidak dipakai untuk menghitung CO2 (CO2 dihitung lewat Metode-3 dari data batubara dan unburned carbon).

Baku mutu acuan (kategori existing, Permen LHK 15/2019): SO2 550, NOx 550, Particulate 100 mg/Nm3.

Aturan data:
  - Hari unit shutdown seharian (Operating Hours = 0): semua nilai '-'
  - 3 hari kalibrasi CEMS per unit: nilai 'N/A', Remarks 'CEMS calibration'
  - SO2 = k x sulfur batubara (as fired) x (1 - efisiensi desulfurisasi); beberapa hari efisiensi turun -> melewati baku mutu
  - Flue gas flow (Nm3/h, kering) = laju energi batubara (GJ/jam) x 263 Nm3/GJ x 21 / (21 - O2)

Output kunci jawaban:
  clean/fact_emissions_cems.csv
  docs/data_issue_log_emissions_cems.md, docs/data_issue_register_emissions_cems.csv

Semua data FIKTIF.
"""
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

# ======================= PARAMETER =======================
SEED = 2725
YEAR = 2025
PLANT = "PLTU CONTOH 2 x 100 MW (fiktif)"
LIMITS = {"SO2": 550, "NOx": 550, "PM": 100}
SO2_K = 770.0                   # mg/Nm3 tanpa desulfurisasi untuk sulfur 0,20 % ar
SO2_EFF_MEAN, SO2_EFF_SD = 0.56, 0.04
NOX_BASE, NOX_SLOPE, NOX_SD = 300.0, 2.2, 22.0
PM_BASE, PM_SLOPE, PM_SD = 34.0, 0.25, 5.0
O2_MEAN, O2_SD, O2_LOW_LOAD_SLOPE = 6.3, 0.30, 0.04
VD_NM3_GJ = 263.0               # faktor Vd batubara sub-bituminous (Pedoman IGRK, Lampiran 7)
N_CAL_PER_UNIT = 3              # hari kalibrasi CEMS
N_COMMA_PER_SHEET = 4           # angka bertipe teks (koma desimal) per sheet
N_FGD_EVENTS = 1                # kejadian efisiensi desulfurisasi turun (per unit), 2 hari berturut
N_ESP_EVENTS = 1                # kejadian ESP field trip (per unit), 2 - 3 hari
N_NOX_SPIKE = 1                 # hari lonjakan NOx (total)

ROOT = Path(__file__).resolve().parent.parent
RAW_DIR = ROOT / "raw" / "emissions"
CLEAN_DIR = ROOT / "clean"
DOCS_DIR = ROOT / "docs"
for p in (RAW_DIR, CLEAN_DIR, DOCS_DIR):
    p.mkdir(parents=True, exist_ok=True)

rng = np.random.default_rng(SEED)

# ======================= 1. DRIVER =======================
gen = pd.read_csv(CLEAN_DIR / "fact_generation.csv")
cq = pd.read_csv(CLEAN_DIR / "fact_coal_quality.csv", keep_default_na=False)
af = cq[cq.Sample_Type == "As Fired"].set_index("Sample_Date")

# ======================= 2. SIMULASI =======================
recs = []
for u in (1, 2):
    g = gen[gen.Unit == f"Unit {u}"].reset_index(drop=True)
    n = len(g)
    full = [t for t in range(n) if g.Operating_Hours[t] == 24]
    cal_days = set(int(x) for x in rng.choice(full, size=N_CAL_PER_UNIT, replace=False))
    taken = set(cal_days)
    ev_so2, ev_pm = {}, {}
    for _ in range(N_FGD_EVENTS):
        while True:
            t0 = int(rng.choice(full))
            if all(t in full and t not in taken for t in (t0, t0 + 1)):
                break
        for t in (t0, t0 + 1):
            ev_so2[t] = float(rng.uniform(0.10, 0.25))
            taken.add(t)
    for _ in range(N_ESP_EVENTS):
        while True:
            t0 = int(rng.choice(full))
            span = int(rng.integers(2, 4))
            if all(t in full and t not in taken for t in range(t0, t0 + span)):
                break
        for k, t in enumerate(range(t0, t0 + span)):
            ev_pm[t] = float(rng.uniform(85, 140))
            taken.add(t)
    nox_spike = {}
    if u == 1:
        for _ in range(N_NOX_SPIKE):
            while True:
                t0 = int(rng.choice(full))
                if t0 not in taken:
                    break
            nox_spike[t0] = float(rng.uniform(565, 620))
            taken.add(t0)

    for t in range(n):
        d = g.Date[t]
        hrs, load, coal = float(g.Operating_Hours[t]), float(g.Avg_Load_MW[t]), float(g.Coal_Ton[t])
        rec = dict(Date=d, Unit=f"Unit {u}", Operating_Hours=hrs, Status="Operating", Remarks="")
        if hrs == 0:
            rec.update(Status="Shutdown", SO2_mg_Nm3=np.nan, NOx_mg_Nm3=np.nan, PM_mg_Nm3=np.nan, O2_pct=np.nan,
                       Flue_Gas_Flow_Nm3_h=np.nan, Sulfur_pct_ar=float(af.loc[d, "Total_Sulfur_pct_ar"]), Remarks="Unit shutdown")
            recs.append(rec)
            continue
        s = float(af.loc[d, "Total_Sulfur_pct_ar"])
        gcv = float(af.loc[d, "GCV_kcal_kg_ar"])
        eff = ev_so2.get(t, float(np.clip(rng.normal(SO2_EFF_MEAN, SO2_EFF_SD), 0.40, 0.70)))
        so2 = SO2_K * (s / 0.20) * (1 - eff) * float(rng.normal(1.0, 0.03))
        nox = nox_spike.get(t, float(np.clip(NOX_BASE + NOX_SLOPE * (load - 90) + rng.normal(0, NOX_SD), 180, 520)))
        pm = ev_pm.get(t, float(np.clip(PM_BASE + PM_SLOPE * (load - 90) + rng.normal(0, PM_SD), 15, 70)))
        o2 = float(np.clip(O2_MEAN + O2_LOW_LOAD_SLOPE * (90 - load) + rng.normal(0, O2_SD), 4.8, 8.5))
        gj_per_h = coal / hrs * gcv * 4.1868 / 1000.0
        flow = gj_per_h * VD_NM3_GJ * 21.0 / (21.0 - o2) * float(rng.normal(1.0, 0.015))
        remark = ""
        if t in ev_so2:
            remark = "Limestone feed interrupted - SO2 high"
        elif t in ev_pm:
            remark = "ESP field trip - particulate high"
        elif t in nox_spike:
            remark = "Burner tuning in progress"
        elif hrs < 24:
            remark = "Unit tripped - partial day average"
        rec.update(SO2_mg_Nm3=round(so2, 1), NOx_mg_Nm3=round(nox, 1), PM_mg_Nm3=round(pm, 1), O2_pct=round(o2, 1),
                   Flue_Gas_Flow_Nm3_h=int(round(flow)), Sulfur_pct_ar=s, Remarks=remark)
        if t in cal_days:
            rec.update(Status="Calibration", SO2_mg_Nm3=np.nan, NOx_mg_Nm3=np.nan, PM_mg_Nm3=np.nan, O2_pct=np.nan,
                       Flue_Gas_Flow_Nm3_h=np.nan, Remarks="CEMS calibration")
        recs.append(rec)

key = pd.DataFrame(recs)
key["SO2_Exceed"] = key.SO2_mg_Nm3 > LIMITS["SO2"]
key["NOx_Exceed"] = key.NOx_mg_Nm3 > LIMITS["NOx"]
key["PM_Exceed"] = key.PM_mg_Nm3 > LIMITS["PM"]
key.to_csv(CLEAN_DIR / "fact_emissions_cems.csv", index=False)

# ======================= 3. FILE EXCEL MENTAH =======================
F = "Calibri"
f_base, f_bold = Font(name=F, size=10), Font(name=F, size=10, bold=True)
f_title = Font(name=F, size=12, bold=True)
f_hdr = Font(name=F, size=10, bold=True, color="FFFFFF")
fill_hdr = PatternFill("solid", fgColor="1F4E78")
fill_sub = PatternFill("solid", fgColor="DDEBF7")
side = Side(style="thin", color="999999")
border = Border(left=side, right=side, top=side, bottom=side)
center = Alignment(horizontal="center", vertical="center", wrap_text=True)

HEAD = ["Date", "SO2 (mg/Nm³)", "NOx (mg/Nm³)", "Particulate (mg/Nm³)", "O2 (%)", "Flue Gas Flow (Nm³/h)", "Remarks"]
KEYS = ["SO2_mg_Nm3", "NOx_mg_Nm3", "PM_mg_Nm3", "O2_pct", "Flue_Gas_Flow_Nm3_h"]
FILE = f"emissions_cems_{YEAR}.xlsx"
register = []
wb = Workbook()
wb.remove(wb.active)

for u in (1, 2):
    sub = key[key.Unit == f"Unit {u}"].reset_index(drop=True)
    ws = wb.create_sheet(f"Unit {u}")
    ws["A1"] = f"LAPORAN RATA-RATA HARIAN CEMS - Unit {u} - {PLANT}"
    ws["A1"].font = f_title
    ws["A2"] = f"Departemen Lingkungan | Periode: Januari - Desember {YEAR} | Kondisi gas buang kering, 6% O2 (SO2, NOx, Particulate)"
    ws["A2"].font = f_bold
    ws["A3"] = "Sumber: CEMS cerobong, rata-rata jam operasi harian"
    ws["A3"].font = Font(name=F, size=9, italic=True)
    for r in (1, 2, 3):
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(HEAD))
    for c, h in enumerate(HEAD, 1):
        cell = ws.cell(row=5, column=c, value=h)
        cell.font, cell.fill, cell.border, cell.alignment = f_hdr, fill_hdr, border, center
    ws.row_dimensions[5].height = 34

    num_ok = [(i, j) for i in range(len(sub)) for j in range(4) if sub.Status[i] == "Operating"]
    pick = rng.choice(len(num_ok), size=N_COMMA_PER_SHEET, replace=False)
    comma = {num_ok[int(p)] for p in pick}

    for i in range(len(sub)):
        r = 6 + i
        d = pd.Timestamp(sub.Date[i]).date()
        c = ws.cell(row=r, column=1, value=d)
        c.number_format, c.font, c.border = "dd-mmm-yy", f_base, border
        c.alignment = Alignment(horizontal="center")
        st = sub.Status[i]
        for j, k in enumerate(KEYS):
            col = 2 + j
            v = sub[k][i]
            if st == "Shutdown":
                val = "-"
                register.append(dict(File=FILE, Sheet=ws.title, Cell=f"{get_column_letter(col)}{r}", Context=d.isoformat(),
                                     Item=HEAD[col - 1], Issue="Unit shutdown seharian: '-' (teks)", Clean_Value=""))
            elif st == "Calibration":
                val = "N/A"
                register.append(dict(File=FILE, Sheet=ws.title, Cell=f"{get_column_letter(col)}{r}", Context=d.isoformat(),
                                     Item=HEAD[col - 1], Issue="Hari kalibrasi CEMS: 'N/A' (teks), data tidak tersedia", Clean_Value=""))
            elif (i, j) in comma:
                val = f"{float(v):.1f}".replace(".", ",")
                register.append(dict(File=FILE, Sheet=ws.title, Cell=f"{get_column_letter(col)}{r}", Context=d.isoformat(),
                                     Item=HEAD[col - 1], Issue="Angka tersimpan sebagai teks (koma desimal)", Clean_Value=float(v)))
            else:
                val = int(v) if k == "Flue_Gas_Flow_Nm3_h" else float(v)
            cell = ws.cell(row=r, column=col, value=val)
            cell.font, cell.border = f_base, border
            cell.number_format = "#,##0" if k == "Flue_Gas_Flow_Nm3_h" else "0.0"
            cell.alignment = Alignment(horizontal="right")
        rm = ws.cell(row=r, column=len(HEAD), value=(sub.Remarks[i] if sub.Remarks[i] else None))
        rm.font, rm.border = f_base, border

    last = 6 + len(sub) - 1
    avg = last + 2
    ws.cell(row=avg, column=1, value="RATA-RATA")
    for col in range(2, 7):
        L = get_column_letter(col)
        cell = ws.cell(row=avg, column=col, value=f"=AVERAGE({L}6:{L}{last})")
        cell.number_format = "#,##0" if col == 6 else "0.0"
    ws.cell(row=avg + 1, column=1, value="Baku mutu")
    for col, v in ((2, LIMITS["SO2"]), (3, LIMITS["NOx"]), (4, LIMITS["PM"])):
        ws.cell(row=avg + 1, column=col, value=v)
    for r in (avg, avg + 1):
        for col in range(1, len(HEAD) + 1):
            cell = ws.cell(row=r, column=col)
            cell.font, cell.fill, cell.border = f_bold, fill_sub, border
    ws.cell(row=avg + 3, column=1, value="Dibuat oleh: Operator CEMS").font = f_base
    ws.cell(row=avg + 4, column=1, value="Diperiksa oleh: Supervisor Lingkungan").font = f_base
    for col, w in enumerate([14, 14, 14, 18, 10, 20, 42], 1):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "B6"
wb.save(RAW_DIR / FILE)

reg = pd.DataFrame(register)
reg.to_csv(DOCS_DIR / "data_issue_register_emissions_cems.csv", index=False)

# ======================= 4. DOKUMEN ISU DATA =======================
n_sd = int((key.Status == "Shutdown").sum())
n_cal = int((key.Status == "Calibration").sum())
n_cm = int(reg.Issue.str.contains("koma").sum())
lines = [
    f"# Catatan data mentah: emissions_cems_{YEAR}.xlsx (FIKTIF)",
    "",
    "## Isi file",
    "- 2 sheet (Unit 1, Unit 2), 365 baris harian per sheet, header di baris 5, data mulai baris 6",
    "- Kolom: Date, SO2, NOx, Particulate (mg/Nm3), O2 (%), Flue Gas Flow (Nm3/h), Remarks",
    "- Tidak ada kolom Unit di dalam sheet; unit ada di nama sheet dan judul",
    "- CEMS tidak dipakai untuk CO2 (CO2 dihitung lewat Metode-3 dari data batubara dan unburned carbon)",
    "",
    "## Isu yang sengaja ada",
    f"- {n_sd} baris unit shutdown seharian: semua kolom '-' (teks)",
    f"- {n_cal} hari kalibrasi CEMS ({N_CAL_PER_UNIT} per unit): semua kolom 'N/A' (teks), Remarks 'CEMS calibration'",
    f"- {n_cm} angka bertipe teks dengan koma desimal ({N_COMMA_PER_SHEET} per sheet)",
    "- Baris 'RATA-RATA' (rumus AVERAGE, mengabaikan teks) dan baris 'Baku mutu' di bawah data, lalu tanda tangan",
    "- Hari unit trip sebagian: rata-rata jam operasi, Remarks 'Unit tripped - partial day average'",
    "",
    "## Hubungan antar angka (kunci jawaban: clean/fact_emissions_cems.csv)",
    "- SO2 mengikuti Total Sulfur (% ar) batubara as fired pada tanggal itu, dikurangi efisiensi desulfurisasi",
    "- NOx naik dengan beban unit; O2 naik saat beban rendah",
    "- Flue gas flow dari pemakaian batubara per jam operasi, GCV as fired, dan O2",
    f"- Hari melewati baku mutu: SO2 {int(key.SO2_Exceed.sum())}, NOx {int(key.NOx_Exceed.sum())}, Particulate {int(key.PM_Exceed.sum())} hari-unit",
    "",
    "## Ukuran yang bisa dibuat",
    "- Rata-rata konsentrasi ditimbang jam operasi, hari melewati baku mutu, persentase kepatuhan",
    "- Beban emisi (ton) = konsentrasi x flue gas flow x jam operasi / 10^9; intensitas (kg per MWh gross)",
]
(DOCS_DIR / "data_issue_log_emissions_cems.md").write_text("\n".join(lines), encoding="utf-8")

op = key[key.Status == "Operating"]
print(f"OK: {RAW_DIR / FILE}")
print(f"Baris: {len(key)} | shutdown {n_sd} | kalibrasi {n_cal} | operasi {len(op)} | teks koma {n_cm}")
print(f"SO2 rata-rata {op.SO2_mg_Nm3.mean():.1f} (maks {op.SO2_mg_Nm3.max():.1f}) | NOx {op.NOx_mg_Nm3.mean():.1f} (maks {op.NOx_mg_Nm3.max():.1f}) | "
      f"PM {op.PM_mg_Nm3.mean():.1f} (maks {op.PM_mg_Nm3.max():.1f}) | O2 {op.O2_pct.mean():.2f}")
print(f"Flue gas flow: {op.Flue_Gas_Flow_Nm3_h.mean():,.0f} (min {op.Flue_Gas_Flow_Nm3_h.min():,.0f}, maks {op.Flue_Gas_Flow_Nm3_h.max():,.0f})")
print(f"Melewati baku mutu (hari-unit): SO2 {int(key.SO2_Exceed.sum())} | NOx {int(key.NOx_Exceed.sum())} | PM {int(key.PM_Exceed.sum())}")
print(f"Korelasi SO2 dengan sulfur: {op.SO2_mg_Nm3.corr(op.Sulfur_pct_ar):.2f}")
