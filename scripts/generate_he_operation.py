"""
Generator data sintetis: logsheet harian Heavy Equipment (HE) coal handling PLTU mulut tambang fiktif.

Syarat: jalankan generate_generation_log.py lalu generate_coal_receiving.py lebih dulu
(beban kerja alat mengikuti Coal Received dan Coal Transfer di clean/fact_coal_receiving.csv).

File mentah:
  raw/he_operation/he_operation_2025.xlsx -> 12 sheet bulanan (logsheet), baris = tanggal

Armada fiktif (5 unit): BD-01, BD-02 (Bulldozer), WL-01, WL-02 (Wheel Loader), EX-01 (Excavator)
Kolom per alat (3 kolom, header 2 level): Working Hours (h) | Breakdown Hours (h) | Fuel Consumption (L)
Kolom lain: Date, Remarks (bahasa Inggris)

Aturan data:
  - Working + Breakdown <= 24 jam; sisa = standby/istirahat (dihitung sendiri di Power BI)
  - Fuel = Working Hours x konsumsi per jam (beda tiap tipe alat); jam jalan 0 -> fuel 0
  - Alat tidak jalan seharian (working 0) ditulis '-' pada Working Hours dan Fuel; Breakdown selalu angka
  - Bulldozer mengikuti Coal Received (menata/memadatkan stockpile), loader mengikuti Coal Transfer
    (mengisi hopper/reclaim), excavator cadangan; unit pasangan menutup saat satu unit breakdown

Output kunci jawaban:
  clean/fact_he_operation.csv
  docs/data_issue_log_he_operation.md, docs/data_issue_register_he_operation.csv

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
SEED = 2525
YEAR = 2025
PLANT = "PLTU CONTOH 2 x 100 MW (fiktif)"
FLEET = [  # kode, tipe, rata-rata L/jam, jumlah kejadian breakdown setahun
    ("BD-01", "Bulldozer", 21.0, 9),
    ("BD-02", "Bulldozer", 21.0, 9),
    ("WL-01", "Wheel Loader", 14.5, 8),
    ("WL-02", "Wheel Loader", 14.5, 8),
    ("EX-01", "Excavator", 19.0, 5),
]
DEMAND_BASE = {"Bulldozer": 27.0, "Wheel Loader": 28.0, "Excavator": 6.5}   # jam kerja total per tipe, hari normal
ALLOWANCE_H = 2.5               # jam non-produktif per hari (pergantian shift, istirahat, refuel)
SWAP_MONTH = 9                  # bulan dengan urutan sub-kolom berbeda (Breakdown, Working, Fuel)
N_COMMA_PER_SHEET = 3           # angka bertipe teks (koma desimal) per sheet
CAUSES = ["hydraulic hose leak", "engine overheating", "electrical fault", "transmission issue",
          "track/tyre damage", "brake system fault", "fuel system clogged"]

MONTH_EN = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
MONTH_ID = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September",
            "Oktober", "November", "Desember"]

ROOT = Path(__file__).resolve().parent.parent
RAW_DIR = ROOT / "raw" / "he_operation"
CLEAN_DIR = ROOT / "clean"
DOCS_DIR = ROOT / "docs"
for p in (RAW_DIR, CLEAN_DIR, DOCS_DIR):
    p.mkdir(parents=True, exist_ok=True)

rng = np.random.default_rng(SEED)

# ======================= 1. BEBAN KERJA DARI COAL RECEIVING =======================
cr = pd.read_csv(CLEAN_DIR / "fact_coal_receiving.csv", keep_default_na=False)
dates = pd.to_datetime(cr.Date)
n = len(cr)
act_recv = (cr.Coal_Received_Ton / cr.Coal_Received_Ton.mean()).values
act_tr = (cr.Coal_Transfer_Ton / cr.Coal_Transfer_Ton.mean()).values
rain_day = cr.Remarks.str.startswith("Heavy rain").values
codes = [f[0] for f in FLEET]
ci = {c: i for i, c in enumerate(codes)}
types = {f[0]: f[1] for f in FLEET}

# ======================= 2. KEJADIAN BREAKDOWN =======================
bd = {c: np.zeros(n) for c in codes}
ev_start = {c: {} for c in codes}      # hari mulai -> penyebab
ev_cont = {c: set() for c in codes}    # hari lanjutan multi-hari
peers = {"BD-01": ["BD-02"], "BD-02": ["BD-01"], "WL-01": ["WL-02"], "WL-02": ["WL-01"], "EX-01": []}


def place(code, start, hours_list):
    """Pasang kejadian jika tidak bertabrakan dengan kejadian unit itu sendiri atau unit pasangannya."""
    days = range(start, start + len(hours_list))
    if days[-1] >= n:
        return False
    for d in days:
        if bd[code][max(d - 1, 0)] > 0 or bd[code][d] > 0 or bd[code][min(d + 1, n - 1)] > 0:
            return False
        if any(bd[p][d] > 0 for p in peers[code]):
            return False
    for k, h in zip(days, hours_list):
        bd[code][k] = h
        if k != start:
            ev_cont[code].add(k)
    ev_start[code][start] = str(rng.choice(CAUSES))
    return True


for code, _, _, nev in FLEET:
    placed = 0
    guard = 0
    while placed < nev and guard < 2000:
        guard += 1
        r = rng.random()
        if r < 0.70:
            hl = [round(float(rng.uniform(2, 10)) * 2) / 2]
        elif r < 0.90:
            hl = [24.0]
        else:
            hl = [24.0] * int(rng.integers(2, 5))
        if place(code, int(rng.integers(0, n)), hl):
            placed += 1

# ======================= 3. JAM KERJA DAN FUEL =======================
wh = {c: np.zeros(n) for c in codes}
fuel = {c: np.zeros(n) for c in codes}
lph = {f[0]: f[2] * float(rng.normal(1.0, 0.03)) for f in FLEET}


def r05(x):
    return np.floor(x * 2) / 2


for t in range(n):
    cap = {c: max(0.0, float(r05(24 - bd[c][t] - ALLOWANCE_H))) for c in codes}
    for typ, a_arr in (("Bulldozer", act_recv), ("Wheel Loader", act_tr)):
        u = [c for c in codes if types[c] == typ]
        d = DEMAND_BASE[typ] * (0.5 + 0.5 * a_arr[t]) * float(rng.normal(1.0, 0.06))
        if rain_day[t] and typ == "Bulldozer":
            d *= 0.85
        s = 0.5 + float(rng.normal(0, 0.03))
        h = {u[0]: d * s, u[1]: d * (1 - s)}
        for a, b in ((u[0], u[1]), (u[1], u[0])):
            if h[a] > cap[a]:
                h[b] += h[a] - cap[a]
                h[a] = cap[a]
        for c in u:
            wh[c][t] = float(r05(min(max(h[c], 0.0), cap[c])))
    wl_down = any(bd[c][t] >= 8 for c in codes if types[c] == "Wheel Loader")
    d_ex = DEMAND_BASE["Excavator"] * (0.4 + 0.6 * act_recv[t]) * float(rng.normal(1.0, 0.25))
    if wl_down:
        d_ex += 3.0
    if rng.random() < 0.12:
        d_ex = 0.0
    wh["EX-01"][t] = float(r05(min(max(d_ex, 0.0), cap["EX-01"])))
    for c in codes:
        fuel[c][t] = round(wh[c][t] * lph[c] * float(rng.normal(1.0, 0.05))) if wh[c][t] > 0 else 0

# ======================= 4. REMARKS HARIAN (bahasa Inggris) =======================
remarks = []
for t in range(n):
    parts = []
    for c in codes:
        if t in ev_start[c]:
            parts.append(f"{c} breakdown - {ev_start[c][t]}")
        elif t in ev_cont[c]:
            parts.append(f"{c} under repair - waiting spare part")
    if rain_day[t] and cr.Remarks.iloc[t] == "Heavy rain - hauling road closed":
        parts.append("Heavy rain - stockpile operation limited")
    remarks.append("; ".join(parts[:2]))

recs = []
for t in range(n):
    for c in codes:
        recs.append(dict(Date=cr.Date.iloc[t], Equipment_Code=c, Equipment_Type=types[c],
                         Working_Hours=float(wh[c][t]), Breakdown_Hours=float(bd[c][t]),
                         Fuel_L=float(fuel[c][t]), Day_Remarks=remarks[t]))
key = pd.DataFrame(recs)
key.to_csv(CLEAN_DIR / "fact_he_operation.csv", index=False)

# ======================= 5. FILE EXCEL MENTAH =======================
F = "Calibri"
f_base, f_bold = Font(name=F, size=10), Font(name=F, size=10, bold=True)
f_title = Font(name=F, size=12, bold=True)
f_hdr = Font(name=F, size=10, bold=True, color="FFFFFF")
fill_hdr = PatternFill("solid", fgColor="1F4E78")
fill_hdr2 = PatternFill("solid", fgColor="2E75B6")
side = Side(style="thin", color="999999")
border = Border(left=side, right=side, top=side, bottom=side)
center = Alignment(horizontal="center", vertical="center", wrap_text=True)

SUB = {"W": "Working Hours (h)", "B": "Breakdown Hours (h)", "F": "Fuel Consumption (L)"}
FILE = f"he_operation_{YEAR}.xlsx"
register = []
wb = Workbook()
wb.remove(wb.active)
NCOL = 1 + 3 * len(FLEET) + 1

for m in range(1, 13):
    idx = [t for t in range(n) if dates.iloc[t].month == m]
    order = ["B", "W", "F"] if m == SWAP_MONTH else ["W", "B", "F"]
    ws = wb.create_sheet(f"{MONTH_EN[m - 1]} {YEAR}")
    ws["A1"] = f"LOGSHEET HARIAN HEAVY EQUIPMENT COAL HANDLING - {PLANT}"
    ws["A1"].font = f_title
    ws["A2"] = f"Departemen Coal Handling | Periode: {MONTH_ID[m - 1]} {YEAR} | Satuan: jam, liter"
    ws["A2"].font = f_bold
    ws["A3"] = "Sumber: hour meter alat dan pencatatan operator"
    ws["A3"].font = Font(name=F, size=9, italic=True)
    for r in (1, 2, 3):
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=NCOL)

    ws.cell(row=5, column=1, value="Date")
    ws.merge_cells(start_row=5, start_column=1, end_row=6, end_column=1)
    for e, c in enumerate(codes):
        c0 = 2 + 3 * e
        ws.cell(row=5, column=c0, value=c)
        ws.merge_cells(start_row=5, start_column=c0, end_row=5, end_column=c0 + 2)
        for j, k in enumerate(order):
            ws.cell(row=6, column=c0 + j, value=SUB[k])
    ws.cell(row=5, column=NCOL, value="Remarks")
    ws.merge_cells(start_row=5, start_column=NCOL, end_row=6, end_column=NCOL)
    for r in (5, 6):
        for col in range(1, NCOL + 1):
            cell = ws.cell(row=r, column=col)
            cell.font, cell.border, cell.alignment = f_hdr, border, center
            cell.fill = fill_hdr if r == 5 else fill_hdr2
    ws.row_dimensions[6].height = 32

    # sel angka dengan .5 -> kandidat teks koma desimal (Working / Breakdown)
    cand = []
    for i, t in enumerate(idx):
        for e, c in enumerate(codes):
            for j, k in enumerate(order):
                if k == "F":
                    continue
                v = wh[c][t] if k == "W" else bd[c][t]
                if v > 0 and abs(v - round(v)) > 1e-9:
                    cand.append((i, e, j))
    pick = rng.choice(len(cand), size=min(N_COMMA_PER_SHEET, len(cand)), replace=False)
    comma = {cand[int(p)] for p in pick}

    for i, t in enumerate(idx):
        r = 7 + i
        d = dates.iloc[t].date()
        cell = ws.cell(row=r, column=1, value=d)
        cell.number_format, cell.font, cell.border = "dd-mmm-yy", f_base, border
        cell.alignment = Alignment(horizontal="center")
        for e, c in enumerate(codes):
            for j, k in enumerate(order):
                col = 2 + 3 * e + j
                if k == "W":
                    v = float(wh[c][t])
                    val = "-" if v == 0 else v
                elif k == "B":
                    v = float(bd[c][t])
                    val = v
                else:
                    v = float(fuel[c][t])
                    val = "-" if v == 0 else int(v)
                if k == "W" and v == 0 or k == "F" and v == 0:
                    register.append(dict(File=FILE, Sheet=ws.title, Cell=f"{get_column_letter(col)}{r}",
                                         Context=f"{d.isoformat()} {c}", Item=SUB[k],
                                         Issue="Alat tidak jalan seharian ditulis '-' (teks), bukan 0", Clean_Value=0.0))
                elif (i, e, j) in comma:
                    val = f"{v:.1f}".replace(".", ",")
                    register.append(dict(File=FILE, Sheet=ws.title, Cell=f"{get_column_letter(col)}{r}",
                                         Context=f"{d.isoformat()} {c}", Item=SUB[k],
                                         Issue="Angka tersimpan sebagai teks (koma desimal)", Clean_Value=v))
                cell = ws.cell(row=r, column=col, value=val)
                cell.font, cell.border = f_base, border
                cell.number_format = "#,##0" if k == "F" else "0.0"
                cell.alignment = Alignment(horizontal="right")
        rm = ws.cell(row=r, column=NCOL, value=(remarks[t] if remarks[t] else None))
        rm.font, rm.border = f_base, border

    last = 7 + len(idx) - 1
    tot = last + 2
    ws.cell(row=tot, column=1, value="TOTAL").font = f_bold
    for col in range(2, NCOL):
        L = get_column_letter(col)
        t_ = ws.cell(row=tot, column=col, value=f"=SUM({L}7:{L}{last})")
        t_.font = f_bold
        t_.number_format = "#,##0" if order[(col - 2) % 3] == "F" else "0.0"
    ws.cell(row=tot + 2, column=1, value="Dibuat oleh: Operator Coal Handling").font = f_base
    ws.cell(row=tot + 3, column=1, value="Diperiksa oleh: Supervisor Coal Handling").font = f_base
    ws.column_dimensions["A"].width = 12
    for col in range(2, NCOL):
        ws.column_dimensions[get_column_letter(col)].width = 12
    ws.column_dimensions[get_column_letter(NCOL)].width = 46
    ws.freeze_panes = "B7"
wb.save(RAW_DIR / FILE)

reg = pd.DataFrame(register)
reg.to_csv(DOCS_DIR / "data_issue_register_he_operation.csv", index=False)

# ======================= 6. DOKUMEN ISU DATA =======================
n_comma = int(reg.Issue.str.contains("teks \\(koma").sum())
n_dash = int(reg.Issue.str.contains("seharian").sum())
tot_fuel, tot_recv = key.Fuel_L.sum(), cr.Coal_Received_Ton.sum()
lines = [
    f"# Catatan data mentah: he_operation_{YEAR}.xlsx (FIKTIF)",
    "",
    "## Isi file",
    "- 12 sheet bulanan (Jan 2025 ... Dec 2025), 3 baris judul, header 2 level di baris 5-6, data mulai baris 7",
    "- Alat: BD-01, BD-02 (Bulldozer), WL-01, WL-02 (Wheel Loader), EX-01 (Excavator); 3 kolom per alat",
    "- Kolom per alat: Working Hours (h), Breakdown Hours (h), Fuel Consumption (L); kolom terakhir Remarks",
    "- Tipe alat tidak ada di file; turunkan dari kode alat (Dim_Equipment)",
    "",
    "## Isu yang sengaja ada",
    f"- Header dua level (kode alat digabung di atas 3 sub-kolom), harus dipecah per alat lalu di-unpivot",
    f"- Sheet {MONTH_EN[SWAP_MONTH - 1]} {YEAR}: urutan sub-kolom berbeda (Breakdown, Working, Fuel); sheet lain (Working, Breakdown, Fuel)",
    f"- {n_comma} angka jam bertipe teks dengan koma desimal ({N_COMMA_PER_SHEET} per sheet)",
    f"- {n_dash} sel '-' pada Working Hours / Fuel saat alat tidak jalan seharian (harus jadi 0); Breakdown selalu angka",
    "- Baris TOTAL berisi rumus SUM yang melewatkan sel teks, lalu baris tanda tangan di bawah data",
    "- Remarks bahasa Inggris; satu catatan per hari (bukan per alat), banyak yang kosong",
    "",
    "## Hubungan antar angka (kunci jawaban: clean/fact_he_operation.csv)",
    "- Working Hours + Breakdown Hours <= 24 jam; sisanya standby/non-produktif",
    "- Fuel = Working Hours x L/jam per tipe (Bulldozer ~21, Wheel Loader ~14,5, Excavator ~19); jam 0 -> fuel 0",
    "- Bulldozer mengikuti Coal Received, Wheel Loader mengikuti Coal Transfer",
    "",
    "## Ukuran yang bisa dibuat",
    "- Running Hours, Breakdown Hours, Fuel (L), Fuel per Jam (L/h) = sum fuel / sum jam kerja",
    "- Utilization = Working Hours / 24 jam per alat per hari; Standby = 24 - Working - Breakdown",
    "- Fuel per Coal Received (L/ton) = sum fuel semua HE / sum Coal Received",
]
(DOCS_DIR / "data_issue_log_he_operation.md").write_text("\n".join(lines), encoding="utf-8")

print(f"OK: {RAW_DIR / FILE}")
print(f"Total fuel {tot_fuel:,.0f} L | jam kerja {key.Working_Hours.sum():,.1f} | breakdown {key.Breakdown_Hours.sum():,.1f}")
print(f"Fuel per Coal Received: {tot_fuel / tot_recv:.4f} L/ton")
print(f"Sel teks koma: {n_comma} | sel '-': {n_dash}")
g = key.groupby("Equipment_Code").agg(wh=("Working_Hours", "sum"), bd=("Breakdown_Hours", "sum"), fuel=("Fuel_L", "sum"))
g["avg_h_day"] = (g.wh / n).round(1)
g["L_per_h"] = (g.fuel / g.wh).round(2)
print(g.round(1))
