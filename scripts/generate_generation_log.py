"""
Generator data sintetis: generation_log (laporan operasi harian PLTU fiktif 2 x 100 MW).

Kolom laporan mentah per unit: Gross, Net, Coal Consumption, Steam Production, Operating Hours, Remarks.
Auxiliary power (= Gross - Net), average load, steam ratio, dan heat rate TIDAK ada di file mentah;
semuanya dihitung sendiri saat cleaning / di DAX. Nilainya tersedia di kunci jawaban.

Output (relatif terhadap folder proyek):
  raw/generation_log/generation_log_2025-MM.xlsx   -> 12 file mentah
  clean/fact_generation.csv                        -> kunci jawaban
  clean/daily_coal_quality_driver.csv              -> GCV & moisture harian (untuk generator coal_lab nanti)
  docs/data_issue_log.md, docs/data_issue_register.csv

Semua data FIKTIF. Parameter ada di bagian atas supaya mudah diubah.
"""
from pathlib import Path
from datetime import date, timedelta
import calendar

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

# ======================= PARAMETER =======================
SEED = 2025
YEAR = 2025
COMPANY = "PT CONTOH LISTRIK NUSANTARA (fiktif)"
PLANT = "PLTU CONTOH 2 x 100 MW (fiktif)"

# Batubara kalori rendah (basis as received)
GCV_FIRED_MIN, GCV_FIRED_MAX = 3300, 3450   # GCV as fired (kcal/kg)
TM_MIN, TM_MAX = 37.0, 43.0                 # total moisture (% ar)

BASE_LOAD_MW = 92.5                         # rata-rata beban gross hari kerja
LOAD_SD = 3.5
WEEKEND_DROP_MW = 4.5
LOAD_LIMIT_TM = 42.3                        # moisture di atas ini -> load limit

BASE_NET_HEAT_RATE = 3250                   # kcal/kWh pada beban 95 MW
HR_PER_MW_LOWLOAD = 6.0                     # kenaikan heat rate per MW di bawah 95 MW
HR_PER_TM_PCT = 25.0                        # kenaikan heat rate per 1% total moisture di atas 40%

# Steam ratio = steam production (ton) / gross generation (MWh), dibatasi 3.0 - 3.3
STEAM_RATIO_MIN, STEAM_RATIO_MAX = 3.0, 3.3
STEAM_RATIO_BASE = 3.15
STEAM_RATIO_PER_MW_LOWLOAD = 0.004          # sedikit naik saat beban rendah
STEAM_RATIO_NOISE = 0.04

PLANNED = {                                 # shutdown terjadwal (mulai, selesai) per unit
    1: (date(YEAR, 3, 10), date(YEAR, 3, 17)),
    2: (date(YEAR, 8, 4), date(YEAR, 8, 12)),
}
FORCED_PER_UNIT = 6                         # gangguan/derating acak per unit per tahun
FORCED_CAUSES = [
    "Trip - coal feeder fault",
    "Trip - low drum level",
    "Derating - mill fault",
    "Trip - ID fan fault",
    "Trip - tube leak (under inspection)",
]
ODD_ORDER_MONTH = 7                         # bulan dengan urutan kolom Coal / Steam tertukar
N_COMMA = 3                                 # angka bertipe teks (koma desimal) per file

# ======================= PATH =======================
ROOT = Path(__file__).resolve().parent.parent
RAW_DIR = ROOT / "raw" / "generation_log"
CLEAN_DIR = ROOT / "clean"
DOCS_DIR = ROOT / "docs"
for p in (RAW_DIR, CLEAN_DIR, DOCS_DIR):
    p.mkdir(parents=True, exist_ok=True)

rng = np.random.default_rng(SEED)
rng_steam = np.random.default_rng(SEED + 1)   # terpisah, supaya angka lain tidak ikut berubah

# ======================= 1. SIMULASI HARIAN =======================
days = pd.date_range(f"{YEAR}-01-01", f"{YEAR}-12-31")
n = len(days)
doy = days.dayofyear.values

tm_mean = 40.2 + 1.9 * np.cos(2 * np.pi * (doy - 20) / 365)   # puncak basah sekitar Januari
noise = np.zeros(n)
for i in range(1, n):
    noise[i] = 0.7 * noise[i - 1] + rng.normal(0, 0.45)
tm = np.clip(tm_mean + noise, TM_MIN, TM_MAX)
gcv = np.clip(3375 - 22 * (tm - 40) + rng.normal(0, 10, n), GCV_FIRED_MIN, GCV_FIRED_MAX)

driver = pd.DataFrame({
    "Date": days.date,
    "GCV_ar_as_fired_kcal_kg": gcv.round(0).astype(int),
    "Total_Moisture_pct_ar": tm.round(1),
})

# Gangguan acak: di luar jendela shutdown terjadwal (+/- 2 hari) KEDUA unit, dan tidak pada hari
# yang sama dengan gangguan unit lain (pembangkit tidak pernah mati total).
forced, forced_days = {}, set()


def blocked(d):
    return any(ps - timedelta(days=2) <= d <= pe + timedelta(days=2) for ps, pe in PLANNED.values())


for u in (1, 2):
    ok = [i for i, d in enumerate(days.date) if not blocked(d) and i not in forced_days]
    picks = rng.choice(ok, size=FORCED_PER_UNIT, replace=False)
    for i in picks:
        lost = int(rng.choice([3, 5, 6, 8, 10, 12, 24], p=[.15, .15, .15, .15, .15, .10, .15]))
        cause = FORCED_CAUSES[int(rng.integers(len(FORCED_CAUSES)))]
        forced[(u, int(i))] = (lost, cause)
        forced_days.add(int(i))

records = []
for u in (1, 2):
    ps, pe = PLANNED[u]
    for i, d in enumerate(days.date):
        remark, hours, startup = "", 24.0, False
        if ps <= d <= pe:
            hours = 0.0
            remark = "Planned shutdown - overhaul" if d == ps else "Planned shutdown"
        elif d == pe + timedelta(days=1):
            startup, remark = True, "Start up after overhaul"
        if (u, i) in forced:
            lost, cause = forced[(u, i)]
            hours = float(24 - lost)
            remark = cause
        if hours == 0:
            gross = aux = net = coal = steam = 0.0
        else:
            load = BASE_LOAD_MW - (WEEKEND_DROP_MW if d.weekday() >= 5 else 0) + rng.normal(0, LOAD_SD)
            if tm[i] > LOAD_LIMIT_TM:
                load = min(load, rng.uniform(84, 89))
                remark = remark or "Load limit - coal quality (high moisture)"
            if startup:
                load = rng.uniform(62, 78)
            load = float(np.clip(load, 60 if startup else 65, 99.5))
            gross = round(load * hours, 1)
            aux_frac = float(np.clip(0.082 + 0.0009 * (95 - load) + rng.normal(0, 0.002), 0.075, 0.105))
            aux = round(gross * aux_frac, 1)
            net = round(gross - aux, 1)
            hr = float(np.clip(BASE_NET_HEAT_RATE + HR_PER_MW_LOWLOAD * (95 - load)
                               + HR_PER_TM_PCT * (tm[i] - 40) + rng.normal(0, 20), 3200, 3650))
            coal = round(net * hr / gcv[i], 1)          # MWh x kcal/kWh / (kcal/kg) = ton
            ratio = float(np.clip(STEAM_RATIO_BASE + STEAM_RATIO_PER_MW_LOWLOAD * (95 - load)
                                  + rng_steam.normal(0, STEAM_RATIO_NOISE),
                                  STEAM_RATIO_MIN + 0.005, STEAM_RATIO_MAX - 0.005))
            steam = round(gross * ratio, 1)
        records.append(dict(Date=d, Unit=f"Unit {u}", UnitNo=u, Gross_MWh=gross, Net_MWh=net,
                            Coal_Ton=coal, Steam_Ton=steam, Operating_Hours=hours, Remarks=remark,
                            Aux_MWh=round(gross - net, 1)))

fact = pd.DataFrame(records)
op = fact.Operating_Hours > 0
fact["Aux_Pct"] = np.where(op, (fact.Aux_MWh / fact.Gross_MWh.where(op) * 100).round(2), np.nan)
fact["Avg_Load_MW"] = np.where(op, (fact.Gross_MWh / fact.Operating_Hours.where(op)).round(1), 0.0)
fact["Steam_Ratio_t_per_MWh"] = np.where(op, (fact.Steam_Ton / fact.Gross_MWh.where(op)).round(3), np.nan)
fact["Net_Heat_Rate_kcal_kWh"] = np.nan
gcv_by_date = dict(zip(days.date, gcv))
for idx, r in fact[op].iterrows():
    fact.at[idx, "Net_Heat_Rate_kcal_kWh"] = round(r.Coal_Ton * gcv_by_date[r.Date] / r.Net_MWh, 0)

# ======================= 2. KUNCI JAWABAN =======================
key_cols = ["Date", "Unit", "Gross_MWh", "Net_MWh", "Coal_Ton", "Steam_Ton", "Operating_Hours", "Remarks",
            # kolom turunan (tidak ada di file mentah; dihitung sendiri saat cleaning / DAX)
            "Aux_MWh", "Aux_Pct", "Avg_Load_MW", "Steam_Ratio_t_per_MWh", "Net_Heat_Rate_kcal_kWh"]
key = fact[key_cols].copy()
key["Date"] = pd.to_datetime(key["Date"]).dt.strftime("%Y-%m-%d")
key.to_csv(CLEAN_DIR / "fact_generation.csv", index=False)
driver.to_csv(CLEAN_DIR / "daily_coal_quality_driver.csv", index=False)

# ======================= 3. FILE EXCEL MENTAH =======================
F = "Arial"
f_base, f_bold = Font(name=F, size=10), Font(name=F, size=10, bold=True)
f_title = Font(name=F, size=12, bold=True)
f_hdr = Font(name=F, size=10, bold=True, color="FFFFFF")
fill_hdr = PatternFill("solid", start_color="1F3864")
fill_unit = {1: PatternFill("solid", start_color="2F5597"), 2: PatternFill("solid", start_color="548235")}
thin = Side(style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
center = Alignment(horizontal="center", vertical="center", wrap_text=True)

COLS_STD = ["Gross_MWh", "Net_MWh", "Coal_Ton", "Steam_Ton", "Operating_Hours", "Remarks"]
COLS_ODD = ["Gross_MWh", "Net_MWh", "Steam_Ton", "Coal_Ton", "Operating_Hours", "Remarks"]
HEAD = {"Gross_MWh": "Gross Generation (MWh)", "Net_MWh": "Net Generation (MWh)",
        "Coal_Ton": "Coal Consumption (ton)", "Steam_Ton": "Steam Production (ton)",
        "Operating_Hours": "Operating Hours (h)", "Remarks": "Remarks"}
NUMERIC = ["Gross_MWh", "Net_MWh", "Coal_Ton", "Steam_Ton", "Operating_Hours"]
PROD = ["Gross_MWh", "Net_MWh", "Coal_Ton", "Steam_Ton"]    # ditulis "-" saat shutdown / trip sehari penuh
MONTH_ID = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus",
            "September", "Oktober", "November", "Desember"]
FIRST_ROW = 8
register = []
fact["DateObj"] = fact["Date"]
fact["Month"] = pd.to_datetime(fact["Date"]).dt.month

for m in range(1, 13):
    cols = COLS_ODD if m == ODD_ORDER_MONTH else COLS_STD
    nd = calendar.monthrange(YEAR, m)[1]
    fname = f"generation_log_{YEAR}-{m:02d}.xlsx"
    sub = fact[fact.Month == m]

    # Angka bertipe teks dengan koma desimal: hanya pada hari operasi, nilainya utuh
    comma_cand = [(r.DateObj.day - 1, int(r.UnitNo), c) for r in sub.itertuples()
                  if r.Operating_Hours > 0 for c in NUMERIC]
    plan = {comma_cand[int(k)]: "comma" for k in rng.choice(len(comma_cand), size=N_COMMA, replace=False)}

    wb = Workbook()
    ws = wb.active
    ws.title = "Daily Report"
    ncols = 1 + 2 * len(cols)
    last_col = get_column_letter(ncols)

    ws["A1"] = COMPANY
    ws["A1"].font = f_title
    ws["A2"] = f"LAPORAN OPERASI HARIAN - {PLANT}"
    ws["A2"].font = f_bold
    ws["A3"] = f"Periode: {MONTH_ID[m - 1]} {YEAR}"
    ws["A3"].font = f_base
    nxt = date(YEAR + (m == 12), (m % 12) + 1, 5)
    ws["A4"] = f"Dicetak: {nxt.strftime('%d-%m-%Y')} 08:15"
    ws["A4"].font = Font(name=F, size=9, italic=True)
    for r in (1, 2, 3, 4):
        ws.merge_cells(f"A{r}:{last_col}{r}")

    ws["A6"] = "Tanggal"
    ws.merge_cells("A6:A7")
    for u in (1, 2):
        c0 = 2 + (u - 1) * len(cols)
        ws.cell(row=6, column=c0, value=f"Unit {u}")
        ws.merge_cells(start_row=6, start_column=c0, end_row=6, end_column=c0 + len(cols) - 1)
        for j, cname in enumerate(cols):
            ws.cell(row=7, column=c0 + j, value=HEAD[cname])
    for r in (6, 7):
        for c in range(1, ncols + 1):
            cell = ws.cell(row=r, column=c)
            cell.font, cell.border, cell.alignment = f_hdr, border, center
            u = 0 if c == 1 else (1 if c < 2 + len(cols) else 2)
            cell.fill = fill_hdr if (u == 0 or r == 7) else fill_unit[u]
    ws.row_dimensions[7].height = 42

    for k in range(nd):
        row = FIRST_ROW + k
        dday = date(YEAR, m, k + 1)
        c = ws.cell(row=row, column=1, value=dday)
        c.number_format = "dd-mmm-yy"
        c.font, c.border = f_base, border
        c.alignment = Alignment(horizontal="center")
        for u in (1, 2):
            rec = sub[(sub.DateObj == dday) & (sub.UnitNo == u)].iloc[0]
            c0 = 2 + (u - 1) * len(cols)
            shutdown_day = rec.Operating_Hours == 0
            for j, cname in enumerate(cols):
                col = c0 + j
                val = rec[cname]
                if cname == "Remarks":
                    val = val if val else None
                elif shutdown_day and cname in PROD:
                    val = "-"                                   # tidak ada produksi
                elif plan.get((k, u, cname)) == "comma":
                    val = f"{float(val):.1f}".replace(".", ",")
                    register.append(dict(
                        File=fname, Cell=f"{get_column_letter(col)}{row}", Date=dday.isoformat(),
                        Unit=f"Unit {u}", Column=HEAD[cname],
                        Issue="Angka tersimpan sebagai teks (koma desimal)", Clean_Value=float(rec[cname]),
                        Recovery="Ganti koma dengan titik, ubah tipe data ke angka"))
                else:
                    val = float(val)
                cell = ws.cell(row=row, column=col, value=val)
                cell.font, cell.border = f_base, border
                if cname != "Remarks":
                    cell.number_format = "#,##0.0"
                    cell.alignment = Alignment(horizontal="right")

    last = FIRST_ROW + nd - 1
    tot_row, avg_row = last + 2, last + 3
    ws.cell(row=tot_row, column=1, value="TOTAL").font = f_bold
    ws.cell(row=avg_row, column=1, value="RATA-RATA").font = f_bold
    for u in (1, 2):
        c0 = 2 + (u - 1) * len(cols)
        for j, cname in enumerate(cols):
            if cname == "Remarks":
                continue
            L = get_column_letter(c0 + j)
            ref = f"{L}{FIRST_ROW}:{L}{last}"
            t = ws.cell(row=tot_row, column=c0 + j, value=f"=SUM({ref})")
            t.number_format, t.font = "#,##0.0", f_bold
            a = ws.cell(row=avg_row, column=c0 + j, value=f"=AVERAGE({ref})")
            a.number_format, a.font = "#,##0.0", f_bold
    ws.cell(row=avg_row + 2, column=1, value="Dibuat oleh: Shift Engineer").font = f_base
    ws.cell(row=avg_row + 3, column=1, value="Diperiksa oleh: Superintendent Operasi").font = f_base

    ws.column_dimensions["A"].width = 14
    for u in (1, 2):
        c0 = 2 + (u - 1) * len(cols)
        for j, cname in enumerate(cols):
            ws.column_dimensions[get_column_letter(c0 + j)].width = 34 if cname == "Remarks" else 15
    ws.freeze_panes = "B8"
    wb.save(RAW_DIR / fname)

reg = pd.DataFrame(register)
reg.to_csv(DOCS_DIR / "data_issue_register.csv", index=False)

# ======================= 4. DOKUMEN =======================
n_shutdown_rows = int((fact.Operating_Hours == 0).sum())
ratio_ok = fact.loc[op, "Steam_Ratio_t_per_MWh"]
lines = [
    "# Data issue log - generation_log (data sintetis)",
    "",
    f"Seluruh data FIKTIF dan dibuat dengan `scripts/generate_generation_log.py` (seed {SEED}).",
    "",
    "## Kolom di file mentah (per unit)",
    "Gross Generation (MWh), Net Generation (MWh), Coal Consumption (ton), Steam Production (ton),",
    "Operating Hours (h), Remarks.",
    "",
    "Yang **tidak** ada di file mentah dan dihitung sendiri:",
    "- Auxiliary Power = Gross - Net",
    "- Average Load (MW) = Gross / Operating Hours",
    "- Steam Ratio = Steam Production / Gross Generation (rentang 3,0 - 3,3 ton/MWh)",
    "- Net heat rate, specific coal consumption, capacity factor",
    "",
    "## Struktur laporan",
    "- 12 file, satu per bulan, sheet `Daily Report`",
    "- 4 baris judul/metadata di atas tabel, lalu baris kosong",
    "- Header dua tingkat (baris 6-7) dengan sel merge `Unit 1` / `Unit 2`",
    "- Baris `TOTAL` dan `RATA-RATA` (rumus) di bawah tabel, lalu blok tanda tangan",
    f"- Bulan {MONTH_ID[ODD_ORDER_MONTH - 1]}: urutan kolom `Coal Consumption` dan `Steam Production` tertukar",
    "",
    "## Isi sel",
    "- Pada hari operasi, Gross, Net, Coal Consumption, Steam Production, dan Operating Hours **selalu terisi**.",
    f"- Saat shutdown atau trip sehari penuh ({n_shutdown_rows} baris unit-hari), keempat kolom produksi ditulis `-`",
    "  dan Operating Hours = 0.",
    f"- Angka bertipe teks dengan koma desimal (mis. `2145,6`): {N_COMMA} sel per file, total {len(reg)} sel.",
    "  Daftar lokasinya ada di `docs/data_issue_register.csv`.",
    "- Baris `TOTAL` dan `RATA-RATA` mengabaikan sel teks dan `-`, jadi total laporan bisa lebih kecil",
    "  daripada total sebenarnya.",
    "",
    "## Kunci jawaban (`clean/fact_generation.csv`)",
    f"- {len(fact)} baris (365 hari x 2 unit)",
    "- Kolom turunan (Aux, Aux %, Average Load, Steam Ratio, Net Heat Rate) disertakan untuk mencocokkan hasil hitunganmu",
    f"- Steam ratio: {ratio_ok.min():.3f} - {ratio_ok.max():.3f} ton/MWh (rata-rata {ratio_ok.mean():.3f})",
    f"- Shutdown terjadwal: Unit 1 = {(PLANNED[1][1] - PLANNED[1][0]).days + 1} hari, "
    f"Unit 2 = {(PLANNED[2][1] - PLANNED[2][0]).days + 1} hari; gangguan acak: {FORCED_PER_UNIT} kejadian per unit",
]
(DOCS_DIR / "data_issue_log.md").write_text("\n".join(lines), encoding="utf-8")
print("Selesai:", len(fact), "baris bersih;", len(reg), "sel teks koma;", n_shutdown_rows, "baris shutdown/trip penuh")
