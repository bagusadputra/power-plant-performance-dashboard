"""
Verifikasi raw/emissions/emissions_cems_2025.xlsx terhadap kunci jawaban (clean/fact_emissions_cems.csv).

Langkah cleaning yang ditiru: tiap sheet (Unit 1, Unit 2) baca header baris 5, ambil baris yang kolom Date bertipe tanggal
(buang RATA-RATA, Baku mutu, tanda tangan), "-" dan "N/A" -> kosong, koma desimal -> titik. Lalu cek:
  1. 730 baris (365 hari x 2 unit), semua nilai sama dengan kunci jawaban.
  2. Hari shutdown/kalibrasi semuanya teks, selain itu angka.
  3. SO2 berkorelasi dengan sulfur batubara; flue gas flow konsisten dengan coal dan GCV.
"""
from pathlib import Path
from datetime import datetime, date

import pandas as pd
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
wb = load_workbook(ROOT / "raw" / "emissions" / "emissions_cems_2025.xlsx")
COLS = {"Date": "Date", "SO2 (mg/Nm³)": "SO2", "NOx (mg/Nm³)": "NOx", "Particulate (mg/Nm³)": "PM",
        "O2 (%)": "O2", "Flue Gas Flow (Nm³/h)": "Flow", "Remarks": "Remarks"}
NUM = ["SO2", "NOx", "PM", "O2", "Flow"]
n_comma = n_dash = n_na = 0


def to_num(v):
    global n_comma, n_dash, n_na
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip()
    if s == "-":
        n_dash += 1
        return float("nan")
    if s.upper() == "N/A":
        n_na += 1
        return float("nan")
    n_comma += 1
    return float(s.replace(",", "."))


rows = []
for ws in wb.worksheets:
    unit = ws.title
    hdr = {ws.cell(5, c).value: c for c in range(1, ws.max_column + 1)}
    assert set(COLS) <= set(hdr), f"header tidak lengkap di {unit}"
    for r in range(6, ws.max_row + 1):
        d = ws.cell(r, hdr["Date"]).value
        if not isinstance(d, (datetime, date)):
            continue
        rec = {COLS[h]: ws.cell(r, c).value for h, c in hdr.items()}
        rec["Date"] = d.date().isoformat() if isinstance(d, datetime) else d.isoformat()
        rec["Unit"] = unit
        rows.append(rec)
raw = pd.DataFrame(rows)
for c in NUM:
    raw[c] = raw[c].map(to_num)

key = pd.read_csv(ROOT / "clean" / "fact_emissions_cems.csv", keep_default_na=False)
for c in ("SO2_mg_Nm3", "NOx_mg_Nm3", "PM_mg_Nm3", "O2_pct", "Flue_Gas_Flow_Nm3_h"):
    key[c] = pd.to_numeric(key[c], errors="coerce")
m = raw.merge(key, on=["Date", "Unit"])
print(f"Sheet: {len(wb.worksheets)} | baris: {len(raw)} | kunci: {len(key)} | cocok: {len(m)}")
print(f"Sel teks koma: {n_comma} | sel '-': {n_dash} | sel 'N/A': {n_na}")
ok = len(raw) == len(key) == len(m) == 730 and len(wb.worksheets) == 2
for a, b in (("SO2", "SO2_mg_Nm3"), ("NOx", "NOx_mg_Nm3"), ("PM", "PM_mg_Nm3"), ("O2", "O2_pct"), ("Flow", "Flue_Gas_Flow_Nm3_h")):
    diff = (m[a] - m[b]).abs()
    nan_mismatch = int((m[a].isna() ^ m[b].isna()).sum())
    bad = int((diff > 0.001).sum()) + nan_mismatch
    ok &= bad == 0
    print(f"  {a:5s} selisih maks = {diff.max():.4f} | baris tidak cocok = {bad}")

n_sd = int((key.Status == "Shutdown").sum())
n_cal = int((key.Status == "Calibration").sum())
ok &= n_dash == n_sd * 5 and n_na == n_cal * 5
print(f"Shutdown {n_sd} hari-unit ('-' = {n_dash} sel) | kalibrasi {n_cal} hari-unit ('N/A' = {n_na} sel)")

op = m[m.Status == "Operating"]
corr = op.SO2.corr(op.Sulfur_pct_ar)
ok &= corr > 0.7
print(f"Korelasi SO2 dengan sulfur batubara: {corr:.2f}")

# flue gas flow vs coal dan GCV
gen = pd.read_csv(ROOT / "clean" / "fact_generation.csv")
cq = pd.read_csv(ROOT / "clean" / "fact_coal_quality.csv", keep_default_na=False)
gcv = cq[cq.Sample_Type == "As Fired"].set_index("Sample_Date").GCV_kcal_kg_ar
g = gen.copy()
g["Unit"] = g.Unit
x = op.merge(g[["Date", "Unit", "Coal_Ton"]], on=["Date", "Unit"])
x["GCV"] = x.Date.map(gcv)
x["pred"] = x.Coal_Ton / x.Operating_Hours * x.GCV * 4.1868 / 1000 * 263 * 21 / (21 - x.O2)
rel = ((x.Flow - x.pred) / x.pred).abs()
ok &= rel.max() < 0.07
print(f"Flue gas flow vs model (coal, GCV, O2): selisih relatif maks = {rel.max() * 100:.1f}% | rata-rata flow {x.Flow.mean():,.0f} Nm3/h")

print(f"Rata-rata operasi: SO2 {op.SO2.mean():.1f} | NOx {op.NOx.mean():.1f} | PM {op.PM.mean():.1f} | O2 {op.O2.mean():.2f}")
print(f"Melewati baku mutu (hari-unit): SO2 {int((op.SO2 > 550).sum())} | NOx {int((op.NOx > 550).sum())} | PM {int((op.PM > 100).sum())}")
# beban emisi
op = op.copy()
op["SO2_ton"] = op.SO2 * op.Flow * op.Operating_Hours / 1e9
print(f"Beban SO2 setahun: {op.SO2_ton.sum():,.1f} ton")
print("HASIL:", "LULUS" if ok else "GAGAL")
