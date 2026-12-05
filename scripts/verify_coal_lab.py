"""
Verifikasi workbook mentah coal_lab_analysis terhadap kunci jawaban (clean/fact_coal_quality.csv).

Langkah cleaning yang ditiru: buang baris judul/tanda tangan, baca header di baris 5, seragamkan Sample Type,
konversi tanggal/angka bertipe teks (locale Indonesia), hapus duplikat. Lalu cek:
  1. Semua baris cocok dengan kunci jawaban.
  2. Rentang GCV, proximate = 100%, GCV & moisture As Fired = driver generation_log.
"""
from pathlib import Path
import re
from datetime import datetime, date

import pandas as pd
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
wb = load_workbook(ROOT / "raw" / "coal_lab" / "coal_lab_analysis_2025.xlsx", data_only=True)
COLS = {"Sample ID": "Sample_ID", "Sample Date": "Sample_Date", "Sample Type": "Sample_Type",
        "Total Moisture (% ar)": "TM", "Ash (% ar)": "Ash", "Volatile Matter (% ar)": "VM",
        "Fixed Carbon (% ar)": "FC", "Total Sulfur (% ar)": "Sulfur", "Carbon (% ar)": "Carbon",
        "GCV (kcal/kg, ar)": "GCV"}
NUM = ["TM", "Ash", "VM", "FC", "Sulfur", "Carbon", "GCV"]

rows = []
for ws in wb.worksheets:
    hdr = {ws.cell(5, c).value: c for c in range(1, ws.max_column + 1)}
    assert set(COLS) <= set(hdr), f"header tidak lengkap di {ws.title}"
    for r in range(6, ws.max_row + 1):
        sid = ws.cell(r, hdr["Sample ID"]).value
        if not (isinstance(sid, str) and re.match(r"^(AR|AF)-", sid)):
            continue                                   # baris kosong / tanda tangan
        rows.append({COLS[h]: ws.cell(r, c).value for h, c in hdr.items()})
raw = pd.DataFrame(rows)


def to_num(v):
    if isinstance(v, (int, float)):
        return float(v)
    return float(str(v).strip().replace(",", "."))


def to_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    return datetime.strptime(str(v).strip(), "%d-%m-%Y").date()


def to_type(v):
    s = str(v).strip().lower().replace("-", " ")
    if s in ("ar", "as received"):
        return "As Received"
    if s in ("af", "as fired"):
        return "As Fired"
    raise ValueError(f"Sample Type tidak dikenal: {v}")


n_raw = len(raw)
raw["Sample_Date"] = raw.Sample_Date.map(to_date).map(lambda d: d.isoformat())
raw["Sample_Type"] = raw.Sample_Type.map(to_type)
for c in NUM:
    raw[c] = raw[c].map(to_num)
dup_rows = int(raw.duplicated().sum())
raw = raw.drop_duplicates()

key = pd.read_csv(ROOT / "clean" / "fact_coal_quality.csv", keep_default_na=False).rename(columns={
    "Total_Moisture_pct_ar": "TM", "Ash_pct_ar": "Ash", "Volatile_Matter_pct_ar": "VM", "Fixed_Carbon_pct_ar": "FC",
    "Total_Sulfur_pct_ar": "Sulfur", "Carbon_pct_ar": "Carbon", "GCV_kcal_kg_ar": "GCV"})
m = raw.merge(key, on="Sample_ID", suffixes=("_raw", "_key"))
print(f"Baris terbaca: {n_raw} | duplikat dihapus: {dup_rows} | unik: {len(raw)} | kunci: {len(key)} | cocok: {len(m)}")
ok = len(raw) == len(key) == len(m) and raw.Sample_ID.is_unique
for c in NUM:
    diff = (m[f"{c}_raw"] - m[f"{c}_key"]).abs()
    bad = int((diff > 0.0001).sum())
    ok &= bad == 0
    print(f"  {c:7s} selisih maks = {diff.max():.4f} | baris tidak cocok = {bad}")
for c in ("Sample_Date", "Sample_Type"):
    bad = int((m[f"{c}_raw"] != m[f"{c}_key"]).sum())
    ok &= bad == 0
    print(f"  {c:11s} baris tidak cocok = {bad}")

prox = (raw.TM + raw.Ash + raw.VM + raw.FC - 100).abs().max()
ok &= prox < 0.011
print(f"Proximate (TM + Ash + VM + FC): selisih maks dari 100 = {prox:.3f}")
ar, af = raw[raw.Sample_Type == "As Received"], raw[raw.Sample_Type == "As Fired"]
rng_ok = ar.GCV.between(3380, 3500).all() and af.GCV.between(3300, 3450).all() and raw.TM.between(37, 43).all()
ok &= bool(rng_ok)
print(f"Rentang GCV (AR 3380-3500, AF 3300-3450) dan TM 37-43 terpenuhi: {bool(rng_ok)}")

drv = pd.read_csv(ROOT / "clean" / "daily_coal_quality_driver.csv")
drv["Sample_ID"] = "AF-" + drv.Date.str.replace("-", "")
d = af.merge(drv, on="Sample_ID")
drv_ok = len(d) == len(drv) and (d.GCV == d.GCV_ar_as_fired_kcal_kg).all() and ((d.TM - d.Total_Moisture_pct_ar).abs() < 1e-9).all()
ok &= bool(drv_ok)
print(f"GCV & TM As Fired sama dengan driver generation_log ({len(d)} hari): {bool(drv_ok)}")

print("HASIL:", "LULUS" if ok else "GAGAL")
