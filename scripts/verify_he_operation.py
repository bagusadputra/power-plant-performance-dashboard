"""
Verifikasi raw/he_operation/he_operation_2025.xlsx terhadap kunci jawaban (clean/fact_he_operation.csv).

Langkah cleaning yang ditiru: tiap sheet bulanan, baca header 2 level (kode alat baris 5, sub-kolom baris 6) lewat NAMA
sub-kolom (urutan di sheet September berbeda), "-" -> 0, koma desimal -> titik, buang baris TOTAL/tanda tangan.
Lalu cek:
  1. 1.825 baris (365 hari x 5 alat), semua nilai sama dengan kunci jawaban.
  2. Working + Breakdown <= 24 jam; fuel 0 hanya jika jam kerja 0.
  3. Fuel per jam per tipe alat dalam rentang wajar.
"""
from pathlib import Path
from datetime import datetime, date

import pandas as pd
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
wb = load_workbook(ROOT / "raw" / "he_operation" / "he_operation_2025.xlsx")
SUBMAP = {"Working Hours (h)": "Working_Hours", "Breakdown Hours (h)": "Breakdown_Hours",
          "Fuel Consumption (L)": "Fuel_L"}

rows, n_comma, n_dash, orders = [], 0, 0, set()


def to_num(v):
    global n_comma, n_dash
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip()
    if s == "-":
        n_dash += 1
        return 0.0
    n_comma += 1
    return float(s.replace(",", "."))


for ws in wb.worksheets:
    # kode alat di baris 5 (sel gabungan: hanya sel pertama berisi nilai) -> isi ke kanan
    code, colmap = None, {}
    for c in range(2, ws.max_column):
        v5 = ws.cell(5, c).value
        code = v5 if v5 else code
        colmap[c] = (code, SUBMAP[ws.cell(6, c).value])
    orders.add(tuple(colmap[c][1] for c in range(2, 5)))
    for r in range(7, ws.max_row + 1):
        d = ws.cell(r, 1).value
        if not isinstance(d, (datetime, date)):
            continue
        ds = d.date().isoformat() if isinstance(d, datetime) else d.isoformat()
        per = {}
        for c, (cd, nm) in colmap.items():
            per.setdefault(cd, {})[nm] = to_num(ws.cell(r, c).value)
        for cd, vals in per.items():
            rows.append(dict(Date=ds, Equipment_Code=cd, **vals))
raw = pd.DataFrame(rows)

key = pd.read_csv(ROOT / "clean" / "fact_he_operation.csv", keep_default_na=False)
m = raw.merge(key, on=["Date", "Equipment_Code"], suffixes=("_raw", "_key"))
print(f"Sheet: {len(wb.worksheets)} | baris: {len(raw)} | kunci: {len(key)} | cocok: {len(m)}")
print(f"Urutan sub-kolom yang ditemukan: {sorted(orders)}")
print(f"Sel teks koma: {n_comma} | sel '-': {n_dash}")
ok = len(raw) == len(key) == len(m) == 1825 and len(wb.worksheets) == 12 and len(orders) == 2
for c in ("Working_Hours", "Breakdown_Hours", "Fuel_L"):
    diff = (m[f"{c}_raw"] - m[f"{c}_key"]).abs()
    bad = int((diff > 0.001).sum())
    ok &= bad == 0
    print(f"  {c:16s} selisih maks = {diff.max():.4f} | baris tidak cocok = {bad}")

over = int((raw.Working_Hours + raw.Breakdown_Hours > 24).sum())
fuel_bad = int(((raw.Working_Hours == 0) & (raw.Fuel_L > 0)).sum() + ((raw.Working_Hours > 0) & (raw.Fuel_L == 0)).sum())
ok &= over == 0 and fuel_bad == 0
print(f"Baris dengan Working + Breakdown > 24 jam: {over} | baris fuel tidak konsisten dengan jam kerja: {fuel_bad}")

key["Type"] = key.Equipment_Type
g = key.groupby("Type").agg(h=("Working_Hours", "sum"), f=("Fuel_L", "sum"))
lph = (g.f / g.h).round(2)
rng_ok = lph["Bulldozer"] > 18 and lph["Bulldozer"] < 24 and 12 < lph["Wheel Loader"] < 17 and 16 < lph["Excavator"] < 22
ok &= bool(rng_ok)
print("Fuel per jam per tipe:", lph.to_dict(), "| wajar:", bool(rng_ok))

cr = pd.read_csv(ROOT / "clean" / "fact_coal_receiving.csv", keep_default_na=False)
print(f"Total fuel {raw.Fuel_L.sum():,.0f} L | Fuel / Coal Received = {raw.Fuel_L.sum() / cr.Coal_Received_Ton.sum():.4f} L/ton")
print("HASIL:", "LULUS" if ok else "GAGAL")
