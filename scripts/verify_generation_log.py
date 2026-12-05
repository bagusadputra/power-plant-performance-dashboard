"""
Verifikasi file mentah generation_log terhadap kunci jawaban (clean/fact_generation.csv).

Yang dicek:
  1. Pada hari operasi, Gross / Net / Coal / Steam / Operating Hours selalu berupa angka (atau teks koma desimal).
  2. Sel "-" hanya muncul saat Operating Hours = 0 (shutdown / trip sehari penuh).
  3. Setelah konversi sederhana (koma -> titik, "-" -> 0), semua nilai sama dengan kunci jawaban.
  4. Steam ratio (Steam / Gross) berada di rentang 3,0 - 3,3 ton/MWh.
"""
from pathlib import Path
import calendar

import pandas as pd
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
YEAR = 2025
HDR2COL = {"Gross Generation (MWh)": "Gross_MWh", "Net Generation (MWh)": "Net_MWh",
           "Coal Consumption (ton)": "Coal_Ton", "Steam Production (ton)": "Steam_Ton",
           "Operating Hours (h)": "Operating_Hours", "Remarks": "Remarks"}
NUM = ["Gross_MWh", "Net_MWh", "Coal_Ton", "Steam_Ton", "Operating_Hours"]
PROD = ["Gross_MWh", "Net_MWh", "Coal_Ton", "Steam_Ton"]

rows = []
for m in range(1, 13):
    ws = load_workbook(ROOT / "raw" / "generation_log" / f"generation_log_{YEAR}-{m:02d}.xlsx", data_only=True).active
    nd = calendar.monthrange(YEAR, m)[1]
    half = (ws.max_column - 1) // 2
    for k in range(nd):
        r = 8 + k
        d = ws.cell(r, 1).value
        for u in (1, 2):
            rec = {"Date": d.strftime("%Y-%m-%d"), "Unit": f"Unit {u}"}
            for c in range(2 + (u - 1) * half, 2 + u * half):
                rec[HDR2COL[ws.cell(7, c).value]] = ws.cell(r, c).value   # dibaca lewat nama header
            rows.append(rec)
raw = pd.DataFrame(rows)


def to_num(v):
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        try:
            return float(v.strip().replace(",", "."))
        except ValueError:
            return float("nan")
    return float("nan")


clean = pd.read_csv(ROOT / "clean" / "fact_generation.csv")
for c in NUM:
    raw[c + "_n"] = raw[c].map(to_num)

# 1 & 2: sel kosong / "-" hanya pada baris dengan jam operasi 0
hours = raw["Operating_Hours_n"]
dash_rows = raw[PROD].apply(lambda s: s.eq("-")).any(axis=1)
bad_dash = int((dash_rows & (hours != 0)).sum())
bad_empty = int((raw[[c + "_n" for c in NUM]].isna().any(axis=1) & ~dash_rows).sum())
print(f"Baris: {len(raw)} | baris shutdown/trip penuh ('-'): {int(dash_rows.sum())}")
print(f"Sel '-' di luar hari shutdown/trip: {bad_dash}")
print(f"Sel kosong / bukan angka di hari operasi: {bad_empty}")

# 3: konversi sederhana lalu bandingkan dengan kunci jawaban
for c in PROD:
    raw.loc[dash_rows, c + "_n"] = 0.0
m_ = raw.merge(clean, on=["Date", "Unit"], suffixes=("_raw", "_key"))
ok = bad_dash == 0 and bad_empty == 0 and len(m_) == len(clean)
for c in NUM:
    diff = (m_[f"{c}_n"] - m_[f"{c}_key"]).abs()
    bad = int((diff.isna() | (diff > 0.01)).sum())
    ok &= bad == 0
    print(f"  {c:16s} selisih maks = {diff.max():.3f} | baris tidak cocok = {bad}")

# 4: steam ratio
opx = m_[m_["Operating_Hours_key"] > 0]
ratio = opx["Steam_Ton_n"] / opx["Gross_MWh_n"]
in_range = bool(((ratio >= 3.0) & (ratio <= 3.3)).all())
ok &= in_range
print(f"Steam ratio: min {ratio.min():.3f} | maks {ratio.max():.3f} | seluruhnya di 3,0-3,3: {in_range}")
print("HASIL:", "LULUS" if ok else "GAGAL")
