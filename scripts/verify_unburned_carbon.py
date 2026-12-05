"""
Verifikasi raw/unburned_carbon/unburned_carbon_2025.xlsx terhadap kunci jawaban (clean/fact_unburned_carbon.csv).

Langkah cleaning yang ditiru: baca header baris 5, buang baris tanda tangan, seragamkan Unit, "-" -> kosong (tidak ada sampel),
koma desimal -> titik, hapus duplikat Sample ID. Lalu cek:
  1. 314 baris unik, semua nilai sama dengan kunci jawaban.
  2. Fly ash UBC 0,8 - 4,8 %, bottom ash UBC 3 - 11 % dan bottom ash selalu lebih tinggi.
  3. Hitung CO2 Metode-3 (Pedoman IGRK Pembangkit 2018): E = F_BB x {Car - Aar x Cub} x 44/12 (angka cek).
   Satuan: Car, Aar, Cub dalam fraksi (persen / 100); Aar x Cub = karbon di abu per ton batubara.
"""
from pathlib import Path
import re

import pandas as pd
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
ws = load_workbook(ROOT / "raw" / "unburned_carbon" / "unburned_carbon_2025.xlsx").active
COLS = {"Sample ID": "Sample_ID", "Sample Date": "Sample_Date", "Unit": "Unit",
        "Fly Ash UBC (%)": "Fly", "Bottom Ash UBC (%)": "Bot", "Remarks": "Remarks"}
hdr = {ws.cell(5, c).value: c for c in range(1, ws.max_column + 1)}
assert set(COLS) <= set(hdr), "header tidak lengkap"

rows = []
for r in range(6, ws.max_row + 1):
    sid = ws.cell(r, hdr["Sample ID"]).value
    if not (isinstance(sid, str) and sid.startswith("UBC-")):
        continue
    rows.append({COLS[h]: ws.cell(r, c).value for h, c in hdr.items()})
raw = pd.DataFrame(rows)
n_raw = len(raw)
raw["Sample_Date"] = raw.Sample_Date.map(lambda d: d.date().isoformat())
raw["Unit"] = raw.Unit.map(lambda s: "Unit " + re.search(r"(\d)", str(s)).group(1))
n_comma = n_dash = 0


def to_num(v):
    global n_comma, n_dash
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip()
    if s == "-":
        n_dash += 1
        return float("nan")
    n_comma += 1
    return float(s.replace(",", "."))


for c in ("Fly", "Bot"):
    raw[c] = raw[c].map(to_num)
dups = int(raw.duplicated(subset=["Sample_ID"]).sum())
raw = raw.drop_duplicates(subset=["Sample_ID"])

key = pd.read_csv(ROOT / "clean" / "fact_unburned_carbon.csv", keep_default_na=False)
key["Fly_Ash_UBC_pct"] = pd.to_numeric(key.Fly_Ash_UBC_pct, errors="coerce")
key["Bottom_Ash_UBC_pct"] = pd.to_numeric(key.Bottom_Ash_UBC_pct, errors="coerce")
m = raw.merge(key, on="Sample_ID", suffixes=("_raw", "_key"))
print(f"Baris terbaca: {n_raw} | duplikat dihapus: {dups} | unik: {len(raw)} | kunci: {len(key)} | cocok: {len(m)}")
print(f"Sel teks koma: {n_comma} | sel '-': {n_dash}")
ok = len(raw) == len(key) == len(m) and raw.Sample_ID.is_unique and dups == 3
for a, b in (("Fly", "Fly_Ash_UBC_pct"), ("Bot", "Bottom_Ash_UBC_pct")):
    diff = (m[a] - m[b]).abs()
    both_nan = m[a].isna() & m[b].isna()
    bad = int(((diff > 0.0001) & ~both_nan).sum() + (m[a].isna() ^ m[b].isna()).sum())
    ok &= bad == 0
    print(f"  {a:4s} selisih maks = {diff.max():.4f} | baris tidak cocok = {bad}")
for c in ("Sample_Date", "Unit"):
    bad = int((m[f"{c}_raw"] != m[f"{c}_key"]).sum())
    ok &= bad == 0
    print(f"  {c:11s} baris tidak cocok = {bad}")

s = m.dropna(subset=["Fly"])
rng_ok = s.Fly.between(0.8, 4.8).all() and s.Bot.between(3.0, 11.0).all() and (s.Bot > s.Fly).all()
ok &= bool(rng_ok)
print(f"Sampel valid: {len(s)} | shutdown: {len(m) - len(s)} | rentang wajar dan bottom > fly: {bool(rng_ok)}")
print(f"Fly ash UBC rata-rata {s.Fly.mean():.3f} | Bottom ash UBC rata-rata {s.Bot.mean():.3f}")

# ---- angka cek CO2 Metode-3 ----
gen = pd.read_csv(ROOT / "clean" / "fact_generation.csv")
cq = pd.read_csv(ROOT / "clean" / "fact_coal_quality.csv", keep_default_na=False)
af = cq[cq.Sample_Type == "As Fired"][["Sample_Date", "Carbon_pct_ar", "Ash_pct_ar"]].rename(columns={"Sample_Date": "Date"})
daily = gen.groupby("Date").Coal_Ton.sum().reset_index().merge(af, on="Date")
F = daily.Coal_Ton.sum()
Car = (daily.Coal_Ton * daily.Carbon_pct_ar).sum() / F
Aar = (daily.Coal_Ton * daily.Ash_pct_ar).sum() / F
cub_fly, cub_bot = s.Fly.mean(), s.Bot.mean()
fac = 44 / 12
e2 = F * Car / 100 * 0.98 * fac
e3_fly = F * (Car / 100 - (Aar / 100) * (cub_fly / 100)) * fac
e3_mix = F * (Car / 100 - (Aar / 100) * ((0.8 * cub_fly + 0.2 * cub_bot) / 100)) * fac
e3_nocub = F * Car / 100 * fac
print(f"F_BB {F:,.1f} ton | Car (tertimbang) {Car:.3f}% | Aar (tertimbang) {Aar:.3f}%")
print(f"CO2 tanpa pengurang karbon abu: {e3_nocub:,.0f} ton | Metode-2 (FO 0,98): {e2:,.0f} ton")
print(f"CO2 Metode-3, Cub = rata-rata fly ash {cub_fly:.3f}%: {e3_fly:,.0f} ton")
print(f"CO2 Metode-3, Cub = 80% fly + 20% bottom ash ({0.8 * cub_fly + 0.2 * cub_bot:.3f}%): {e3_mix:,.0f} ton")
print("HASIL:", "LULUS" if ok else "GAGAL")
