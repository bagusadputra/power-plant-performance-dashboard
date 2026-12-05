"""
Verifikasi raw/coal_receiving/coal_receiving_2025.xlsx terhadap kunci jawaban (clean/fact_coal_receiving.csv).

Langkah cleaning yang ditiru: baca header baris 5, buang baris subtotal/total/tanda tangan (Date bukan tanggal),
"-" -> 0, koma desimal -> titik. Lalu cek:
  1. 365 baris harian, 12 baris subtotal bulanan, semua nilai sama dengan kunci jawaban.
  2. Stok: stok kemarin + Received - Transfer + Stock Adjustment = Closing Stock.
  3. Transfer mendekati Coal Consumption (Fact_Generation); kWh per ton wajar.
"""
from pathlib import Path
from datetime import datetime, date

import pandas as pd
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
ws = load_workbook(ROOT / "raw" / "coal_receiving" / "coal_receiving_2025.xlsx").active
COLS = {"Date": "Date", "Coal Received (ton)": "Recv", "Coal Transfer to Bunker (ton)": "Trans",
        "Coal Handling Electricity (kWh)": "kWh", "Closing Stock (ton)": "Stock", "Remarks": "Remarks"}
hdr = {ws.cell(5, c).value: c for c in range(1, ws.max_column + 1)}
assert set(COLS) <= set(hdr), "header tidak lengkap"

rows, n_sub, n_comma, n_dash = [], 0, 0, 0
for r in range(6, ws.max_row + 1):
    d = ws.cell(r, hdr["Date"]).value
    if isinstance(d, str) and d.startswith("TOTAL") and d != f"TOTAL 2025":
        n_sub += 1
        continue
    if not isinstance(d, (datetime, date)):
        continue
    rec = {COLS[h]: ws.cell(r, c).value for h, c in hdr.items()}
    rec["Date"] = d.date().isoformat() if isinstance(d, datetime) else d.isoformat()
    rows.append(rec)
raw = pd.DataFrame(rows)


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


for c in ("Recv", "Trans", "kWh", "Stock"):
    raw[c] = raw[c].map(to_num)

key = pd.read_csv(ROOT / "clean" / "fact_coal_receiving.csv", keep_default_na=False)
m = raw.merge(key, on="Date")
print(f"Baris harian: {len(raw)} | baris subtotal bulanan: {n_sub} | cocok kunci: {len(m)}")
print(f"Sel teks koma: {n_comma} | sel '-': {n_dash}")
ok = len(raw) == len(key) == len(m) == 365 and n_sub == 12 and raw.Date.is_unique
for a, b in (("Recv", "Coal_Received_Ton"), ("Trans", "Coal_Transfer_Ton"), ("kWh", "CHS_Electricity_kWh"),
             ("Stock", "Closing_Stock_Ton")):
    diff = (m[a] - m[b]).abs()
    bad = int((diff > 0.001).sum())
    ok &= bad == 0
    print(f"  {a:6s} selisih maks = {diff.max():.4f} | baris tidak cocok = {bad}")

# stok = kemarin + received - transfer + adj (kunci jawaban)
m = m.sort_values("Date").reset_index(drop=True)
m["Adj_hit"] = m.Stock - (m.Stock.shift(1) + m.Recv - m.Trans)
chk = (m.Adj_hit.iloc[1:] - m.Stock_Adjustment_Ton.iloc[1:]).abs().max()
ok &= chk < 0.11
print(f"Stock Adjustment terhitung vs kunci: selisih maks = {chk:.3f} | rata-rata adj = {m.Adj_hit.iloc[1:].mean():.2f} ton")

dev = (m.Trans - m.Coal_Consumption_Ton)
print(f"Transfer - Consumption: rata-rata {dev.mean():.1f} | min {dev.min():.0f} | maks {dev.max():.0f}")
ok &= abs(dev.mean()) < 20 and dev.abs().max() < 500
kw = m.kWh / m.Trans
ok &= bool(kw.between(1.1, 1.9).all())
print(f"kWh per ton transfer: min {kw.min():.2f} | maks {kw.max():.2f} | total {m.kWh.sum() / m.Trans.sum():.3f}")
print(f"Received total {m.Recv.sum():,.1f} | Transfer total {m.Trans.sum():,.1f} | hari tanpa penerimaan {(m.Recv == 0).sum()}")
print(f"Stok akhir tahun {m.Stock.iloc[-1]:,.1f} | stok min/maks {m.Stock.min():,.0f}/{m.Stock.max():,.0f}")
print("HASIL:", "LULUS" if ok else "GAGAL")
