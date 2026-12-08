"""Generate a realistic multi-sheet Indonesian business Excel workbook for testing."""
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill

OUT_PATH = Path(__file__).parent / "Laporan_Penjualan_2026.xlsx"

wb = openpyxl.Workbook()

# Sheet 1: Penjualan Bulanan (with merged title banner like real corporate Excels)
ws1 = wb.active
ws1.title = "Penjualan Bulanan"
ws1.merge_cells("A1:E1")
ws1["A1"] = "PT NUSANTARA KARYA - LAPORAN PENJUALAN & PROFIT 2026"
ws1["A1"].font = Font(bold=True, size=14)
ws1["A2"] = "Periode: Januari - Juni 2026 (dalam Juta Rupiah)"
ws1["A2"].font = Font(italic=True, size=10)

headers1 = ["Bulan", "Pendapatan (Rp Juta)", "Target (Rp Juta)", "Laba Bersih (Rp Juta)", "Pelanggan Baru"]
ws1.append([])
ws1.append(headers1)
rows1 = [
    ["Januari", 1420, 1350, 310, 48],
    ["Februari", 1510, 1450, 345, 52],
    ["Maret", 1680, 1550, 405, 61],
    ["April", 1590, 1600, 360, 55],
    ["Mei", 1840, 1700, 455, 72],
    ["Juni", 2050, 1850, 520, 84],
    ["Total", 10090, 9500, 2395, 372],
]
for r in rows1:
    ws1.append(r)

# Sheet 2: Performa Wilayah
ws2 = wb.create_sheet("Performa Wilayah")
ws2["A1"] = "RINGKASAN KONTRIBUSI PER WILAYAH"
ws2["A1"].font = Font(bold=True, size=13)
ws2.append([])
ws2.append(["Wilayah", "Pendapatan (Rp Juta)", "Laba Bersih (Rp Juta)", "Pertumbuhan (%)"])
rows2 = [
    ["Jabodetabek", 3950, 980, 18.4],
    ["Jawa Barat", 1890, 440, 14.2],
    ["Jawa Timur", 1740, 415, 12.8],
    ["Sumatera", 1420, 325, 10.5],
    ["Kalimantan & Sulawesi", 1090, 235, 16.1],
]
for r in rows2:
    ws2.append(r)

# Sheet 3: Kategori Produk
ws3 = wb.create_sheet("Kategori Produk")
ws3.append(["Kategori Produk", "Unit Terjual", "Pendapatan (Rp Juta)", "Margin (%)"])
rows3 = [
    ["Enterprise Suite", 145, 4350, 32.5],
    ["Cloud Analytics", 260, 2860, 28.0],
    ["Managed Services", 95, 1710, 21.5],
    ["Training & Konsultasi", 180, 1170, 19.0],
]
for r in rows3:
    ws3.append(r)

wb.save(OUT_PATH)
print(f"Sample workbook created at: {OUT_PATH}")
