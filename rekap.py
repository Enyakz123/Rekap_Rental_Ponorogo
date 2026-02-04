import pandas as pd
import glob
import os
from datetime import datetime
from tkinter import Tk, filedialog

# === Pilih folder secara interaktif ===
root = Tk()
root.withdraw()  # sembunyikan jendela utama tkinter
folder_path = filedialog.askdirectory(title="Pilih Folder Data Billing")
root.destroy()

if not folder_path:
    print("❌ Tidak ada folder yang dipilih. Program dihentikan.")
    exit()

rekap_records = []
payment_records = []

# ===== helper format tanggal ke Bahasa Indonesia =====
hari_map = {
    0: "Senin", 1: "Selasa", 2: "Rabu", 3: "Kamis",
    4: "Jumat", 5: "Sabtu", 6: "Minggu"
}
bulan_map = {
    1: "Januari", 2: "Februari", 3: "Maret", 4: "April", 5: "Mei", 6: "Juni",
    7: "Juli", 8: "Agustus", 9: "September", 10: "Oktober", 11: "November", 12: "Desember"
}

def format_tanggal_indonesia(raw_dt):
    """Ubah datetime ke format: Hari, DD Bulan YYYY HH:MM"""
    if pd.isna(raw_dt):
        return raw_dt
    try:
        dt = pd.to_datetime(raw_dt)
    except:
        return raw_dt
    hari = hari_map[dt.weekday()]
    bulan = bulan_map[dt.month]
    return f"{hari}, {dt.day:02d} {bulan} {dt.year} {dt.strftime('%H:%M')}"

# ===== Proses semua file Excel di folder =====
files = glob.glob(os.path.join(folder_path, "*.xlsx"))
if not files:
    print("⚠️ Tidak ditemukan file .xlsx di folder tersebut.")
    exit()

for file_path in files:
    xls = pd.ExcelFile(file_path)
    df = pd.read_excel(xls, sheet_name=xls.sheet_names[0], header=None)

    tanggal_raw = None
    omset_konsumsi = None  # KITCHEN
    omset_ps = None        # POOL
    pengeluaran = None

    # --- Rekap Harian ---
    for i, row in df.iterrows():
        label = str(row[0]).strip().upper()

        if label == "DATE":
            tanggal_raw = row[1]
        elif label == "KITCHEN":
            omset_konsumsi = row[1]
        elif label == "POOL":
            omset_ps = row[1]
        elif label == "PAYMENT":
            pengeluaran = row[1]

            total_omset = (omset_ps or 0) + (omset_konsumsi or 0) - (pengeluaran or 0)
            rekap_records.append({
                "Sumber File": os.path.basename(file_path),
                "Tanggal": format_tanggal_indonesia(tanggal_raw),
                "Omset PS": omset_ps,
                "Omset Konsumsi": omset_konsumsi,
                "Pengeluaran": pengeluaran,
                "Total Omset": total_omset
            })

    # --- Rincian Payment List ---
    for i, row in df.iterrows():
        if str(row[0]).strip().upper() == "PAYMENT LIST":
            start_idx = i + 2
            j = start_idx
            while j < len(df) and pd.notna(df.loc[j, 0]):
                item = df.loc[j, 3]
                qty = df.loc[j, 4]
                price = df.loc[j, 5]
                total = df.loc[j, 6]
                if pd.notna(item) and str(item).strip().upper() not in ["WAREHOUSE", "TIME", "VOID HISTORY"]:
                    payment_records.append({
                        "Sumber File": os.path.basename(file_path),
                        "Tanggal": format_tanggal_indonesia(tanggal_raw),
                        "Item": item,
                        "Qty": qty,
                        "Price": price,
                        "Total": total
                    })
                j += 1
            break

# ===== Buat DataFrame =====
rekap_df = pd.DataFrame(rekap_records)
payment_df = pd.DataFrame(payment_records)

# Urutan kolom
rekap_df = rekap_df[[
    "Sumber File", "Tanggal", "Omset PS",
    "Omset Konsumsi", "Pengeluaran", "Total Omset"
]]
payment_df = payment_df[[
    "Sumber File", "Tanggal", "Item", "Qty", "Price", "Total"
]]

# ===== Simpan hasil =====
output_path = os.path.join(folder_path, "Laporan_Gabungan.xlsx")
with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
    rekap_df.to_excel(writer, sheet_name="Rekap Harian", index=False)
    payment_df.to_excel(writer, sheet_name="Rincian Payment", index=False)

print("✅ Semua file sudah diproses!")
print("📁 Hasil tersimpan di:", output_path)
