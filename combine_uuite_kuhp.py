import pandas as pd

# --- Konfigurasi input/output ---
kuhp_path = "Pasal_UU_KUHP_Konversi_Formatted_Final.xlsx"
uuite_path = "Pasal_UU_ITE_Merged_With_2024.xlsx"
output_path = "Pasal_UU_KUHP_ITE_Combined.xlsx"

# Nama kolom yang diharapkan (harus konsisten di dua file sumber)
COLUMN_ORDER = [
    "Nomor_Pasal",
    "Isi_Pasal",
    "Buku",
    "Bab",
    "Judul_Bab",
    "Tipe",
    "Versi",
    "Jumlah_Versi",
    "ID_Pasal",
    "Sumber",
]


def load_sheet(path):
    """Membaca excel dan mengembalikan DataFrame dengan kolom terurut rapi."""
    df = pd.read_excel(path)
    missing = [c for c in COLUMN_ORDER if c not in df.columns]
    if missing:
        raise ValueError(f"Kolom hilang di {path}: {missing}")
    return df[COLUMN_ORDER].copy()


def main():
    df_kuhp = load_sheet(kuhp_path)
    df_uuite = load_sheet(uuite_path)

    combined = pd.concat([df_kuhp, df_uuite], ignore_index=True)

    # Simpan gabungan dan sertakan juga sheet per sumber untuk berjaga-jaga
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        combined.to_excel(writer, index=False, sheet_name="Combined")
        df_kuhp.to_excel(writer, index=False, sheet_name="KUHP_Only")
        df_uuite.to_excel(writer, index=False, sheet_name="UUIte_Only")

    print(f"Berhasil digabung: {len(df_kuhp)} (KUHP) + {len(df_uuite)} (UUIte) = {len(combined)} baris.")
    print(f"File disimpan ke: {output_path}")


if __name__ == "__main__":
    main()
