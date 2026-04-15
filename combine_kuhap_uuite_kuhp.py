import pandas as pd

KUHAP_PATH = "Pasal_UU_KUHAP_Konversi_Formatted.xlsx"
UUITE_PATH = "Pasal_UU_ITE_Merged_With_2024.xlsx"
KUHP_PATH = "Pasal_UU_KUHP_Konversi_Formatted_Final.xlsx"
OUTPUT_PATH = "Pasal_UU_KUHAP_UUITE_KUHP_Combined.xlsx"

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
    df = pd.read_excel(path)
    missing = [c for c in COLUMN_ORDER if c not in df.columns]
    if missing:
        raise ValueError(f"Kolom hilang di {path}: {missing}")
    return df[COLUMN_ORDER].copy()


def main():
    df_kuhap = load_sheet(KUHAP_PATH)
    df_uuite = load_sheet(UUITE_PATH)
    df_kuhp = load_sheet(KUHP_PATH)

    combined = pd.concat([df_kuhap, df_uuite, df_kuhp], ignore_index=True)

    with pd.ExcelWriter(OUTPUT_PATH, engine="openpyxl") as writer:
        combined.to_excel(writer, index=False, sheet_name="Combined")
        df_kuhap.to_excel(writer, index=False, sheet_name="KUHAP_Only")
        df_uuite.to_excel(writer, index=False, sheet_name="UUIte_Only")
        df_kuhp.to_excel(writer, index=False, sheet_name="KUHP_Only")

    print(
        f"Berhasil digabung: {len(df_kuhap)} (KUHAP) + {len(df_uuite)} (UUIte) + "
        f"{len(df_kuhp)} (KUHP) = {len(combined)} baris."
    )
    print(f"File disimpan ke: {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
