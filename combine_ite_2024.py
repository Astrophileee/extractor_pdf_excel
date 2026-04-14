import pandas as pd

UUTE_PATH = "Pasal_UU_ITE_Konversi_Formatted.xlsx"
UU2024_PATH = "Pasal_UU_1_2024_Konversi.xlsx"
OUTPUT_PATH = "Pasal_UU_ITE_Merged_With_2024.xlsx"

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


def load_df(path):
    df = pd.read_excel(path)
    missing = [c for c in COLUMN_ORDER if c not in df.columns]
    if missing:
        raise ValueError(f"Kolom hilang di {path}: {missing}")
    return df[COLUMN_ORDER].copy()


def main():
    df_ite = load_df(UUTE_PATH)
    df_2024 = load_df(UU2024_PATH)

    # ambil nomor pasal yang ada di UU 1/2024
    pasal_override = set(df_2024["Nomor_Pasal"].unique())

    # buang pasal yang bentrok dari ITE lama
    df_ite_filtered = df_ite[~df_ite["Nomor_Pasal"].isin(pasal_override)]

    combined = pd.concat([df_ite_filtered, df_2024], ignore_index=True)

    # urutkan berdasar nomor pasal dan tipe (Batang Tubuh dulu)
    combined["Pasal_Num_Sort"] = combined["Nomor_Pasal"].str.extract(r"(\d+)").astype(int)
    tipe_order = {"Batang Tubuh": 1, "Penjelasan": 2}
    combined["Tipe_Order"] = combined["Tipe"].map(tipe_order).fillna(3)
    combined = combined.sort_values(
        by=["Pasal_Num_Sort", "Tipe_Order", "Nomor_Pasal", "Versi"]
    ).reset_index(drop=True)

    combined = combined[COLUMN_ORDER + ["Pasal_Num_Sort", "Tipe_Order"]]
    combined = combined.drop(columns=["Pasal_Num_Sort", "Tipe_Order"])

    with pd.ExcelWriter(OUTPUT_PATH, engine="openpyxl") as writer:
        combined.to_excel(writer, index=False, sheet_name="Merged")
        df_ite.to_excel(writer, index=False, sheet_name="ITE_Original")
        df_2024.to_excel(writer, index=False, sheet_name="UU2024_Override")
        df_ite_filtered.to_excel(writer, index=False, sheet_name="ITE_After_Filter")

    print(
        f"Gabungan selesai: ITE({len(df_ite)}) + UU2024({len(df_2024)}) -> {len(combined)} baris. "
        f"Output: {OUTPUT_PATH}"
    )


if __name__ == "__main__":
    main()
