import pandas as pd
import re
from PyPDF2 import PdfReader
from openpyxl import load_workbook
from openpyxl.styles import Alignment

pdf_path = "UU_NO_11_2008.PDF"
excel_output_path = "Pasal_UU_ITE_Konversi_Formatted.xlsx"
DEFAULT_BUKU_VALUE = "Buku Kesatu"


def extract_articles_from_pdf_final(file_path):
    """
    Membaca PDF UU ITE, membersihkan, dan mengekstrak Pasal
    sambil melacak struktur BAB. Kolom Buku selalu diisi nilai
    default karena UU ITE tidak memiliki pembagian buku.
    """
    print("Mulai membaca file PDF...")
    page_texts = []
    penjelasan_start = None

    try:
        reader = PdfReader(file_path)
        for idx, page in enumerate(reader.pages):
            page_text = page.extract_text() or ""
            page_texts.append(page_text)

            if penjelasan_start is None and re.search(
                r"^\s*PENJELASAN\b", page_text, flags=re.IGNORECASE | re.MULTILINE
            ):
                penjelasan_start = idx
    except Exception as e:
        print(f"Error saat membaca PDF: {e}")
        return []

    if penjelasan_start is None:
        penjelasan_start = len(page_texts)

    print("Membersihkan teks (batang tubuh) dari footer dan header...")
    body_text = "\n".join(page_texts[1:penjelasan_start])
    body_text = re.sub(r"\d+\s*/\s*\d+", "", body_text)
    body_text = re.sub(
        r"h\s*\n\s*HUKUM\s*ONLINE\s*\.COM.*?(?=\n)",
        "",
        body_text,
        flags=re.DOTALL | re.IGNORECASE,
    )
    body_text = re.sub(
        r"www\.hukumonline\.com/pusatdata", "", body_text, flags=re.IGNORECASE
    )
    body_text = re.sub(r"www\.hukumonline\.com", "", body_text, flags=re.IGNORECASE)
    body_text = re.sub(
        r"Menemukan kesalahan ketik.*?(?=\n)", "", body_text, flags=re.IGNORECASE
    )
    # Bersihkan sisa domain hukumonline (variasi www/uppercase/tautan)
    body_text = re.sub(r"(?i)www\.hukumonline\.com\S*", "", body_text)
    body_text = re.sub(r"(?i)hukumonline\.com\S*", "", body_text)
    body_text = re.sub(r"[\r\n]+", "\n", body_text)

    # --- Regex untuk Struktur dan Pasal ---
    print("Mendefinisikan struktur dokumen (Bab, Pasal)...")

    bab_regex = r"^\s*(?P<bab_num>BAB\s+[IVXLCDM]+)\s*\n(?P<bab_title>.*?)\s*$"
    stop_words = r"Pasal\s+\d+|BAB\s+|Bagian\s+Ke|Paragraf\s+\d+"
    pasal_regex = rf"^\s*(?P<pasal_num>Pasal\s+\d+[a-zA-Z]?)\s*\.?(?:\n|\s{{2,}})(?P<pasal_body>.*?)(?=\n\s*(?:{stop_words}|$))"

    combined_pattern = re.compile(
        f"(?:{bab_regex})|(?:{pasal_regex})",
        re.MULTILINE | re.IGNORECASE | re.DOTALL,
    )

    articles_data = []
    current_bab = ""
    current_judul_bab = ""

    print("Memindai dan mengekstrak data dengan pelacakan struktur Bab...")
    for match in combined_pattern.finditer(body_text):
        bab_num = match.group("bab_num")
        bab_title = match.group("bab_title")
        pasal_num = match.group("pasal_num")
        pasal_body = match.group("pasal_body")

        if bab_num:
            current_bab = bab_num.strip()
            current_judul_bab = (bab_title or "").strip().title()
            print(f"  -> Ditemukan: {current_bab} - {current_judul_bab}")
            continue

        if pasal_num:
            pasal_num_clean = pasal_num.strip().replace(" .", "")
            isi_pasal_clean = re.sub(r"\s+", " ", pasal_body or "").strip()

            articles_data.append(
                {
                    "Nomor_Pasal": pasal_num_clean,
                    "Isi_Pasal": isi_pasal_clean,
                    "Buku": DEFAULT_BUKU_VALUE,
                    "Bab": current_bab,
                    "Judul_Bab": current_judul_bab,
                    "Sumber": "ITE",
                    "Tipe": "Batang Tubuh",
                }
            )

    # --- Ekstrak Bagian PENJELASAN ---
    text_penjelasan = (
        "\n".join(page_texts[penjelasan_start:]) if penjelasan_start < len(page_texts) else ""
    )

    if text_penjelasan:
        print("Membersihkan teks Penjelasan...")
        text_penjelasan = re.sub(r"\d+\s*/\s*\d+", "", text_penjelasan)
        text_penjelasan = re.sub(r"(?i)www\.hukumonline\.com\S*", "", text_penjelasan)
        text_penjelasan = re.sub(r"(?i)hukumonline\.com\S*", "", text_penjelasan)
        text_penjelasan = re.sub(r"[\r\n]+", "\n", text_penjelasan)

        pasal_penjelasan_regex = re.compile(
            r"^\s*(Pasal\s+\d+[a-zA-Z]?)\s*\n(.*?)(?=\n\s*(?:Pasal\s+\d+|$))",
            re.MULTILINE | re.IGNORECASE | re.DOTALL,
        )

        print("Mengekstrak data Penjelasan...")
        for match in pasal_penjelasan_regex.finditer(text_penjelasan):
            pasal_num_clean = match.group(1).strip().replace(" .", "")
            isi_pasal_clean = re.sub(r"\s+", " ", match.group(2)).strip()

            bab_asal = ""
            judul_bab_asal = ""
            for item in articles_data:
                if item["Nomor_Pasal"] == pasal_num_clean:
                    bab_asal = item["Bab"]
                    judul_bab_asal = item["Judul_Bab"]
                    break

            articles_data.append(
                {
                    "Nomor_Pasal": pasal_num_clean,
                    "Isi_Pasal": isi_pasal_clean,
                    "Buku": DEFAULT_BUKU_VALUE,
                    "Bab": bab_asal,
                    "Judul_Bab": judul_bab_asal,
                    "Sumber": "ITE",
                    "Tipe": "Penjelasan",
                }
            )

    return articles_data


def classify_and_label(df):
    """
    Menambahkan kolom Tipe, ID_Pasal, Versi, dan Jumlah_Versi,
    serta memastikan urutan Pasal sudah benar (numerik).
    """
    print("Mengklasifikasi isi pasal dan memberi ID unik...")

    # Mengambil angka dari string (misal: "Pasal 123a" -> 123)
    df["Pasal_Num_Sort"] = df["Nomor_Pasal"].str.extract(r"(\d+)").astype(int)

    # Pastikan kolom Tipe sudah terisi, default Batang Tubuh jika kosong
    df["Tipe"] = df["Tipe"].fillna("Batang Tubuh")

    # Urutkan agar Batang Tubuh muncul sebelum Penjelasan untuk pasal yang sama
    tipe_order = {"Batang Tubuh": 1, "Penjelasan": 2}
    df["Tipe_Order"] = df["Tipe"].map(tipe_order).fillna(3)

    df = df.sort_values(by=["Pasal_Num_Sort", "Tipe_Order", "Nomor_Pasal"])

    # nomor urut versi & jumlah total versi per pasal
    df["Versi"] = df.groupby("Nomor_Pasal").cumcount() + 1
    df["Jumlah_Versi"] = df.groupby("Nomor_Pasal")["Nomor_Pasal"].transform("count")

    # Buat Ulang ID_Pasal
    def _id_part(nomor_pasal: str) -> str:
        base = re.sub(r"(?i)^pasal\s+", "", str(nomor_pasal)).strip()
        return base.replace(" ", "")

    df["ID_Pasal"] = (
        "Pasal_ITE_"
        + df["Nomor_Pasal"].apply(_id_part)
        + "_"
        + df["Versi"].astype(str)
    )

    # Hapus kolom sementara sebelum return
    df_final = df.drop(columns=["Pasal_Num_Sort", "Tipe_Order"])

    return df_final.drop_duplicates(subset=["ID_Pasal"], keep="first")


articles_list = extract_articles_from_pdf_final(pdf_path)

if not articles_list:
    print("Gagal mengekstrak data Pasal dari PDF.")
    exit()

df = pd.DataFrame(articles_list)
df = classify_and_label(df)

# Atur urutan kolom
column_order = [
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
# Filter kolom 
df = df[column_order]

# --- SIMPAN DAN FORMAT EXCEL ---
try:
    df.to_excel(
        excel_output_path, index=False, sheet_name="Data Pasal UU ITE", engine="openpyxl"
    )
    print(f"Data awal berhasil disimpan ke: {excel_output_path}")

    wb = load_workbook(excel_output_path)
    ws = wb.active
    wrap_alignment = Alignment(wrapText=True, vertical="top", horizontal="left")
    top_alignment = Alignment(vertical="top", horizontal="left")

    # Atur lebar kolom (width) dan format (alignment)
    column_widths = {
        "A": 20,  # Nomor_Pasal
        "B": 100,  # Isi_Pasal
        "C": 30,  # Buku
        "D": 15,  # Bab
        "E": 40,  # Judul_Bab
        "F": 15,  # Tipe
        "G": 10,  # Versi
        "H": 15,  # Jumlah_Versi
        "I": 20,  # ID_Pasal
        "J": 15,  # Sumber
    }

    for col_letter, width in column_widths.items():
        ws.column_dimensions[col_letter].width = width

    for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
        for cell in row:
            if cell.column_letter == "B":
                cell.alignment = wrap_alignment
            else:
                cell.alignment = top_alignment

    wb.save(excel_output_path)
    print("\n--- HASIL ---")
    print("Format Excel (Wrap Text, Lebar Kolom) berhasil diterapkan.")
    print(f"Total {len(df)} baris (Batang Tubuh + Penjelasan) berhasil diekstrak.")

except Exception as e:
    print(f"Error saat menyimpan atau memformat Excel: {e}")
