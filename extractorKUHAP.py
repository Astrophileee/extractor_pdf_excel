import re

import pandas as pd
from PyPDF2 import PdfReader
from openpyxl import load_workbook
from openpyxl.styles import Alignment

PDF_PATH = "UU_NO_20_2025.pdf"
EXCEL_OUTPUT = "Pasal_UU_KUHAP_Konversi_Formatted.xlsx"
DEFAULT_BUKU_VALUE = "Buku Kesatu"


def _split_body_penjelasan(reader: PdfReader):
    """Cari awal halaman penjelasan lalu pisahkan batang tubuh dan penjelasan."""
    penjelasan_start = None
    pages = []

    for idx, page in enumerate(reader.pages):
        text = page.extract_text() or ""
        pages.append(text)
        if penjelasan_start is None and re.search(
            r"^\s*PENJELASAN\s*$", text, re.IGNORECASE | re.MULTILINE
        ):
            penjelasan_start = idx

    if penjelasan_start is None:
        penjelasan_start = len(pages)

    body = "\n".join(pages[1:penjelasan_start])  # lewati cover
    penjelasan = "\n".join(pages[penjelasan_start:]) if penjelasan_start < len(pages) else ""
    return body, penjelasan


def _clean_text(text: str) -> str:
    text = text.replace("\u201c", '"').replace("\u201d", '"')
    text = re.sub(r"\d+\s*/\s*\d+", "", text)
    text = re.sub(
        r"h\s*\n\s*HUKUM\s*ONLINE\s*\.COM.*?(?=\n)",
        "",
        text,
        flags=re.DOTALL | re.IGNORECASE,
    )
    text = re.sub(r"(?i)www\.hukumonline\.com\S*", "", text)
    text = re.sub(r"(?i)hukumonline\.com\S*", "", text)
    text = re.sub(r"(?im)^\s*.+?\|\s*DIUNDUH\s+PADA.*$", "", text)
    text = re.sub(r"Menemukan kesalahan ketik.*?(?=\n)", "", text, flags=re.IGNORECASE)
    text = re.sub(
        r"TAMBAHAN LEMBARAN NEGARA REPUBLIK INDONESIA NOMOR\s+\d+",
        "",
        text,
        flags=re.IGNORECASE,
    )
    text = re.sub(r"[ \t]+\n", "\n", text)
    text = re.sub(r"\n{2,}", "\n\n", text)
    return text


def _normalize_pasal_number(raw: str) -> str:
    cleaned = re.sub(r"\s+", " ", str(raw)).strip()
    cleaned = re.sub(r"(?i)^pasal\s+", "", cleaned)
    cleaned = cleaned.replace(" ", "")

    suffix = ""
    if cleaned and cleaned[-1].isalpha() and cleaned[-1] not in {"I", "l"}:
        suffix = cleaned[-1]
        cleaned = cleaned[:-1]

    cleaned = cleaned.replace("I", "1").replace("l", "1")
    return f"Pasal {cleaned}{suffix}"


def extract_articles_from_pdf(file_path: str):
    """
    Ekstraksi pasal dari KUHAP 2025.
    Dokumen memakai struktur BAB tanpa pembagian BUKU, sehingga kolom Buku
    diisi nilai default agar tetap konsisten dengan extractor lain.
    """
    print("Membaca PDF dan memisahkan batang tubuh vs penjelasan...")
    try:
        reader = PdfReader(file_path)
        body_text, penjelasan_text = _split_body_penjelasan(reader)
    except Exception as exc:
        print(f"Error membaca PDF: {exc}")
        return []

    body_text = _clean_text(body_text)
    penjelasan_text = _clean_text(penjelasan_text)

    print("Mengekstrak batang tubuh KUHAP...")
    bab_regex = r"^\s*(?P<bab_num>BAB\s+[IVXLCDM]+)\s*\n(?P<bab_title>.*?)\s*$"
    stop_words = r"Pasal\s+\d[\d\s]*[A-Za-z]?|BAB\s+|Bagian\s+Ke\w*|Paragraf\s+\d+"
    pasal_regex = rf"^\s*(?P<pasal_num>Pasal\s+\d[\d\s]*[A-Za-z]?)\s*\.?(?:\n|\s{{2,}})(?P<pasal_body>.*?)(?=\n\s*(?:{stop_words}|$))"

    combined_pattern = re.compile(
        f"(?:{bab_regex})|(?:{pasal_regex})",
        re.MULTILINE | re.IGNORECASE | re.DOTALL,
    )

    records = []
    current_bab = ""
    current_judul_bab = ""

    for match in combined_pattern.finditer(body_text):
        bab_num = match.group("bab_num")
        bab_title = match.group("bab_title")
        pasal_num = match.group("pasal_num")
        pasal_body = match.group("pasal_body")

        if bab_num:
            current_bab = bab_num.strip()
            current_judul_bab = (bab_title or "").strip().title()
            continue

        if pasal_num:
            records.append(
                {
                    "Nomor_Pasal": _normalize_pasal_number(pasal_num),
                    "Isi_Pasal": re.sub(r"\s+", " ", pasal_body or "").strip(),
                    "Buku": DEFAULT_BUKU_VALUE,
                    "Bab": current_bab,
                    "Judul_Bab": current_judul_bab,
                    "Sumber": "KUHAP",
                    "Tipe": "Batang Tubuh",
                }
            )

    print("Mengekstrak penjelasan KUHAP...")
    pasal_penjelasan_regex = re.compile(
        r"^\s*(Pasal\s+\d[\d\s]*[A-Za-z]?)\s*\n(.*?)(?=\n\s*(?:Pasal\s+\d[\d\s]*[A-Za-z]?|$))",
        re.MULTILINE | re.IGNORECASE | re.DOTALL,
    )

    penjelasan_lookup = {
        item["Nomor_Pasal"]: (item["Bab"], item["Judul_Bab"])
        for item in records
        if item["Tipe"] == "Batang Tubuh"
    }

    for match in pasal_penjelasan_regex.finditer(penjelasan_text):
        nomor = _normalize_pasal_number(match.group(1))
        bab_asal, judul_bab_asal = penjelasan_lookup.get(nomor, ("", ""))

        records.append(
            {
                "Nomor_Pasal": nomor,
                "Isi_Pasal": re.sub(r"\s+", " ", match.group(2)).strip(),
                "Buku": DEFAULT_BUKU_VALUE,
                "Bab": bab_asal,
                "Judul_Bab": judul_bab_asal,
                "Sumber": "KUHAP",
                "Tipe": "Penjelasan",
            }
        )

    return records


def classify_and_label(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return df

    df["Pasal_Num_Sort"] = df["Nomor_Pasal"].str.extract(r"(\d+)").astype(int)

    tipe_order = {"Batang Tubuh": 1, "Penjelasan": 2}
    df["Tipe_Order"] = df["Tipe"].map(tipe_order).fillna(3)
    df = df.sort_values(by=["Pasal_Num_Sort", "Tipe_Order", "Nomor_Pasal"])

    df["Versi"] = df.groupby("Nomor_Pasal").cumcount() + 1
    df["Jumlah_Versi"] = df.groupby("Nomor_Pasal")["Nomor_Pasal"].transform("count")

    def _id_part(nomor: str) -> str:
        base = re.sub(r"(?i)^pasal\s+", "", str(nomor)).strip()
        return base.replace(" ", "")

    df["ID_Pasal"] = (
        "Pasal_KUHAP_" + df["Nomor_Pasal"].apply(_id_part) + "_" + df["Versi"].astype(str)
    )

    return df.drop(columns=["Pasal_Num_Sort", "Tipe_Order"]).drop_duplicates(
        subset=["ID_Pasal"], keep="first"
    )


def save_to_excel(df: pd.DataFrame, path: str):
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
    df = df[column_order]

    df.to_excel(path, index=False, sheet_name="Data Pasal UU KUHAP", engine="openpyxl")

    wb = load_workbook(path)
    ws = wb.active
    wrap_alignment = Alignment(wrapText=True, vertical="top", horizontal="left")
    top_alignment = Alignment(vertical="top", horizontal="left")

    column_widths = {
        "A": 20,
        "B": 100,
        "C": 30,
        "D": 15,
        "E": 40,
        "F": 15,
        "G": 10,
        "H": 15,
        "I": 25,
        "J": 20,
    }
    for col_letter, width in column_widths.items():
        ws.column_dimensions[col_letter].width = width

    for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
        for cell in row:
            if cell.column_letter == "B":
                cell.alignment = wrap_alignment
            else:
                cell.alignment = top_alignment

    wb.save(path)


def main():
    data = extract_articles_from_pdf(PDF_PATH)
    if not data:
        print("Tidak ada data pasal yang berhasil diekstrak.")
        return

    df = pd.DataFrame(data)
    df = classify_and_label(df)
    save_to_excel(df, EXCEL_OUTPUT)
    print(f"Selesai. {len(df)} baris disimpan ke {EXCEL_OUTPUT}")


if __name__ == "__main__":
    main()
