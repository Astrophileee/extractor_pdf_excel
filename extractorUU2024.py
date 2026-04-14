import re
import pandas as pd
from PyPDF2 import PdfReader
from openpyxl import load_workbook
from openpyxl.styles import Alignment

PDF_PATH = "UU_NO_1_2024.pdf"
EXCEL_OUTPUT = "Pasal_UU_1_2024_Konversi.xlsx"


def _split_body_penjelasan(reader):
    """Cari halaman awal 'PENJELASAN' lalu belah teks menjadi batang tubuh & penjelasan."""
    penjelasan_start = None
    pages = []
    for idx, page in enumerate(reader.pages):
        txt = page.extract_text() or ""
        pages.append(txt)
        if penjelasan_start is None and re.search(
            r"^\s*PENJELASAN\s*\n\s*UNDANG-UNDANG", txt, re.IGNORECASE | re.MULTILINE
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
    text = re.sub(r"(?i)www\.hukumonline\.com\S*", "", text)
    text = re.sub(r"(?i)hukumonline\.com\S*", "", text)
    text = re.sub(r"Menemukan kesalahan ketik.*?(?=\n)", "", text, flags=re.IGNORECASE)
    text = re.sub(r"[ \t]+\n", "\n", text)
    text = re.sub(r"\n{2,}", "\n\n", text)
    return text


def _extract_pasal_blocks(text: str, tipe: str, sumber="UU 1 2024"):
    """Generic extractor for pasal blocks."""
    pasal_pattern = re.compile(
        r'^\s*"?(Pasal\s+\d+[A-Za-z]?)"?\s*\n'        # header
        r'(.*?)'                                      # body
        r'(?=\n\s*(?:"?\s*Pasal\s+\d+[A-Za-z]?|\d+\.\s)|\Z)',
        re.MULTILINE | re.DOTALL,
    )
    records = []
    for match in pasal_pattern.finditer(text):
        nomor = match.group(1).strip()
        isi = re.sub(r"\s+", " ", match.group(2)).strip()
        if not isi:
            continue
        records.append(
            {
                "Nomor_Pasal": nomor,
                "Isi_Pasal": isi,
                "Buku": "",
                "Bab": "",
                "Judul_Bab": "",
                "Sumber": sumber,
                "Tipe": tipe,
            }
        )
    return records


def extract_articles_from_pdf(file_path: str):
    """
    Ekstraksi pasal dari UU 1/2024 (perubahan kedua UU ITE) yang disusun sebagai daftar perubahan.
    Struktur tidak memakai BUKU/BAB, jadi kolom Buku/Bab/Judul_Bab dikosongkan.
    Pisahkan Batang Tubuh dan Penjelasan agar Versi tersusun benar.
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

    print("Menemukan pasal di batang tubuh...")
    body_records = _extract_pasal_blocks(body_text, tipe="Batang Tubuh")
    print("Menemukan pasal di bagian penjelasan...")
    penjelasan_records = _extract_pasal_blocks(penjelasan_text, tipe="Penjelasan")

    print(f"Total pasal batang tubuh: {len(body_records)}, penjelasan: {len(penjelasan_records)}")
    return body_records + penjelasan_records


def classify_and_label(df: pd.DataFrame) -> pd.DataFrame:
    """Tambahkan Versi, Jumlah_Versi, dan ID_Pasal dengan prefix khusus."""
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
        "Pasal_ITE2024_" + df["Nomor_Pasal"].apply(_id_part) + "_" + df["Versi"].astype(str)
    )

    return df.drop(columns=["Pasal_Num_Sort", "Tipe_Order"])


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

    df.to_excel(path, index=False, sheet_name="Data Pasal UU 1 2024", engine="openpyxl")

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
