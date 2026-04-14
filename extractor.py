import pandas as pd
import re
from PyPDF2 import PdfReader
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment

pdf_path = "UU_NO_1_2023.pdf"
excel_output_path = "Pasal_UU_KUHP_Konversi_Formatted_Final.xlsx"


def extract_articles_from_pdf_final(file_path):
    """
    Membaca PDF, membersihkan, dan mengekstrak Pasal 
    sambil melacak struktur BUKU dan BAB.
    """
    print(" Mulai membaca file PDF...")
    text = ""
    try:
        reader = PdfReader(file_path)
        for page in reader.pages[1:155]: 
            text += page.extract_text() + "\n"
    except Exception as e:
        print(f" Error saat membaca PDF: {e}")
        return []

    print("Membersihkan teks dari footer dan header...")
    # Pola pembersihan
    text = re.sub(r'\d+\s*/\s*\d+', '', text)
    text = re.sub(r'h\s*\n\s*HUKUM\s*ONLINE\s*\.COM.*?(?=\n)', '', text, flags=re.DOTALL | re.IGNORECASE)
    text = re.sub(r'www\.hukumonline\.com/pusatdata', '', text, flags=re.IGNORECASE)
    text = re.sub(r'www\.hukumonline\.com', '', text, flags=re.IGNORECASE)
    text = re.sub(r'Menemukan kesalahan ketik.*?(?=\n)', '', text, flags=re.IGNORECASE)
    text = re.sub(r'[\r\n]+', '\n', text)
    
    # --- Regex untuk Struktur dan Pasal ---
    print(" Mendefinisikan struktur dokumen (Buku, Bab, Pasal)...")
    
    # Pola untuk BUKU (Grup 1: Nomor Buku, Grup 2: Judul Buku)
    buku_regex = r'^\s*(BUKU\s+[A-Z]+)\s*\n(.*?)\s*$'
    
    # Pola untuk BAB (Grup 3: Nomor Bab, Grup 4: Judul Bab)
    bab_regex = r'^\s*(BAB\s+[IVXLCDM]+)\s*\n(.*?)\s*$'
    
    # Pola untuk Pasal (Grup 5: Nomor Pasal, Grup 6: Isi Pasal)
    # mengambil isi sampai menemukan Pasal/Bab/Buku/Bagian/Paragraf berikutnya
    stop_words = r'Pasal\s+\d+|BAB\s+|BUKU\s+|Bagian\s+Ke|Paragraf\s+\d+'
    pasal_regex = rf'^\s*(Pasal\s+\d+[a-zA-Z]?)\s*\.?(?:\n|\s{{2,}})(.*?)(?=\n\s*(?:{stop_words}|$))'

    # Gabungkan semua pola menjadi satu
    combined_pattern = re.compile(
        f"(?:{buku_regex})|(?:{bab_regex})|(?:{pasal_regex})",
        re.MULTILINE | re.IGNORECASE | re.DOTALL
    )

    articles_data = []
    
    current_buku = ""
    current_buku_judul = ""
    current_bab = ""
    current_judul_bab = ""

    print(" Memindai dan mengekstrak data dengan pelacakan struktur...")
    
    # Iterasi melalui semua kecocokan di seluruh teks
    for match in combined_pattern.finditer(text):
        g_buku_num, g_buku_judul, g_bab_num, g_bab_judul, g_pasal_num, g_pasal_isi = match.groups()

        if g_buku_num:
            # Ditemukan BUKU baru
            current_buku = g_buku_num.strip()
            current_buku_judul = g_buku_judul.strip().title()
            # Reset BAB setiap kali ganti BUKU
            current_bab = ""
            current_judul_bab = ""
            print(f"  -> Ditemukan: {current_buku} - {current_buku_judul}")

        elif g_bab_num:
            # Ditemukan BAB baru
            current_bab = g_bab_num.strip()
            current_judul_bab = g_bab_judul.strip().title()
            print(f"    -> Ditemukan: {current_bab} - {current_judul_bab}")

        elif g_pasal_num:
            # Ditemukan PASAL, gunakan state BUKU/BAB saat ini
            pasal_num_clean = g_pasal_num.strip().replace(" .", "")
            isi_pasal_clean = re.sub(r'\s+', ' ', g_pasal_isi).strip()

            articles_data.append({
                "Nomor_Pasal": pasal_num_clean,
                "Isi_Pasal": isi_pasal_clean,
                "Buku": f"{current_buku} - {current_buku_judul}" if current_buku else "",
                "Bab": current_bab,
                "Judul_Bab": current_judul_bab,
                "Sumber": "KUHP"
            })

    # --- Ekstrak Bagian PENJELASAN ---
    print("Membaca bagian Penjelasan PDF...")
    text_penjelasan = ""
    try:
        reader_penjelasan = PdfReader(file_path)
        for page in reader_penjelasan.pages[155:]: 
            text_penjelasan += page.extract_text() + "\n"
    except Exception as e:
        print(f"Error saat membaca PDF (Penjelasan): {e}")

    if text_penjelasan:
        print("🧹 Membersihkan teks Penjelasan...")
        text_penjelasan = re.sub(r'\d+\s*/\s*\d+', '', text_penjelasan)
        text_penjelasan = re.sub(r'[\r\n]+', '\n', text_penjelasan)

        # Pola untuk Pasal di bagian Penjelasan
        pasal_penjelasan_regex = re.compile(
            r'^\s*(Pasal\s+\d+[a-zA-Z]?)\s*\n(.*?)(?=\n\s*(?:Pasal\s+\d+|$))',
            re.MULTILINE | re.IGNORECASE | re.DOTALL
        )
        
        print("Mengekstrak data Penjelasan...")
        for match in pasal_penjelasan_regex.finditer(text_penjelasan):
            pasal_num_clean = match.group(1).strip().replace(" .", "")
            isi_pasal_clean = re.sub(r'\s+', ' ', match.group(2)).strip()
            
            # Cari data Buku/Bab dari Batang Tubuh yang sudah diekstrak
            buku_asal = ""
            bab_asal = ""
            judul_bab_asal = ""
            for item in articles_data:
                if item["Nomor_Pasal"] == pasal_num_clean:
                    buku_asal = item["Buku"]
                    bab_asal = item["Bab"]
                    judul_bab_asal = item["Judul_Bab"]
                    break # Stop setelah ditemukan
            
            articles_data.append({
                "Nomor_Pasal": pasal_num_clean,
                "Isi_Pasal": isi_pasal_clean,
                "Buku": buku_asal,
                "Bab": bab_asal,
                "Judul_Bab": judul_bab_asal,
                "Sumber": "KUHP"
            })

    return articles_data



def classify_and_label(df):
    """
    Menambahkan kolom Tipe, ID_Pasal, Versi, dan Jumlah_Versi, 
    serta memastikan urutan Pasal sudah benar (numerik).
    """
    print("Mengklasifikasi isi pasal dan memberi ID unik...")

    df['Pasal_Num_Sort'] = df['Nomor_Pasal'].str.extract(r'(\d+)').astype(int) 

    # Urutkan berdasarkan Nomor Pasal (secara angka), lalu Isi (agar Batang Tubuh/Penjelasan terpisah)
    df = df.sort_values(by=["Pasal_Num_Sort", "Isi_Pasal"]) 

    # nomor urut versi & jumlah total versi per pasal
    df["Versi"] = df.groupby("Nomor_Pasal").cumcount() + 1
    df["Jumlah_Versi"] = df.groupby("Nomor_Pasal")["Nomor_Pasal"].transform("count")

    def detect_tipe(text, versi, count_same):
        text_low = str(text).lower().strip()

        keywords_penjelasan = [
            "cukup jelas", "yang dimaksud dengan", "ketentuan ini", 
            "ayat (1)", "huruf a", "dalam ketentuan ini"
        ]

        if count_same > 1:
            if any(kw in text_low for kw in keywords_penjelasan):
                 if versi == 1 and text_low.startswith("cukup jelas"):
                     return "Penjelasan"
                 elif versi > 1:
                     return "Penjelasan"
                 
            if versi == 1:
                return "Batang Tubuh"
            return "Penjelasan"

        if any(kw in text_low for kw in keywords_penjelasan) or text_low.startswith("cukup jelas"):
            return "Penjelasan"

        return "Batang Tubuh"

    df["Tipe"] = [
        detect_tipe(text, versi, count)
        for text, versi, count in zip(df["Isi_Pasal"], df["Versi"], df["Jumlah_Versi"])
    ]
    
    # Pisahkan lagi antara Batang Tubuh dan Penjelasan
    df_bt = df[df['Tipe'] == 'Batang Tubuh'].copy()
    df_bt['Versi'] = 1
    
    df_penj = df[df['Tipe'] == 'Penjelasan'].copy()
    df_penj['Versi'] = 2 
    
    # Gabungkan kembali
    df_final = pd.concat([df_bt, df_penj])
    
    # Lakukan Sorting akhir menggunakan kolom angka yang sudah ada
    # Urutkan berdasarkan angka, lalu Versi, lalu teks Pasal (untuk Pasal 1a, 1b)
    df_final = df_final.sort_values(
        by=["Pasal_Num_Sort", "Versi", "Nomor_Pasal"], 
        ascending=[True, True, True]
    )

    # Hitung ulang Jumlah_Versi
    df_final["Jumlah_Versi"] = df_final.groupby("Nomor_Pasal")["Nomor_Pasal"].transform("count")

    # Buat Ulang ID_Pasal
    def _id_part(nomor_pasal: str) -> str:
        base = re.sub(r"(?i)^pasal\s+", "", str(nomor_pasal)).strip()
        return base.replace(" ", "")

    df_final["ID_Pasal"] = (
        "Pasal_KUHP_"
        + df_final["Nomor_Pasal"].apply(_id_part)
        + "_"
        + df_final["Versi"].astype(str)
    )
    
    # Hapus kolom sementara sebelum return
    df_final = df_final.drop(columns=['Pasal_Num_Sort']) 

    return df_final.drop_duplicates(subset=["ID_Pasal"], keep='first')


# --- EKSEKUSI UTAMA ---
articles_list = extract_articles_from_pdf_final(pdf_path)

if not articles_list:
    print("Gagal mengekstrak data Pasal dari PDF.")
    exit()

df = pd.DataFrame(articles_list)
df = classify_and_label(df)

# Atur urutan kolom agar lebih rapi
column_order = [
    "Nomor_Pasal", "Isi_Pasal", "Buku", "Bab", "Judul_Bab", 
    "Tipe", "Versi", "Jumlah_Versi", "ID_Pasal", "Sumber"
]
# Filter kolom agar sesuai dengan 'column_order'
df = df[column_order]

# --- SIMPAN DAN FORMAT EXCEL ---
try:
    df.to_excel(excel_output_path, index=False, sheet_name='Data Pasal UU KUHP', engine='openpyxl')
    print(f"Data awal berhasil disimpan ke: {excel_output_path}")

    wb = load_workbook(excel_output_path)
    ws = wb.active
    wrap_alignment = Alignment(wrapText=True, vertical='top', horizontal='left')
    top_alignment = Alignment(vertical='top', horizontal='left')

    # Atur lebar kolom (width) dan format (alignment)
    column_widths = {
        'A': 20,  # Nomor_Pasal
        'B': 100, # Isi_Pasal
        'C': 30,  # Buku
        'D': 15,  # Bab
        'E': 40,  # Judul_Bab
        'F': 15,  # Tipe
        'G': 10,  # Versi
        'H': 15,  # Jumlah_Versi
        'I': 20,  # ID_Pasal
        'J': 15   # Sumber
    }

    for col_letter, width in column_widths.items():
        ws.column_dimensions[col_letter].width = width

    for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
        for cell in row:
            if cell.column_letter == 'B': # Kolom Isi_Pasal
                cell.alignment = wrap_alignment
            else:
                cell.alignment = top_alignment

    wb.save(excel_output_path)
    print(f"\n--- HASIL ---")
    print(f"Format Excel (Wrap Text, Lebar Kolom) berhasil diterapkan.")
    print(f"Total {len(df)} baris (Batang Tubuh + Penjelasan) berhasil diekstrak.")

except Exception as e:
    print(f"Error saat menyimpan atau memformat Excel: {e}")
