# Extractor

Folder ini berisi kumpulan skrip Python untuk mengekstrak pasal dari beberapa dokumen undang-undang berbentuk PDF, lalu menyimpannya ke Excel dengan struktur kolom yang seragam. Selain ekstraksi, folder ini juga berisi skrip untuk menggabungkan hasil ekstraksi dari beberapa sumber hukum.

Fokus utama folder ini:

- ekstraksi pasal dari PDF ke Excel
- pemisahan `Batang Tubuh` dan `Penjelasan`
- pelabelan metadata seperti `Buku`, `Bab`, `Judul_Bab`, `Versi`, `Jumlah_Versi`, dan `ID_Pasal`
- penggabungan dataset UU ITE lama, perubahan 2024, KUHAP, dan KUHP

## Isi Folder

| File | Fungsi | Input | Output |
| --- | --- | --- | --- |
| `extractor.py` | Ekstraksi pasal KUHP dari PDF, termasuk batang tubuh dan penjelasan, lalu ekspor ke Excel terformat | `UU_NO_1_2023.pdf` | `Pasal_UU_KUHP_Konversi_Formatted_Final.xlsx` |
| `extractorUUITE.py` | Ekstraksi pasal UU ITE 2008 dari PDF, termasuk batang tubuh dan penjelasan | `UU_NO_11_2008.PDF` | `Pasal_UU_ITE_Konversi_Formatted.xlsx` |
| `extractorUU2024.py` | Ekstraksi pasal dari UU No. 1 Tahun 2024 sebagai perubahan kedua UU ITE | `UU_NO_1_2024.pdf` | `Pasal_UU_1_2024_Konversi.xlsx` |
| `extractorKUHAP.py` | Ekstraksi pasal KUHAP dari PDF, termasuk batang tubuh dan penjelasan, lalu ekspor ke Excel terformat | `UU_NO_20_2025.pdf` | `Pasal_UU_KUHAP_Konversi_Formatted.xlsx` |
| `combine_ite_2024.py` | Menggabungkan hasil ekstraksi UU ITE lama dengan hasil ekstraksi UU 1/2024, dengan mekanisme override pasal yang berubah | `Pasal_UU_ITE_Konversi_Formatted.xlsx`, `Pasal_UU_1_2024_Konversi.xlsx` | `Pasal_UU_ITE_Merged_With_2024.xlsx` |
| `combine_uuite_kuhp.py` | Menggabungkan dataset KUHP dan dataset UU ITE yang sudah di-merge | `Pasal_UU_KUHP_Konversi_Formatted_Final.xlsx`, `Pasal_UU_ITE_Merged_With_2024.xlsx` | `Pasal_UU_KUHP_ITE_Combined.xlsx` |
| `combine_kuhap_uuite_kuhp.py` | Menggabungkan dataset KUHAP, dataset UU ITE yang sudah di-merge, dan dataset KUHP | `Pasal_UU_KUHAP_Konversi_Formatted.xlsx`, `Pasal_UU_ITE_Merged_With_2024.xlsx`, `Pasal_UU_KUHP_Konversi_Formatted_Final.xlsx` | `Pasal_UU_KUHAP_UUITE_KUHP_Combined.xlsx` |
| `requirements.txt` | Daftar dependensi Python untuk install environment | - | - |

## Penjelasan Tiap Skrip

### `extractor.py`

Skrip ini dipakai untuk ekstraksi **pasal KUHP** dari file `UU_NO_1_2023.pdf`.

Yang dilakukan skrip ini:

- membaca PDF KUHP
- melewati cover dan memisahkan bagian utama dengan bagian penjelasan
- membersihkan header, footer, dan noise teks hasil ekstraksi PDF
- mendeteksi struktur `BUKU`, `BAB`, dan `Pasal`
- mengekstrak isi pasal
- menambahkan informasi:
  - `Buku`
  - `Bab`
  - `Judul_Bab`
  - `Tipe` (`Batang Tubuh` atau `Penjelasan`)
  - `Versi`
  - `Jumlah_Versi`
  - `ID_Pasal`
  - `Sumber`
- menyimpan hasil ke Excel dan memberi formatting kolom

Output akhirnya adalah file:

`Pasal_UU_KUHP_Konversi_Formatted_Final.xlsx`

### `extractorUUITE.py`

Skrip ini dipakai untuk ekstraksi **pasal UU ITE 2008** dari file `UU_NO_11_2008.PDF`.

Karakteristiknya:

- mendeteksi awal bagian `PENJELASAN` secara otomatis
- memisahkan hasil antara `Batang Tubuh` dan `Penjelasan`
- melacak struktur `BAB`
- kolom `Buku` selalu diisi default `Buku Kesatu` karena dokumen ini tidak memakai pembagian buku
- menghasilkan Excel terformat dengan struktur kolom yang sama seperti extractor lain

Output:

`Pasal_UU_ITE_Konversi_Formatted.xlsx`

### `extractorUU2024.py`

Skrip ini dipakai untuk ekstraksi **pasal dari UU No. 1 Tahun 2024**, yaitu perubahan kedua atas UU ITE, dari file `UU_NO_1_2024.pdf`.

Berbeda dari `extractor.py` dan `extractorUUITE.py`, dokumen ini diperlakukan sebagai daftar perubahan pasal, sehingga:

- tidak melacak `BUKU` dan `BAB`
- kolom `Buku`, `Bab`, dan `Judul_Bab` dikosongkan
- tetap memisahkan `Batang Tubuh` dan `Penjelasan`
- tetap membuat `Versi`, `Jumlah_Versi`, dan `ID_Pasal`

Output:

`Pasal_UU_1_2024_Konversi.xlsx`

### `extractorKUHAP.py`

Skrip ini dipakai untuk ekstraksi **pasal KUHAP** dari file `UU_NO_20_2025.pdf`.

Karakteristiknya:

- mendeteksi awal bagian `PENJELASAN` secara otomatis
- memisahkan hasil antara `Batang Tubuh` dan `Penjelasan`
- melacak struktur `BAB`
- membersihkan footer/noise PDF seperti nomor halaman dan watermark unduhan
- kolom `Buku` diisi default `Buku Kesatu` agar konsisten dengan extractor dokumen lain yang tidak memakai pembagian buku
- menghasilkan Excel terformat dengan struktur kolom yang sama seperti extractor lain

Output:

`Pasal_UU_KUHAP_Konversi_Formatted.xlsx`

### `combine_ite_2024.py`

Skrip ini dipakai untuk membuat dataset UU ITE yang sudah diperbarui dengan perubahan dalam UU 1/2024.

Logikanya:

- membaca hasil ekstraksi UU ITE lama
- membaca hasil ekstraksi UU 1/2024
- mencari nomor pasal yang muncul di UU 1/2024
- menghapus pasal dengan nomor yang sama dari dataset ITE lama
- menambahkan pasal dari dataset 2024 sebagai versi pengganti
- mengurutkan ulang hasil gabungan
- menyimpan beberapa sheet untuk audit

Output:

`Pasal_UU_ITE_Merged_With_2024.xlsx`

Sheet yang dibuat:

- `Merged`
- `ITE_Original`
- `UU2024_Override`
- `ITE_After_Filter`

### `combine_uuite_kuhp.py`

Skrip ini dipakai untuk menggabungkan hasil akhir dataset:

- KUHP
- UU ITE yang sudah diperbarui dengan UU 1/2024

Output:

`Pasal_UU_KUHP_ITE_Combined.xlsx`

Sheet yang dibuat:

- `Combined`
- `KUHP_Only`
- `UUIte_Only`

### `combine_kuhap_uuite_kuhp.py`

Skrip ini dipakai untuk menggabungkan hasil akhir dataset:

- KUHAP
- UU ITE yang sudah diperbarui dengan UU 1/2024
- KUHP

Output:

`Pasal_UU_KUHAP_UUITE_KUHP_Combined.xlsx`

Sheet yang dibuat:

- `Combined`
- `KUHAP_Only`
- `UUIte_Only`
- `KUHP_Only`

## Struktur Kolom Output

Semua file Excel utama memakai urutan kolom yang konsisten:

- `Nomor_Pasal`
- `Isi_Pasal`
- `Buku`
- `Bab`
- `Judul_Bab`
- `Tipe`
- `Versi`
- `Jumlah_Versi`
- `ID_Pasal`
- `Sumber`

## Setup

Disarankan memakai virtual environment:

```bash
python -m venv venv
```

Aktifkan environment:

```bash
venv\Scripts\activate
```

Lalu install dependensi dari file `requirements.txt`:

```bash
pip install -r requirements.txt
```

## Dependensi

Skrip-skrip ini memakai library berikut:

- `pandas==2.3.3`
- `PyPDF2==3.0.1`
- `openpyxl==3.1.5`

Dependensi tersebut sudah disimpan di file `requirements.txt`.

## Cara Menjalankan

Jalankan dari folder ini:

```bash
python extractor.py
python extractorUUITE.py
python extractorUU2024.py
python extractorKUHAP.py
python combine_ite_2024.py
python combine_uuite_kuhp.py
python combine_kuhap_uuite_kuhp.py
```

## Urutan Kerja yang Disarankan

Kalau tujuan akhirnya adalah dataset gabungan KUHAP + KUHP + UU ITE terbaru, jalankan dalam urutan berikut:

1. `python extractor.py`
2. `python extractorUUITE.py`
3. `python extractorUU2024.py`
4. `python extractorKUHAP.py`
5. `python combine_ite_2024.py`
6. `python combine_kuhap_uuite_kuhp.py`

Kalau hanya butuh dataset gabungan KUHP + UU ITE terbaru tanpa KUHAP, jalankan:

1. `python extractor.py`
2. `python extractorUUITE.py`
3. `python extractorUU2024.py`
4. `python combine_ite_2024.py`
5. `python combine_uuite_kuhp.py`

## Catatan

- Nama file input dan output masih ditulis langsung di dalam masing-masing skrip, belum memakai argumen command line.
- Jika nama file PDF berubah, variabel path di skrip terkait perlu diubah manual.
- Hasil ekstraksi PDF sangat bergantung pada kualitas teks yang bisa dibaca oleh `PyPDF2`.
