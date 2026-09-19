# Sertifikat Automation

Script untuk mengekstrak file ZIP sertifikat (PPTX/PDF), mengonversi PPTX ke PDF, lalu menggabungkannya menjadi satu file PDF.

## Persyaratan

- Python 3.12+ (sudah tersedia di folder `environment/`)
- File ZIP berisi sertifikat (`.pptx` / `.ppt` / `.pdf`)
- **Disarankan (semua OS):** [LibreOffice](https://www.libreoffice.org/download/) — konversi PPTX → PDF headless (jauh lebih cepat)

  **macOS:**
  ```bash
  brew install --cask libreoffice
  ```

  **Linux (Debian/Ubuntu):**
  ```bash
  sudo apt update && sudo apt install -y libreoffice
  ```

  **Windows (winget):**
  ```bat
  winget install --id TheDocumentFoundation.LibreOffice
  ```

- **macOS fallback:** Keynote (bawaan macOS / App Store; tidak perlu install terpisah jika sudah ada)
- **Windows fallback:** Microsoft PowerPoint + paket `pywin32` / `comtypes`

  ```bat
  pip install pywin32 comtypes
  ```

## Persiapan

1. Letakkan file ZIP di folder project dengan nama:

   ```
   sertifikat.zip
   ```

2. Aktifkan virtual environment (modul sudah terpasang, tidak perlu `pip install`):

   **macOS / Linux:**
   ```bash
   source environment/bin/activate
   ```

   **Windows:**
   ```bat
   environment\Scripts\activate
   ```

## Cara menjalankan

### Gabungkan sertifikat (`merge_v2.py`)

```bash
python merge_v2.py
```

Atau tanpa aktivasi venv:

**macOS / Linux:**
```bash
./environment/bin/python merge_v2.py
```

**Windows:**
```bat
environment\Scripts\python merge_v2.py
```

### Apa yang dilakukan script

1. Mengekstrak `sertifikat.zip` ke folder `extracted_files/`
2. Mengonversi semua file PPTX/PPT menjadi PDF
3. Menggabungkan semua PDF menjadi satu file

### Hasil

File output (di folder yang sama dengan script):

| File | Keterangan |
|------|------------|
| `Sertifikat_Gabungan_Merged.pdf` | PDF gabungan semua sertifikat |
| `name.csv` | Daftar nama (urutan = urutan halaman), siap dipakai `split_pdf.py` |

Kolom di `name.csv`: `Nama Lengkap (untuk e-certificate)` — diambil dari nama file PPTX/PDF.

> Catatan: dengan LibreOffice, ~100 PPTX biasanya jauh lebih cepat daripada Keynote.
> Script otomatis memakai LibreOffice jika `soffice` ditemukan; kalau tidak, fallback ke Keynote (macOS) / PowerPoint (Windows).

## Script lain

| Script | Fungsi |
|--------|--------|
| `merge_v2.py` | Ekstrak ZIP → konversi PPTX → merge PDF (**disarankan**) |
| `merge_ppt_zip.py` | Versi lama untuk merge ZIP (utama Windows) |
| `split_pdf.py` | Memisahkan PDF gabungan per nama dari CSV |

## Troubleshooting

| Masalah | Solusi |
|---------|--------|
| `ZIP tidak ditemukan` | Pastikan `sertifikat.zip` ada di folder project |
| `No module named 'pypdf'` | Jalankan lewat `environment` (lihat perintah di atas) |
| `No module named 'pythoncom'` | Normal di macOS; di Windows pakai LibreOffice atau PowerPoint + `pywin32` |
| Konversi PPTX lambat di Mac | Pasang LibreOffice agar pakai headless (bukan Keynote) |
| `LibreOffice tidak ditemukan` | Install LibreOffice; pastikan `/Applications/LibreOffice.app` ada |
| Konversi PPTX gagal di Mac (tanpa LO) | Pastikan Keynote terpasang dan beri izin Automation |
| Konversi PPTX gagal di Windows | Pastikan LibreOffice atau Microsoft PowerPoint terpasang |
