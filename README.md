# Sertifikat Automation

Script untuk mengekstrak file ZIP sertifikat (PPTX/PDF), mengonversi PPTX ke PDF, lalu menggabungkannya menjadi satu file PDF.

Tutorial alur kerja lengkap Sertifikat FDIM ada di bagian [Tutorial Sertifikat FDIM](#tutorial-sertifikat-fdim). Sumber: [Google Doc Sertifikat FDIM](https://docs.google.com/document/d/1rbCgcZBFFiHH9_PBIVO9d3n34nJmzj2lg2BWlixiT2w/edit?tab=t.0).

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

## Tutorial Sertifikat FDIM

### Bagaimana cara generate sertifikat yang berisi nama tiap peserta untuk dikirimkan ke Srikandi?

1. Siapkan daftar nama yang akan di-generate di sertifikat pada Google Sheet.  
   Link sheet: [daftar nama sertifikat FDIM](https://docs.google.com/spreadsheets/d/1J_PNCzvD57NmAA1yNhJwm67UVzW78WL7ejhVuB9qGkA/edit?resourcekey=&gid=1013056716#gid=1013056716)
2. Siapkan template Google Slide.  
   Link GSlide: [template sertifikat FDIM](https://docs.google.com/presentation/d/1hYrX6xMSILp_r1nmQtuB0V7dzmwWk83hUmH1wcXjLPg/edit?slide=id.p#slide=id.p)
3. Buka n8n pada [https://n8n.pusmar.org/](https://n8n.pusmar.org/) (login dengan akun Gmail ICT seperti biasa).
4. Buka workflow **sertifikat FDIM [promin-only]**, aktifkan bagian **Generate sertif untuk dikirimkan ke srikandi**, dan nonaktifkan bagian **Pengiriman sertif via email**.
5. Buka node **Get row(s) in sheet**, lalu sesuaikan URL dan sheet-nya.
6. Sesuaikan node **Copy file1** dengan template Google Slide dan folder shared drive TK3.
7. Klik **Execute workflow** untuk menjalankan proses generate sertifikat, lalu pantau folder shared drive `sertif-31` untuk memastikan file sudah ter-generate.

### Bagaimana cara merge sertifikat dan mengonversi menjadi 1 PDF?

1. Merge dan konversi menjadi PDF menggunakan Python. Full source code: [https://github.com/ibnuzahy/sertifikatAutomation](https://github.com/ibnuzahy/sertifikatAutomation)
2. Opsi kedua: buka via PC ops. Kode berada di folder  
   `C:\Users\marit\OneDrive\Documents\Python Scripts\Sertifikat Automation\sertifikatAutomation`
3. Download file hasil generate sebelumnya di shared drive, lalu letakkan di folder  
   `C:\Users\marit\OneDrive\Documents\Python Scripts\Sertifikat Automation\sertifikatAutomation`
4. Buka VS Code, lalu jalankan:

   ```bash
   python merge_v2.py
   ```

5. Tunggu proses hingga selesai. File hasil generate akan muncul dengan nama `Sertifikat_Gabungan_Merged.pdf`. Pastikan hasilnya sesuai. Dianjurkan mengubah nama file hasil generate agar tidak tertumpuk, atau menghapus file generate yang lama.

### Bagaimana cara split file PDF setelah mendapat TTD dari Srikandi?

1. Siapkan file CSV dan urutkan secara ascending di bagian nama (download filenya dari Google Spreadsheet).
2. Masukkan filenya di folder  
   `C:\Users\marit\OneDrive\Documents\Python Scripts\Sertifikat Automation\sertifikatAutomation`
3. Gunakan `split_pdf.py` untuk men-generate masing-masing sertifikat PDF sekaligus me-rename filenya menjadi nama masing-masing peserta.
4. Pastikan hasil generate split sesuai. Jika belum sesuai, cek lagi urutan file CSV dan PDF target.
5. Ulangi generate jika perlu.
6. Jika berhasil, upload semua file per peserta ke shared drive.

### Bagaimana cara mengirim file sertifikat ke tiap peserta?

1. Buka workflow **sertifikat FDIM [promin only]** di n8n dan aktifkan bagian **Pengiriman sertif via email**.
2. Sesuaikan node **Get row(s) in sheet1** seperti cara sebelumnya.
3. Sesuaikan ID `1ukqZ__2aDcBiSTLPF7sSSLep-Qs8ZK9a` dengan folder target tempat file yang akan dikirim diunggah.
4. Sesuaikan subject dan message pada node **Send a message**. Node ini menjadi template email ke peserta.
5. Cek email terkirim di `prodis.pusmar@gmail.com`.
