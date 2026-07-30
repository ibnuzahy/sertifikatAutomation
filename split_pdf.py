import os
from pathlib import Path
from pypdf import PdfReader, PdfWriter
import pandas as pd

# ==========================================
# ⚙️ PENGATURAN FILE
# ==========================================
PDF_INPUT = "/home/ibnuzahy/Documents/code/sertifikatFDIM/sertifikatAutomation/Sertifikat_Gabungan_Merged.pdf"  # File PDF gabungan ttd
CSV_INPUT = "/home/ibnuzahy/Documents/code/sertifikatFDIM/sertifikatAutomation/edisi33.csv"                     # File CSV hasil Form kamu
FOLDER_OUTPUT = Path("hasil_split_pdf")        # Folder tujuan hasil split

# Nama kolom persis sesuai CSV kamu
KOLOM_NAMA = "Nama Lengkap (untuk e-certificate)"

def split_pdf_by_csv():
    FOLDER_OUTPUT.mkdir(exist_ok=True)
    
    # Cek keberadaan file
    if not os.path.exists(PDF_INPUT):
        print(f"❌ File PDF '{PDF_INPUT}' tidak ditemukan!")
        return
    if not os.path.exists(CSV_INPUT):
        print(f"❌ File CSV '{CSV_INPUT}' tidak ditemukan!")
        return

    # Baca PDF dan CSV
    reader = PdfReader(PDF_INPUT)
    df = pd.read_csv(CSV_INPUT)
    
    total_halaman = len(reader.pages)
    total_penerima = len(df)
    
    print(f"📄 Total Halaman PDF : {total_halaman}")
    print(f"👥 Total Nama Penerima: {total_penerima}\n")

    for idx, row in df.iterrows():
        if idx >= total_halaman:
            print(f"\n⚠️ Halaman PDF habis pada baris ke-{idx+1}.")
            break
            
        # Ambil nama dari kolom spesifik
        nama_mentah = str(row[KOLOM_NAMA]).strip()
        
        # Bersihkan karakter yang tidak boleh jadi nama file di Windows (seperti tanda petik, koma berlebih, dll)
        nama_bersih = "".join([c if c.isalnum() or c in (' ', '_', '-', '.') else '_' for c in nama_mentah])
        
        # Format nama file hasil split
        nama_file_output = FOLDER_OUTPUT / f"Sertifikat - {nama_bersih}.pdf"
        
        # Ekstrak 1 Halaman PDF
        writer = PdfWriter()
        writer.add_page(reader.pages[idx])
        
        # Simpan file PDF individual
        with open(nama_file_output, "wb") as f_out:
            writer.write(f_out)
            
        print(f"✅ [{idx+1}/{total_penerima}] Saved: {nama_file_output.name}")

    print(f"\n🎉 SELESAI! Seluruh file tersimpan di: {FOLDER_OUTPUT.resolve()}")

if __name__ == "__main__":
    split_pdf_by_csv()