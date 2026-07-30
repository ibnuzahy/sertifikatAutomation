import os
import zipfile
import sys
from pathlib import Path

# Coba import pypdf (atau PyPDF2)
try:
    from pypdf import PdfWriter
except ImportError:
    try:
        from PyPDF2 import PdfMerger as PdfWriter
    except ImportError:
        print("Error: Library 'pypdf' belum terinstal. Jalankan: pip install pypdf")
        sys.exit(1)


def convert_all_pptx_to_pdf_windows(pptx_list):
    """Mengonversi BANYAK file PPTX sekaligus menggunakan 1 instance PowerPoint."""
    import comtypes.client
    
    # Buka PowerPoint 1x saja
    powerpoint = comtypes.client.CreateObject("Powerpoint.Application")
    
    converted_pdfs = []
    
    for pptx_path in pptx_list:
        target_pdf = pptx_path.with_suffix(".pdf")
        abs_pptx = str(pptx_path.resolve())
        abs_pdf = str(target_pdf.resolve())
        
        print(f"📊 Mengonversi PPTX ke PDF: {pptx_path.name}...")
        
        try:
            # Open presentation (WithWindow=False agar berjalan di background)
            presentation = powerpoint.Presentations.Open(abs_pptx, WithWindow=False)
            presentation.SaveAs(abs_pdf, 32)  # 32 = ppSaveAsPDF
            presentation.Close()
            converted_pdfs.append(target_pdf)
        except Exception as e:
            print(f"⚠️ Gagal konversi {pptx_path.name}: {e}")

    # Tutup PowerPoint di akhir setelah semua file selesai
    try:
        powerpoint.Quit()
    except Exception:
        pass

    return converted_pdfs


def process_zip_to_merged_pdf(zip_file_path, output_pdf_name="Sertifikat_Gabungan_Merged.pdf"):
    # 1. Buat folder ekstraksi sementara
    extract_folder = Path("extracted_files")
    extract_folder.mkdir(exist_ok=True)
    
    print(f"📦 Membuka dan mengekstrak: {zip_file_path}...\n")
    with zipfile.ZipFile(zip_file_path, 'r') as zip_ref:
        zip_ref.extractall(extract_folder)
        
    pdf_files_to_merge = []
    pptx_files_to_convert = []
    
    # 2. Kelompokkan file hasil ekstraksi
    all_files = sorted(list(extract_folder.rglob("*")))
    
    for file_path in all_files:
        if file_path.is_file():
            ext = file_path.suffix.lower()
            if ext == ".pdf":
                print(f"📄 Menemukan PDF: {file_path.name}")
                pdf_files_to_merge.append(file_path)
            elif ext in [".pptx", ".ppt"]:
                pptx_files_to_convert.append(file_path)

    # 3. Konversi seluruh PPTX sekaligus
    if pptx_files_to_convert:
        if sys.platform == "win32":
            converted = convert_all_pptx_to_pdf_windows(pptx_files_to_convert)
            pdf_files_to_merge.extend(converted)
        else:
            print("⚠️ Konversi PPTX otomatis di luar Windows membutuhkan LibreOffice.")

    # 4. Urutkan kembali PDF agar urutan sertifikat rapi
    pdf_files_to_merge = sorted(list(set(pdf_files_to_merge)))

    # 5. Gabungkan seluruh PDF menjadi 1 file
    if not pdf_files_to_merge:
        print("\n❌ Tidak ditemukan file PDF atau PPTX untuk digabungkan.")
        return

    print(f"\n🔗 Menggabungkan {len(pdf_files_to_merge)} file PDF...")
    
    writer = PdfWriter()
    for pdf in pdf_files_to_merge:
        if pdf.exists():
            writer.append(str(pdf))
            
    # Simpan hasil akhir
    output_path = Path(output_pdf_name)
    writer.write(str(output_path))
    writer.close()
    
    print(f"\n✅ SUCCESS! Seluruh file berhasil digabungkan ke:\n👉 {output_path.resolve()}")

if __name__ == "__main__":
    ZIP_FILE = "C:/Users/acerp/OneDrive/Documents/code/sertif/output-sertif.zip" 
    
    if os.path.exists(ZIP_FILE):
        process_zip_to_merged_pdf(ZIP_FILE)
    else:
        print(f"❌ File '{ZIP_FILE}' tidak ditemukan.")