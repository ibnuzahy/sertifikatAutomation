import os
import sys
import time
import shutil
import zipfile
import pythoncom

from pathlib import Path
import comtypes.client

import sys

print("=" * 50)
print("Python :", sys.executable)
print("Version:", sys.version)
print("=" * 50)

try:
    import pypdf
    print("pypdf version:", pypdf.__version__)

    from pypdf import PdfMerger

except Exception as e:
    print("\nIMPORT ERROR")
    print(type(e).__name__)
    print(e)
    raise


# =====================================================
# POWERPOINT
# =====================================================

def start_powerpoint():
    pythoncom.CoInitialize()

    app = comtypes.client.CreateObject("Powerpoint.Application")
    app.Visible = 1
    app.DisplayAlerts = 0

    return app


def stop_powerpoint(app):
    try:
        app.Quit()
    except:
        pass

    try:
        pythoncom.CoUninitialize()
    except:
        pass


# =====================================================
# CONVERT PPTX
# =====================================================

def convert_all_pptx_to_pdf_windows(pptx_list):

    powerpoint = start_powerpoint()

    converted_pdfs = []
    failed_files = []

    for pptx_path in pptx_list:

        pdf_path = pptx_path.with_suffix(".pdf")

        abs_ppt = str(pptx_path.resolve())
        abs_pdf = str(pdf_path.resolve())

        print(f"\n📊 {pptx_path.name}")

        success = False

        for attempt in range(2):

            try:

                presentation = powerpoint.Presentations.Open(
                    abs_ppt,
                    WithWindow=False
                )

                presentation.SaveAs(abs_pdf, 32)

                presentation.Close()

                converted_pdfs.append(pdf_path)

                print("   ✅ Success")

                success = True

                time.sleep(0.5)

                break

            except Exception as e:

                print(f"   ⚠️ Attempt {attempt+1} gagal")
                print(f"      {e}")

                stop_powerpoint(powerpoint)

                time.sleep(2)

                try:
                    powerpoint = start_powerpoint()
                except Exception as e2:
                    print("   ❌ Tidak bisa restart PowerPoint")
                    print(e2)

        if not success:
            failed_files.append(pptx_path.name)

    stop_powerpoint(powerpoint)

    return converted_pdfs, failed_files


# =====================================================
# MAIN PROCESS
# =====================================================

def process_zip_to_merged_pdf(
    zip_file_path,
    output_pdf_name="Sertifikat_Gabungan_Merged.pdf"
):

    extract_folder = Path("extracted_files")

    if extract_folder.exists():
        shutil.rmtree(extract_folder)

    extract_folder.mkdir()

    print(f"📦 Mengekstrak\n{zip_file_path}\n")

    with zipfile.ZipFile(zip_file_path, "r") as zip_ref:
        zip_ref.extractall(extract_folder)

    pdf_files = []
    ppt_files = []

    for file in sorted(extract_folder.rglob("*")):

        if not file.is_file():
            continue

        ext = file.suffix.lower()

        if ext == ".pdf":
            pdf_files.append(file)

        elif ext in [".pptx", ".ppt"]:
            ppt_files.append(file)

    # =======================================

    if ppt_files:

        if sys.platform == "win32":

            converted, failed = convert_all_pptx_to_pdf_windows(
                ppt_files
            )

            pdf_files.extend(converted)

        else:
            print("Script ini hanya mendukung Windows.")
            return

    else:
        failed = []

    # =======================================

    pdf_files = sorted(set(pdf_files))

    if len(pdf_files) == 0:
        print("Tidak ada PDF.")
        return

    print("\n==============================")
    print("Menggabungkan PDF")
    print("==============================")

    merger = PdfMerger()

    for pdf in pdf_files:

        try:
            merger.append(str(pdf))
            print(f"✅ {pdf.name}")

        except Exception as e:
            print(f"❌ Gagal merge {pdf.name}")
            print(e)

    merger.write(output_pdf_name)
    merger.close()

    print("\n====================================")
    print("SELESAI")
    print("====================================")

    print(f"\nOutput : {Path(output_pdf_name).resolve()}")

    print(f"\nBerhasil convert : {len(pdf_files)}")

    if failed:

        print(f"\nFile gagal ({len(failed)}):")

        for f in failed:
            print(" -", f)

    else:
        print("\nSemua PPT berhasil dikonversi.")


# =====================================================
# RUN
# =====================================================

if __name__ == "__main__":

    ZIP_FILE = r"C:\Users\acerp\OneDrive\Documents\code\sertif\edisi33-new-20260807T033311Z-1-001.zip"

    if os.path.exists(ZIP_FILE):

        process_zip_to_merged_pdf(
            ZIP_FILE,
            "Sertifikat_Gabungan_Merged.pdf"
        )

    else:
        print("ZIP tidak ditemukan.")